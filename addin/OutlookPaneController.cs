using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;
using Microsoft.Win32;
using OutlookMailTicker;
using Timer = System.Windows.Forms.Timer;

namespace NikaS.OutlookMailTicker.Addin
{
    internal sealed class OutlookPaneController
    {
        private const int DockLeft = 0;
        private const int DockTop = 1;
        private const int DockRight = 2;
        private const int DockBottom = 3;
        private const int DockFloating = 4;
        private const int DefaultWidthPoints = 315;
        private const int MaximumExtentPoints = 8192;
        private const int SelectionDelay = 200;
        private const int RetryDelay = 750;
        private const int MaximumReadRetries = 2;
        private const string LayoutSettingsKey = @"Software\NikaS\OutlookMailTicker\ConversationPane";
        private const string LayoutValueName = "Layout";
        private const string BlankNativeCaption = "\u00A0";
        private const string ItemUnavailableMessage = "Не удалось получить письмо в Outlook.";
        private const string ItemNotSelectableMessage =
            "Outlook не может выделить письмо в текущем представлении. Раскройте беседу или проверьте фильтр.";
        private const int InvalidArgument = unchecked((int)0x80070057);
        private const int ItemNotFound = unchecked((int)0x8004010F);
        private const int ReadingPane = 3;
        private const int ExplorerFolderSwitch = 61442;
        private const int ExplorerSelectionChange = 61447;
        private const int ExplorerClose = 61448;
        private const int PaneVisibleStateChange = 1;
        private const int PaneDockPositionStateChange = 2;
        private static readonly Guid ExplorerEvents = new Guid("0006300F-0000-0000-C000-000000000046");
        private static readonly Guid TaskPaneEvents = new Guid("000C033C-0000-0000-C000-000000000046");
        private static readonly PaneLayout DefaultLayout = new PaneLayout(DockRight, DefaultWidthPoints, 0);
        private static readonly object LayoutStorageLock = new object();
        private static long nextLayoutChange;
        private static long lastSavedLayoutChange;
        private readonly object pane;
        private readonly object explorer;
        private readonly OutlookPaneControl view;
        private readonly string executable;
        private readonly Action closed;
        private readonly Action selectionChanged;
        private readonly Action<object> visibleStateChanged;
        private readonly Action<object> dockPositionChanged;
        private readonly Timer debounce = new Timer();
        private readonly Timer poll = new Timer { Interval = 300 };
        private readonly Timer saveLayout = new Timer { Interval = 250 };
        private PaneWorkerClient worker;
        private Tuple<string, string> desired;
        private PaneLayout observedLayout;
        private PaneLayout pendingLayout;
        private long layoutChange;
        private long pendingLayoutChange;
        private int lastDockPosition;
        private bool hasSelection;
        private bool listeningFolder;
        private bool listeningSelection;
        private bool listeningClose;
        private bool listeningVisible;
        private bool listeningDockPosition;
        private bool visible;
        private bool ready;
        private bool reading;
        private bool selectingMail;
        private bool disposed;
        private int requestVersion;
        private int readRetries;

        private OutlookPaneController(object pane, object explorer, OutlookPaneControl view, string executable,
            Action closed, int dockPosition)
        {
            this.pane = pane;
            this.explorer = explorer;
            this.view = view;
            this.executable = executable;
            this.closed = closed;
            lastDockPosition = dockPosition;
            selectionChanged = ObserveSelection;
            visibleStateChanged = delegate { ObserveVisibility(); };
            dockPositionChanged = delegate { ObserveDockPosition(); };
            debounce.Tick += OnDebounce;
            poll.Tick += OnPoll;
            saveLayout.Tick += OnSaveLayout;
            view.OpenMail += OpenMail;
            view.SelectMail += SelectMail;
            view.Disposed += OnViewDisposed;
            view.SizeChanged += OnViewSizeChanged;
            listeningFolder = TryConnect(explorer, ExplorerEvents, ExplorerFolderSwitch, selectionChanged);
            listeningSelection = TryConnect(explorer, ExplorerEvents, ExplorerSelectionChange, selectionChanged);
            listeningClose = TryConnect(explorer, ExplorerEvents, ExplorerClose, closed);
            listeningVisible = TryConnect(pane, TaskPaneEvents, PaneVisibleStateChange, visibleStateChanged);
            listeningDockPosition = TryConnect(pane, TaskPaneEvents, PaneDockPositionStateChange, dockPositionChanged);
        }

        internal static OutlookPaneController Create(ICTPFactory factory, object explorer, string executable, Action closed)
        {
            object pane = CreateNativePane(factory, explorer);
            if (pane == null)
                throw new InvalidOperationException("Outlook did not return a custom task pane.");

            try
            {
                dynamic native = pane;
                int dockPosition = RestorePaneLayout(pane);
                OutlookPaneControl view = native.ContentControl as OutlookPaneControl;
                if (view == null)
                    throw new InvalidOperationException("Outlook did not activate the conversation control.");

                view.SetDockPosition(dockPosition);
                return new OutlookPaneController(pane, explorer, view, executable, closed, dockPosition);
            }
            catch
            {
                DeletePane(pane);
                Connect.Release(pane);
                throw;
            }
        }

        private static int RestorePaneLayout(object pane)
        {
            PaneLayout layout = ReadSavedLayout() ?? DefaultLayout;
            if (!TrySetPaneLayoutProperty(() => ((dynamic)pane).DockPosition = layout.Position))
            {
                layout = DefaultLayout;
                TrySetPaneLayoutProperty(() => ((dynamic)pane).DockPosition = layout.Position);
            }
            if (layout.Width > 0)
                TrySetPaneLayoutProperty(() => ((dynamic)pane).Width = layout.Width);
            if (layout.Height > 0)
                TrySetPaneLayoutProperty(() => ((dynamic)pane).Height = layout.Height);
            return layout.Position;
        }

        private static bool TrySetPaneLayoutProperty(Action setProperty)
        {
            try
            {
                setProperty();
                return true;
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error) && !(error is ArgumentException))
                    throw;
                return false;
            }
        }

        private static PaneLayout ReadSavedLayout()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(LayoutSettingsKey))
                    return key == null ? null : PaneLayout.Parse(key.GetValue(LayoutValueName) as string);
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error))
                    throw;
                return null;
            }
        }

        private static object CreateNativePane(ICTPFactory factory, object explorer)
        {
            try
            {
                // Outlook can reject an empty caption. A non-breaking space keeps the caption visually blank.
                object pane = factory.CreateCTP(OutlookPaneControl.ProgId, BlankNativeCaption, explorer);
                if (pane != null)
                    return pane;
            }
            catch (Exception error)
            {
                if (!(error is ArgumentException || error is COMException) || error.HResult != InvalidArgument)
                    throw;
            }
            return factory.CreateCTP(OutlookPaneControl.ProgId, "Переписка", explorer);
        }

        internal void Toggle()
        {
            if (disposed)
                return;
            dynamic native = pane;
            native.Visible = !((bool)native.Visible);
            ObserveVisibility();
        }

        private void ObserveVisibility()
        {
            if (disposed)
                return;

            bool shown;
            try
            {
                shown = ((dynamic)pane).Visible;
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error))
                    throw;
                closed();
                return;
            }

            if (shown == visible)
                return;
            visible = shown;
            view.SetFieldOrderTracking(visible);
            if (visible)
            {
                observedLayout = ReadVisiblePaneLayout();
                ObserveDockPosition();
                if (!listeningFolder || !listeningSelection || !listeningVisible || !listeningDockPosition)
                    poll.Start();
                ObserveSelection();
            }
            else
            {
                FlushLayoutSave();
                observedLayout = null;
                StopReading();
                view.SetStatus("");
            }
        }

        private void OnPoll(object sender, EventArgs args)
        {
            if (!listeningVisible)
                ObserveVisibility();
            if (visible && !listeningDockPosition)
                ObserveDockPosition();
            if (!listeningFolder || !listeningSelection)
                ObserveSelection();
        }

        private void ObserveDockPosition()
        {
            if (disposed)
                return;

            int position;
            try
            {
                position = (int)((dynamic)pane).DockPosition;
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error))
                    throw;
                return;
            }
            if (lastDockPosition != position)
            {
                lastDockPosition = position;
                view.SetDockPosition(position);
                QueueLayoutSave();
            }
        }

        private void OnViewSizeChanged(object sender, EventArgs args)
        {
            QueueLayoutSave();
        }

        private void QueueLayoutSave()
        {
            if (disposed || !visible)
                return;

            layoutChange = Interlocked.Increment(ref nextLayoutChange);
            CaptureLayoutChange();
            saveLayout.Stop();
            saveLayout.Start();
        }

        private void OnSaveLayout(object sender, EventArgs args)
        {
            // Outlook can settle the native dimensions after the hosted control gets resized.
            CaptureLayoutChange();
            FlushLayoutSave();
        }

        private void CaptureLayoutChange()
        {
            PaneLayout layout = ReadVisiblePaneLayout();
            if (layout == null)
                return;

            if (observedLayout != null && !observedLayout.HasSameValues(layout))
            {
                pendingLayout = layout;
                pendingLayoutChange = layoutChange;
            }
            observedLayout = layout;
        }

        private PaneLayout ReadVisiblePaneLayout()
        {
            if (!visible || view.ClientSize.Width <= 0 || view.ClientSize.Height <= 0)
                return null;

            try
            {
                dynamic native = pane;
                if (!(bool)native.Visible)
                    return null;
                int position = (int)native.DockPosition;
                if (position < DockLeft || position > DockFloating)
                    return null;

                int width = PaneLayout.UsesWidth(position) ? (int)native.Width : 0;
                int height = PaneLayout.UsesHeight(position) ? (int)native.Height : 0;
                return PaneLayout.Create(position, width, height);
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error) && !(error is ArgumentException))
                    throw;
                return null;
            }
        }

        private void FlushLayoutSave()
        {
            saveLayout.Stop();
            PaneLayout layout = pendingLayout;
            pendingLayout = null;
            if (layout == null)
                return;

            lock (LayoutStorageLock)
            {
                // A late close must not overwrite edits already saved from another Explorer.
                if (pendingLayoutChange <= lastSavedLayoutChange)
                    return;
                try
                {
                    using (var key = Registry.CurrentUser.CreateSubKey(LayoutSettingsKey))
                        key.SetValue(LayoutValueName, layout.Serialize(), RegistryValueKind.String);
                    lastSavedLayoutChange = pendingLayoutChange;
                }
                catch (Exception error)
                {
                    if (!SettingsFile.IsAccessError(error))
                        throw;
                }
            }
        }

        private sealed class PaneLayout
        {
            internal readonly int Position;
            internal readonly int Width;
            internal readonly int Height;

            internal PaneLayout(int position, int width, int height)
            {
                Position = position;
                Width = width;
                Height = height;
            }

            internal static bool UsesWidth(int position)
            {
                return position == DockLeft || position == DockRight || position == DockFloating;
            }

            internal static bool UsesHeight(int position)
            {
                return position == DockTop || position == DockBottom || position == DockFloating;
            }

            internal static PaneLayout Create(int position, int width, int height)
            {
                if (position < DockLeft || position > DockFloating ||
                    !IsValidExtent(UsesWidth(position), width) || !IsValidExtent(UsesHeight(position), height))
                    return null;
                return new PaneLayout(position, width, height);
            }

            private static bool IsValidExtent(bool used, int extent)
            {
                return used ? extent > 0 && extent <= MaximumExtentPoints : extent == 0;
            }

            internal static PaneLayout Parse(string value)
            {
                if (string.IsNullOrEmpty(value))
                    return null;

                string[] values = value.Split(',');
                int position;
                int width;
                int height;
                if (values.Length != 3 || !TryParseNumber(values[0], out position) ||
                    !TryParseNumber(values[1], out width) || !TryParseNumber(values[2], out height))
                    return null;
                return Create(position, width, height);
            }

            private static bool TryParseNumber(string value, out int number)
            {
                return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out number);
            }

            internal string Serialize()
            {
                return string.Format(CultureInfo.InvariantCulture, "{0},{1},{2}", Position, Width, Height);
            }

            internal bool HasSameValues(PaneLayout other)
            {
                return Position == other.Position && Width == other.Width && Height == other.Height;
            }
        }

        private void ObserveSelection()
        {
            if (disposed || !visible || selectingMail)
                return;

            Tuple<string, string> next;
            string status;
            try
            {
                string entryId;
                string storeId;
                next = Connect.TryReadExplorerMail(explorer, out entryId, out storeId)
                    ? Tuple.Create(entryId, storeId) : null;
                status = next == null ? "Выделите письмо или встречу в Outlook." : "Загрузка переписки…";
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error))
                    throw;
                next = null;
                status = "Не удалось прочитать выделение Outlook.";
            }

            if (hasSelection && Equals(desired, next))
                return;

            hasSelection = true;
            desired = next;
            requestVersion++;
            readRetries = 0;
            ready = false;
            debounce.Stop();
            view.SetStatus(status);
            if (next != null)
            {
                debounce.Interval = SelectionDelay;
                debounce.Start();
            }
        }

        private void OnDebounce(object sender, EventArgs args)
        {
            debounce.Stop();
            ready = true;
            ReadLatest();
        }

        private void ReadLatest()
        {
            if (disposed || !visible || !ready || reading || desired == null)
                return;

            ready = false;
            reading = true;
            int version = requestVersion;
            var client = worker ?? (worker = new PaneWorkerClient(executable));
            // Capture the selection before scheduling worker activity off Outlook's UI thread.
            Tuple<string, string> selection = desired;
            Task<PaneReadResult> pending = Task.Run(() => client.ReadAsync(selection.Item1, selection.Item2));
            pending.ContinueWith(completed =>
            {
                PaneReadResult result = null;
                if (completed.Status != TaskStatus.RanToCompletion)
                    GC.KeepAlive(completed.Exception);
                else
                    result = completed.Result;

                try
                {
                    view.BeginInvoke(new Action(() => CompleteRead(client, version, result)));
                }
                catch (InvalidOperationException)
                {
                    // Outlook may have closed this window while the worker was returning.
                }
            }, TaskScheduler.Default);
        }

        private void CompleteRead(PaneWorkerClient client, int version, PaneReadResult result)
        {
            if (disposed || !visible || !ReferenceEquals(client, worker))
                return;

            reading = false;
            if (requestVersion == version)
            {
                if (result != null && result.CanRetry && readRetries < MaximumReadRetries)
                {
                    readRetries++;
                    debounce.Interval = RetryDelay * readRetries;
                    debounce.Start();
                }
                else if (result == null)
                    view.SetStatus("Не удалось загрузить переписку Outlook.");
                else
                    view.SetConversation(result.Conversation);
            }
            ReadLatest();
        }

        private void OpenMail(string entryId, string storeId)
        {
            if (disposed)
                return;
            if (!Connect.IsMapiId(entryId) || !Connect.IsMapiId(storeId))
            {
                view.ShowNavigationError(ItemUnavailableMessage);
                return;
            }

            object session = null;
            object item = null;
            string errorMessage = ItemUnavailableMessage;
            try
            {
                session = ((dynamic)explorer).Session;
                item = FindExplorerItem(session, entryId, storeId);
                if (item != null)
                {
                    errorMessage = "Не удалось открыть письмо в отдельном окне Outlook.";
                    ((dynamic)item).Display(false);
                    errorMessage = null;
                }
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
            }
            finally
            {
                Connect.Release(item);
                Connect.Release(session);
            }
            if (!disposed)
                view.ShowNavigationError(errorMessage);
        }

        private void SelectMail(string entryId, string storeId)
        {
            if (disposed || selectingMail)
                return;

            string errorMessage;
            selectingMail = true;
            try
            {
                TrySelectMailInExplorer(explorer, entryId, storeId, out errorMessage);
            }
            finally
            {
                selectingMail = false;
                ObserveSelection();
            }
            if (!disposed)
                view.ShowNavigationError(errorMessage);
        }

        internal static bool TrySelectMailInExplorer(object explorer, string entryId, string storeId, out string errorMessage)
        {
            errorMessage = ItemUnavailableMessage;
            if (explorer == null || !Connect.IsMapiId(entryId) || !Connect.IsMapiId(storeId))
                return false;

            dynamic native = explorer;
            object session = null;
            object item = null;
            object previousItem = null;
            object previousFolder = null;
            object targetFolder = null;
            bool selectionTouched = false;
            bool folderChanged = false;
            bool selected = false;
            try
            {
                session = native.Session;
                item = FindExplorerItem(session, entryId, storeId);
                if (item == null)
                    return false;

                errorMessage = ItemNotSelectableMessage;
                previousItem = ReadSingleSelection(explorer);
                if (ReferenceEquals(previousItem, item) || MatchesItem(session, previousItem, entryId, storeId))
                {
                    selected = true;
                    ShowReadingPane(explorer);
                    return true;
                }

                bool? selectable = CanSelectInView(explorer, item);
                if (selectable != false)
                {
                    selectionTouched = true;
                    if (TryReplaceSelection(explorer, item))
                    {
                        selected = true;
                        ShowReadingPane(explorer);
                        return true;
                    }
                    if (selectable == true)
                        return false;
                }

                targetFolder = ((dynamic)item).Parent;
                previousFolder = native.CurrentFolder;
                if (targetFolder == null || previousFolder == null || SameFolder(session, previousFolder, targetFolder))
                    return false;

                folderChanged = true;
                native.CurrentFolder = (dynamic)targetFolder;
                if (CanSelectInView(explorer, item) == false)
                    return false;
                selected = TryReplaceSelection(explorer, item);
                if (selected)
                    ShowReadingPane(explorer);
                return selected;
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
                return false;
            }
            finally
            {
                if (selected)
                    errorMessage = null;
                try
                {
                    if (!selected && (selectionTouched || folderChanged))
                        RestoreExplorerSelection(explorer, folderChanged ? previousFolder : null, previousItem);
                }
                finally
                {
                    Connect.Release(targetFolder);
                    Connect.Release(previousFolder);
                    Connect.Release(previousItem);
                    Connect.Release(item);
                    Connect.Release(session);
                }
            }
        }

        private static object FindExplorerItem(object session, string entryId, string storeId)
        {
            if (session == null)
                return null;

            object item = null;
            try
            {
                item = ((dynamic)session).GetItemFromID(entryId, storeId);
            }
            catch (Exception error)
            {
                if (!((error is ArgumentException || error is COMException) && error.HResult == InvalidArgument) &&
                    !(error is COMException && error.HResult == ItemNotFound))
                    throw;
            }
            if (item != null)
                return item;

            // Some stores reject the StoreID argument. Verify both IDs before using the default lookup.
            item = ((dynamic)session).GetItemFromID(entryId, Type.Missing);
            try
            {
                if (!MatchesItem(session, item, entryId, storeId))
                    return null;
                object match = item;
                item = null;
                return match;
            }
            finally
            {
                Connect.Release(item);
            }
        }

        private static object ReadSingleSelection(object explorer)
        {
            object selection = ((dynamic)explorer).Selection;
            try
            {
                return selection != null && (int)((dynamic)selection).Count == 1 ? ((dynamic)selection)[1] : null;
            }
            finally
            {
                Connect.Release(selection);
            }
        }

        private static bool MatchesItem(object session, object item, string entryId, string storeId)
        {
            if (item == null)
                return false;

            object folder = null;
            try
            {
                if (!SameOutlookId(session, ((dynamic)item).EntryID, entryId))
                    return false;
                folder = ((dynamic)item).Parent;
                return folder != null && SameOutlookId(session, ((dynamic)folder).StoreID, storeId);
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
                return false;
            }
            finally
            {
                Connect.Release(folder);
            }
        }

        private static bool SameFolder(object session, object current, object target)
        {
            return ReferenceEquals(current, target) ||
                (SameOutlookId(session, ((dynamic)current).StoreID, ((dynamic)target).StoreID) &&
                 SameOutlookId(session, ((dynamic)current).EntryID, ((dynamic)target).EntryID));
        }

        private static bool SameOutlookId(object session, string first, string second)
        {
            if (string.IsNullOrEmpty(first) || string.IsNullOrEmpty(second))
                return false;
            if (string.Equals(first, second, StringComparison.OrdinalIgnoreCase))
                return true;
            try { return ((dynamic)session).CompareEntryIDs(first, second); }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
                return false;
            }
        }

        private static bool? CanSelectInView(object explorer, object item)
        {
            try
            {
                return ((dynamic)explorer).IsItemSelectableInView((dynamic)item);
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
                // Outlook raises an error for this query in conversation views.
                return null;
            }
        }

        private static bool TryReplaceSelection(object explorer, object item)
        {
            try
            {
                // AddToSelection only updates the reading pane when the previous selection is empty.
                ((dynamic)explorer).ClearSelection();
                ((dynamic)explorer).AddToSelection((dynamic)item);
                return true;
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
                return false;
            }
        }

        private static void RestoreExplorerSelection(object explorer, object folder, object item)
        {
            object current = null;
            try
            {
                if (folder != null)
                    ((dynamic)explorer).CurrentFolder = (dynamic)folder;
                if (item != null)
                {
                    current = ReadSingleSelection(explorer);
                    if (!ReferenceEquals(current, item) && CanSelectInView(explorer, item) != false)
                        TryReplaceSelection(explorer, item);
                }
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
            }
            finally
            {
                Connect.Release(current);
            }
        }

        private static void ShowReadingPane(object explorer)
        {
            try
            {
                if (!(bool)((dynamic)explorer).IsPaneVisible(ReadingPane))
                    ((dynamic)explorer).ShowPane(ReadingPane, true);
            }
            catch (Exception error)
            {
                if (!IsNavigationFailure(error))
                    throw;
                // Some Outlook views can select the item without supporting the reading pane.
            }
        }

        private static bool IsNavigationFailure(Exception error)
        {
            return IsEventFailure(error) || error is UnauthorizedAccessException;
        }

        private void OnViewDisposed(object sender, EventArgs args)
        {
            if (!disposed)
                closed();
        }

        private void StopReading()
        {
            poll.Stop();
            debounce.Stop();
            hasSelection = ready = reading = false;
            desired = null;
            requestVersion++;
            var previous = worker;
            worker = null;
            if (previous != null)
                previous.Dispose();
        }

        internal void Close(bool delete)
        {
            if (disposed)
                return;
            if (saveLayout.Enabled && !view.IsDisposed)
                CaptureLayoutChange();
            disposed = true;
            FlushLayoutSave();
            StopReading();
            view.OpenMail -= OpenMail;
            view.SelectMail -= SelectMail;
            view.Disposed -= OnViewDisposed;
            view.SizeChanged -= OnViewSizeChanged;
            if (listeningFolder)
                Disconnect(explorer, ExplorerEvents, ExplorerFolderSwitch, selectionChanged);
            if (listeningSelection)
                Disconnect(explorer, ExplorerEvents, ExplorerSelectionChange, selectionChanged);
            if (listeningClose)
                Disconnect(explorer, ExplorerEvents, ExplorerClose, closed);
            if (listeningVisible)
                Disconnect(pane, TaskPaneEvents, PaneVisibleStateChange, visibleStateChanged);
            if (listeningDockPosition)
                Disconnect(pane, TaskPaneEvents, PaneDockPositionStateChange, dockPositionChanged);
            debounce.Dispose();
            poll.Dispose();
            saveLayout.Dispose();
            if (delete && !view.IsDisposed)
                DeletePane(pane);
            Connect.Release(pane);
            Connect.Release(explorer);
        }

        private static bool TryConnect(object source, Guid eventInterface, int id, Delegate callback)
        {
            try
            {
                ComEventsHelper.Combine(source, eventInterface, id, callback);
                return true;
            }
            catch (Exception error)
            {
                if (!IsEventFailure(error))
                    throw;
                return false;
            }
        }

        private static void Disconnect(object source, Guid eventInterface, int id, Delegate callback)
        {
            try
            {
                ComEventsHelper.Remove(source, eventInterface, id, callback);
            }
            catch (Exception error)
            {
                if (!IsEventFailure(error))
                    throw;
                // Outlook may have already disconnected the native event source.
            }
        }

        private static void DeletePane(object pane)
        {
            try
            {
                ((dynamic)pane).Delete();
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error))
                    throw;
                // The Explorer may already have removed the pane.
            }
        }

        private static bool IsOfficeFailure(Exception error)
        {
            return error is COMException || error is InvalidComObjectException || error is RuntimeBinderException;
        }

        private static bool IsEventFailure(Exception error)
        {
            return IsOfficeFailure(error) || error is ArgumentException || error is InvalidCastException;
        }
    }
}
