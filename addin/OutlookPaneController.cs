using System;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;
using OutlookMailTicker;

namespace NikaS.OutlookMailTicker.Addin
{
    internal sealed class OutlookPaneController
    {
        private const int DockRight = 2;
        private const int DefaultWidthPoints = 315;
        private const string BlankNativeCaption = "\u00A0";
        private const int InvalidArgument = unchecked((int)0x80070057);
        private const int ExplorerFolderSwitch = 61442;
        private const int ExplorerSelectionChange = 61447;
        private const int ExplorerClose = 61448;
        private const int PaneVisibleStateChange = 1;
        private const int PaneDockPositionStateChange = 2;
        private static readonly Guid ExplorerEvents = new Guid("0006300F-0000-0000-C000-000000000046");
        private static readonly Guid TaskPaneEvents = new Guid("000C033C-0000-0000-C000-000000000046");
        private readonly object pane;
        private readonly object explorer;
        private readonly OutlookPaneControl view;
        private readonly string executable;
        private readonly Action closed;
        private readonly Action selectionChanged;
        private readonly Action<object> visibleStateChanged;
        private readonly Action<object> dockPositionChanged;
        private readonly Timer debounce = new Timer { Interval = 200 };
        private readonly Timer poll = new Timer { Interval = 300 };
        private PaneWorkerClient worker;
        private Tuple<string, string> desired;
        private bool hasSelection;
        private bool listeningFolder;
        private bool listeningSelection;
        private bool listeningClose;
        private bool listeningVisible;
        private bool listeningDockPosition;
        private bool visible;
        private bool ready;
        private bool reading;
        private bool disposed;
        private int requestVersion;

        private OutlookPaneController(object pane, object explorer, OutlookPaneControl view, string executable, Action closed)
        {
            this.pane = pane;
            this.explorer = explorer;
            this.view = view;
            this.executable = executable;
            this.closed = closed;
            selectionChanged = ObserveSelection;
            visibleStateChanged = delegate { ObserveVisibility(); };
            dockPositionChanged = delegate { ObserveDockPosition(); };
            debounce.Tick += OnDebounce;
            poll.Tick += OnPoll;
            view.OpenMail += OpenMail;
            view.Disposed += OnViewDisposed;
            listeningFolder = TryConnect(explorer, ExplorerEvents, ExplorerFolderSwitch, selectionChanged);
            listeningSelection = TryConnect(explorer, ExplorerEvents, ExplorerSelectionChange, selectionChanged);
            listeningClose = TryConnect(explorer, ExplorerEvents, ExplorerClose, closed);
            listeningVisible = TryConnect(pane, TaskPaneEvents, PaneVisibleStateChange, visibleStateChanged);
            listeningDockPosition = TryConnect(pane, TaskPaneEvents, PaneDockPositionStateChange, dockPositionChanged);
        }

        internal static OutlookPaneController Create(ICTPFactory factory, object explorer, string executable, Action closed)
        {
            bool blankCaptionRequested;
            object pane = CreateNativePane(factory, explorer, out blankCaptionRequested);
            if (pane == null)
                throw new InvalidOperationException("Outlook did not return a custom task pane.");

            try
            {
                dynamic native = pane;
                native.DockPosition = DockRight;
                native.Width = DefaultWidthPoints;
                OutlookPaneControl view = native.ContentControl as OutlookPaneControl;
                if (view == null)
                    throw new InvalidOperationException("Outlook did not activate the conversation control.");

                view.SetCompactCaptionVisible(blankCaptionRequested && HasBlankNativeCaption(pane));
                view.SetDockPosition(DockRight);
                return new OutlookPaneController(pane, explorer, view, executable, closed);
            }
            catch
            {
                DeletePane(pane);
                Connect.Release(pane);
                throw;
            }
        }

        private static object CreateNativePane(ICTPFactory factory, object explorer, out bool blankCaptionRequested)
        {
            blankCaptionRequested = false;
            try
            {
                // Outlook can reject an empty caption. A non-breaking space keeps the caption visually blank.
                object pane = factory.CreateCTP(OutlookPaneControl.ProgId, BlankNativeCaption, explorer);
                if (pane != null)
                {
                    blankCaptionRequested = true;
                    return pane;
                }
            }
            catch (Exception error)
            {
                if (!(error is ArgumentException || error is COMException) || error.HResult != InvalidArgument)
                    throw;
            }
            return factory.CreateCTP(OutlookPaneControl.ProgId, "Переписка", explorer);
        }

        private static bool HasBlankNativeCaption(object pane)
        {
            try
            {
                return string.IsNullOrWhiteSpace((string)((dynamic)pane).Title);
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error))
                    throw;
                return false;
            }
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
            if (visible)
            {
                ObserveDockPosition();
                if (!listeningFolder || !listeningSelection || !listeningVisible || !listeningDockPosition)
                    poll.Start();
                ObserveSelection();
            }
            else
            {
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
            view.SetDockPosition(position);
        }

        private void ObserveSelection()
        {
            if (disposed || !visible)
                return;

            Tuple<string, string> next;
            string status;
            try
            {
                string entryId;
                string storeId;
                next = Connect.TryReadExplorerMail(explorer, out entryId, out storeId)
                    ? Tuple.Create(entryId, storeId) : null;
                status = next == null ? "Выделите одно письмо в списке Outlook." : "Загрузка переписки…";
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
            ready = false;
            debounce.Stop();
            view.SetStatus(status);
            if (next != null)
                debounce.Start();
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
            Task<PaneConversation> pending = client.ReadAsync(desired.Item1, desired.Item2);
            pending.ContinueWith(completed =>
            {
                PaneConversation result = null;
                bool failed = completed.Status != TaskStatus.RanToCompletion;
                if (failed)
                    GC.KeepAlive(completed.Exception);
                else
                    result = completed.Result;

                try
                {
                    view.BeginInvoke(new Action(() => CompleteRead(client, version, result, failed)));
                }
                catch (InvalidOperationException)
                {
                    // Outlook may have closed this window while the worker was returning.
                }
            }, TaskScheduler.Default);
        }

        private void CompleteRead(PaneWorkerClient client, int version, PaneConversation result, bool failed)
        {
            if (disposed || !visible || !ReferenceEquals(client, worker))
                return;

            reading = false;
            if (requestVersion == version)
            {
                if (failed || result == null)
                    view.SetStatus("Не удалось загрузить переписку Outlook.");
                else
                    view.SetConversation(result);
            }
            ReadLatest();
        }

        private void OpenMail(string entryId, string storeId)
        {
            if (disposed || !Connect.IsMapiId(entryId) || !Connect.IsMapiId(storeId))
                return;

            object application = null;
            object session = null;
            object item = null;
            try
            {
                application = ((dynamic)explorer).Application;
                session = ((dynamic)application).Session;
                item = ((dynamic)session).GetItemFromID(entryId, storeId);
                if (item != null)
                    ((dynamic)item).Display(false);
            }
            catch (Exception error)
            {
                if (!IsOfficeFailure(error))
                    throw;
                MessageBox.Show(view, "Не удалось открыть выбранное письмо в Outlook.", "Переписка Outlook",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally
            {
                Connect.Release(item);
                Connect.Release(session);
                Connect.Release(application);
            }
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
            disposed = true;
            StopReading();
            view.OpenMail -= OpenMail;
            view.Disposed -= OnViewDisposed;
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
