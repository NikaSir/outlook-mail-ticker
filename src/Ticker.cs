using System;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;

[assembly: AssemblyVersion("0.4.12.0")]

namespace OutlookMailTicker
{
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            bool demo = args.Length == 1 && string.Equals(args[0], "--demo", StringComparison.OrdinalIgnoreCase);
            bool first;
            string instanceName = demo ? "Local\\OutlookMailTicker.Demo" : "Local\\OutlookMailTicker";
            using (var instance = new Mutex(true, instanceName, out first))
            {
                if (!first)
                {
                    MessageBox.Show("Строка уже запущена. Найдите её значок в области уведомлений Windows.",
                        "Почта Outlook", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (var ticker = new TickerContext(demo))
                {
                    Application.Run(ticker);
                }
            }
        }
    }

    internal sealed class TickerContext : ApplicationContext
    {
        private readonly bool demo;
        private readonly OutlookReader reader;
        private readonly TickerWindow window;
        private readonly NotifyIcon tray;
        private readonly TrayMailAnimation trayAnimation;
        private readonly ContextMenuStrip menu;
        private readonly ToolStripMenuItem status;
        private readonly ToolStripMenuItem toggle;
        private readonly ToolStripMenuItem open;
        private readonly Timer poll;
        private readonly Timer animation;
        private readonly Timer outlookWatch;
        private readonly Timer exitDeadline;
        private readonly Icon icon;
        private readonly Font interfaceFont;
        private readonly Stopwatch animationClock;
        private readonly Stopwatch outlookClock;
        private readonly OutlookLifecycle lifecycle;
        private readonly OutlookLaunchPolicy launchPolicy;
        private readonly MailPreview[] sampleMessages;

        private TickerOptions options;
        private MailPreview[] messages;
        private MailPreview[] cachedSnapshot;
        private string refreshStatus;
        private UnreadWindow unreadWindow;
        private bool hidden;
        private bool working;
        private bool checkingOutlook;
        private bool refreshRequested;
        private bool focusRequested;
        private bool exiting;
        private bool closeStarted;
        private bool exitFinished;
        private bool startupLaunch;
        private bool? outlookRunning;
        private string outlookIssue;
        private CancellationTokenSource scanCancellation;
        private CancellationTokenSource launchCancellation;
        private MailPreview pendingOpen;
        private Action<TickerFolder> pendingFolderPick;

        private bool HasMessages { get { return messages != null && messages.Length > 0; } }

        internal TickerContext(bool demo)
        {
            this.demo = demo;
            if (demo)
                sampleMessages = CreateSampleMessages();
            else
                reader = new OutlookReader();

            options = TickerOptions.Load(demo);
            icon = TrayMailAnimation.LoadIcon("Ticker.ico", new Size(32, 32)) ??
                Icon.ExtractAssociatedIcon(Application.ExecutablePath) ?? (Icon)SystemIcons.Information.Clone();
            window = new TickerWindow(demo, options);
            // Create the handle on the UI thread before an Outlook operation can complete.
            IntPtr uiHandle = window.Handle;
            window.OpenRequested += delegate(MailPreview message) { RequestOpen(message, false); };
            window.DoubleClickRequested += OnTickerDoubleClick;

            interfaceFont = new Font("Segoe UI", 10f, FontStyle.Regular, GraphicsUnit.Point);
            menu = new ContextMenuStrip { Font = interfaceFont };
            status = new ToolStripMenuItem { Enabled = false };
            toggle = new ToolStripMenuItem("Скрыть строку", null, delegate { Toggle(); });
            open = new ToolStripMenuItem("Открыть письмо", null, delegate { RequestOpen(window.Leading, false); });
            menu.Items.Add(status);
            menu.Items.Add(toggle);
            menu.Items.Add("Непрочитанные письма…", null, delegate { ShowUnread(); });
            if (!demo)
            {
                menu.Items.Add(open);
                menu.Items.Add("Обновить сейчас", null, delegate { RequestRefresh(); });
            }
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Настройки…", null, delegate { Configure(); });
            menu.Items.Add(new ToolStripSeparator());
            string version = typeof(Program).Assembly.GetName().Version.ToString(3);
            menu.Items.Add(new ToolStripMenuItem("Версия " + version) { Enabled = false });
            menu.Items.Add("Выход", null, delegate { RequestExit(); });
            foreach (ToolStripMenuItem item in menu.Items.OfType<ToolStripMenuItem>())
                item.Font = interfaceFont;
            window.ContextMenuStrip = menu;
            window.FormClosing += delegate(object sender, FormClosingEventArgs args)
            {
                if (args.CloseReason == CloseReason.UserClosing && !exitFinished)
                {
                    args.Cancel = true;
                    window.BeginInvoke(new MethodInvoker(RequestExit));
                }
            };
            menu.Opening += delegate
            {
                if (exiting)
                {
                    foreach (ToolStripItem item in menu.Items)
                        item.Enabled = false;
                    return;
                }
                open.Enabled = window.Leading != null;
            };

            tray = new NotifyIcon { ContextMenuStrip = menu, Text = "Почта Outlook" };
            trayAnimation = new TrayMailAnimation(tray, icon);
            tray.Visible = true;
            tray.DoubleClick += delegate { ShowUnread(); };
            window.LayoutSaveFailed += error => NotifyError("Не удалось сохранить положение или прозрачность плашки.", error);

            poll = new Timer { Interval = 15000 };
            poll.Tick += delegate { if (!working && outlookRunning == true) RequestRefresh(); };
            animation = new Timer { Interval = 25 };
            animation.Tick += delegate { Animate(); };
            animationClock = new Stopwatch();
            window.VisibleChanged += delegate { UpdateAnimation(); };
            menu.Opened += delegate { UpdateAnimation(); };
            menu.Closed += delegate { UpdateAnimation(); };

            if (!demo)
            {
                lifecycle = new OutlookLifecycle();
                launchPolicy = new OutlookLaunchPolicy(options.LaunchOutlook);
                outlookClock = Stopwatch.StartNew();
                outlookWatch = new Timer { Interval = 3000 };
                outlookWatch.Tick += delegate { WatchOutlook(); };
                exitDeadline = new Timer { Interval = 12000 };
                exitDeadline.Tick += delegate
                {
                    FinishExit("Outlook не успел завершиться. Проверьте его окна и открытые черновики.");
                };
                SetMessages(null, "Подключение к Outlook");
                WatchOutlook();
                outlookWatch.Start();
                poll.Start();
            }
            else
            {
                RequestRefresh();
            }
        }

        private void Configure()
        {
            Action<Action<TickerFolder>> pickFolder = demo ? null : (Action<Action<TickerFolder>>)RequestFolder;
            using (var dialog = new TickerSettingsDialog(options, window.Transparency, demo, pickFolder, interfaceFont))
            {
                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                bool filtersChanged = FiltersChanged(options, dialog.Result);
                if (options.Visibility != dialog.Result.Visibility)
                    hidden = false;
                options = dialog.Result;
                if (!options.KeepOutlookRunning && !startupLaunch && launchCancellation != null)
                    launchCancellation.Cancel();
                Exception saveError;
                if (!options.TrySave(demo, out saveError))
                    NotifyError("Не удалось сохранить настройки. Изменения действуют до выхода из программы.", saveError);
                window.ApplyOptions(options);
                if (window.Transparency != dialog.ResultTransparency)
                    window.ChangeTransparency(dialog.ResultTransparency);
                switch (dialog.ResultPlacement)
                {
                    case TickerSettingsDialog.PlacementAction.Stretch:
                        window.StretchToScreen();
                        break;
                    case TickerSettingsDialog.PlacementAction.Reset:
                        window.ResetPlacement();
                        break;
                }

                if (filtersChanged)
                {
                    if (!demo && outlookRunning == true)
                    {
                        if (scanCancellation != null)
                            scanCancellation.Cancel();
                        ShowCachedMessages("Обновление списка писем");
                    }
                    RequestRefresh();
                }
                else
                {
                    UpdateVisibility();
                }
            }
        }

        private static bool FiltersChanged(TickerOptions previous, TickerOptions next)
        {
            return previous.Importance != next.Importance ||
                previous.MinAgeMinutes != next.MinAgeMinutes ||
                previous.MaxAgeMinutes != next.MaxAgeMinutes ||
                !(previous.ExcludedSenderAddresses ?? new string[0])
                    .SequenceEqual(next.ExcludedSenderAddresses ?? new string[0], StringComparer.OrdinalIgnoreCase) ||
                !ExcludedFolderKeys(previous).SequenceEqual(ExcludedFolderKeys(next), StringComparer.OrdinalIgnoreCase);
        }

        private static System.Collections.Generic.IEnumerable<string> ExcludedFolderKeys(TickerOptions value)
        {
            return (value.ExcludedFolders ?? new TickerFolder[0])
                .Select(folder => folder.StoreId + "\n" + folder.EntryId);
        }

        private void RequestFolder(Action<TickerFolder> complete)
        {
            if (demo || exiting)
            {
                complete(null);
                return;
            }

            pendingFolderPick = complete;
            SuspendScanForInteraction();
            ProcessPending();
        }

        private void RequestRefresh()
        {
            if (exiting)
            {
                ProcessPending();
                return;
            }

            if (demo)
            {
                DateTime now = DateTime.Now;
                SetMessages(sampleMessages.Where(message => OutlookReader.MatchesFilter(message, options, now)).ToArray());
                return;
            }

            if (outlookRunning != true)
                return;

            refreshRequested = true;
            ProcessPending();
        }

        private void ProcessPending()
        {
            if (working)
                return;

            if (exiting)
            {
                CloseOutlookWhenReady();
                return;
            }

            if (pendingFolderPick != null)
            {
                Action<TickerFolder> complete = pendingFolderPick;
                pendingFolderPick = null;
                RunOnOutlookThread(reader.PickFolder, delegate(TickerFolder folder, Exception error)
                {
                    if (error != null)
                        NotifyError("Не удалось выбрать папку. Откройте классический Outlook.", error);
                    complete(folder);
                    ProcessPending();
                });
                return;
            }

            if (pendingOpen != null)
            {
                OpenPending();
                return;
            }

            if (refreshRequested && outlookRunning == true)
            {
                refreshRequested = false;
                StartRefresh();
            }
        }

        private void StartRefresh()
        {
            TickerOptions requested = options;
            MailPreview[] previous = cachedSnapshot;
            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            scanCancellation = cancellation;
            RunOnOutlookThread(delegate
            {
                OutlookReadResult result = reader.ReadLatest(requested, token);
                if (result == null)
                    return null;
                MailPreview[] snapshot = result.HasMailData || previous != null ? result.MergeWith(previous) : null;
                token.ThrowIfCancellationRequested();
                MailPreview[] visible = FilterSnapshot(snapshot, requested, DateTime.Now);
                return new RefreshResult(snapshot, visible, result.Failure);
            }, delegate(RefreshResult result, Exception error)
            {
                scanCancellation = null;
                bool cancelled = token.IsCancellationRequested;
                cancellation.Dispose();
                if (!exiting && outlookRunning == true && !cancelled)
                {
                    if (error != null)
                        ShowCachedMessages("Ошибка чтения папок Outlook (" + ErrorCode(error) + ")");
                    else if (result == null)
                        ShowCachedMessages("Ожидание подключения к Outlook");
                    else
                    {
                        cachedSnapshot = result.Snapshot;
                        SetMessages(result.VisibleMessages, result.Failure == null ? null :
                            "Часть папок Outlook недоступна (" + ErrorCode(result.Failure) + ")");
                    }
                }

                ProcessPending();
            });
        }

        private void SuspendScanForInteraction()
        {
            if (scanCancellation == null)
                return;
            refreshRequested = true;
            scanCancellation.Cancel();
        }

        private sealed class RefreshResult
        {
            internal readonly MailPreview[] Snapshot;
            internal readonly MailPreview[] VisibleMessages;
            internal readonly Exception Failure;

            internal RefreshResult(MailPreview[] snapshot, MailPreview[] visibleMessages, Exception failure)
            {
                Snapshot = snapshot;
                VisibleMessages = visibleMessages;
                Failure = failure;
            }
        }

        internal static MailPreview[] FilterSnapshot(MailPreview[] snapshot, TickerOptions options, DateTime now)
        {
            return snapshot == null ? null : OutlookReader.ApplyFilters(snapshot, options, now);
        }

        private void ShowCachedMessages(string statusText)
        {
            SetMessages(FilterSnapshot(cachedSnapshot, options, DateTime.Now), statusText);
        }

        private void SetMessages(MailPreview[] result, string customStatus = null)
        {
            messages = result;
            refreshStatus = customStatus;
            if (refreshStatus == null)
            {
                if (result == null)
                    refreshStatus = outlookIssue ?? "Ожидание классического Outlook";
                else if (!HasMessages)
                    refreshStatus = FiltersChanged(new TickerOptions(), options)
                        ? "Нет писем по фильтру" : "Нет непрочитанных писем";
            }

            window.SetMessages(messages);
            trayAnimation.Update(HasMessages);
            if (unreadWindow != null)
                unreadWindow.SetMessages(messages, refreshStatus);

            string text = refreshStatus ?? (demo ? "Предпросмотр" : "Писем в строке: " + messages.Length);
            status.Text = text;
            tray.Text = text.Length <= 63 ? text : text.Substring(0, 62) + "…";
            if (!HasMessages)
                window.SetEmptyCaption(text);

            UpdateVisibility();
            UpdateAnimation();
        }

        private void UpdateVisibility()
        {
            toggle.Enabled = options.Visibility != TickerVisibility.Never;
            toggle.Text = hidden ? "Показать строку" : "Скрыть строку";
            bool hasContent = HasMessages || options.Visibility == TickerVisibility.Always;
            if (exiting || hidden || !toggle.Enabled || !hasContent)
            {
                window.Hide();
                return;
            }

            window.FitToScreen();
            if (!window.Visible)
                window.Show();
            window.RenderFrame();
        }

        private void Toggle()
        {
            hidden = !hidden;
            UpdateVisibility();
        }

        private void Animate()
        {
            if (!animation.Enabled)
                return;
            long delta = animationClock.ElapsedMilliseconds;
            animationClock.Restart();
            if (window.PointerOver || window.IsDragging)
                return;
            window.Advance(Math.Min(delta, 100));
        }

        private void UpdateAnimation()
        {
            bool shouldAnimate = !exiting && window.Visible && HasMessages && !menu.Visible;
            if (shouldAnimate && !animation.Enabled)
            {
                animationClock.Restart();
                animation.Start();
            }
            else if (!shouldAnimate && animation.Enabled)
            {
                animation.Stop();
                animationClock.Stop();
            }
        }

        private void WatchOutlook()
        {
            if (exiting || checkingOutlook || launchCancellation != null)
                return;
            checkingOutlook = true;
            RunBackground(lifecycle.IsRunning, OutlookChecked, false);
        }

        private void OutlookChecked(bool running, Exception error)
        {
            checkingOutlook = false;
            if (exiting)
                return;
            if (error != null)
            {
                ReportOutlookIssue("Не удалось проверить запуск Outlook", error, false);
                return;
            }

            bool started = running && (outlookRunning != true || outlookIssue != null);
            bool stopped = !running && outlookRunning != false;
            outlookRunning = running;
            if (running)
                outlookIssue = null;
            if (started)
                RequestRefresh();
            else if (stopped)
            {
                if (scanCancellation != null)
                    scanCancellation.Cancel();
                cachedSnapshot = null;
                refreshRequested = false;
                SetMessages(null);
            }

            bool launchAtStartup = launchPolicy.StartupLaunchPending;
            if (!launchPolicy.ShouldLaunch(running, options.KeepOutlookRunning, outlookClock.ElapsedMilliseconds))
                return;

            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            launchCancellation = cancellation;
            startupLaunch = launchAtStartup;
            RunBackground(delegate
            {
                lifecycle.Launch(() => !token.IsCancellationRequested);
                return true;
            }, delegate(bool launched, Exception launchError)
            {
                launchCancellation = null;
                cancellation.Dispose();
                launchPolicy.LaunchCompleted(launched, outlookClock.ElapsedMilliseconds);
                if (exiting)
                {
                    CloseOutlookWhenReady();
                    return;
                }
                if (launchError is OperationCanceledException)
                    return;
                if (launchError != null)
                    ReportOutlookIssue("Не удалось запустить классический Outlook", launchError, true);
                else
                {
                    outlookIssue = null;
                    SetMessages(null, "Запуск классического Outlook…");
                }
            }, false);
        }

        private void ReportOutlookIssue(string message, Exception error, bool showLaunchReason)
        {
            string text = message + " (" + ErrorCode(error) + ")";
            if (outlookIssue == text)
                return;
            outlookIssue = text;
            ShowCachedMessages(text);
            string detail = showLaunchReason && error is InvalidOperationException ? error.Message : message;
            NotifyError(detail, error);
        }

        private void RequestExit()
        {
            if (exiting)
                return;
            exiting = true;
            if (scanCancellation != null)
                scanCancellation.Cancel();
            if (launchCancellation != null)
                launchCancellation.Cancel();
            poll.Stop();
            animation.Stop();
            trayAnimation.Stop();
            if (outlookWatch != null)
                outlookWatch.Stop();

            if (demo || !options.CloseOutlookOnExit)
            {
                FinishExit(null);
                return;
            }

            window.Hide();
            if (unreadWindow != null)
                unreadWindow.Hide();
            status.Text = "Закрытие Outlook…";
            tray.Text = status.Text;
            exitDeadline.Start();
            CloseOutlookWhenReady();
        }

        private void CloseOutlookWhenReady()
        {
            if (working || launchCancellation != null || closeStarted || exitFinished)
                return;

            closeStarted = true;
            RunOnOutlookThread(lifecycle.Close, delegate(OutlookCloseResult result, Exception error)
            {
                if (error != null)
                    FinishExit("Не удалось закрыть Outlook (" + ErrorCode(error) + "). Закройте его окно вручную.");
                else if (result == OutlookCloseResult.PendingUser)
                    FinishExit("Outlook остался открыт. Проверьте его окна и ответьте на запрос сохранения, если он появился.");
                else if (result == OutlookCloseResult.TimedOut)
                    FinishExit("Outlook ещё завершает работу. Проверьте его состояние.");
                else
                    FinishExit(null);
            });
        }

        private void FinishExit(string warning)
        {
            if (exitFinished)
                return;
            exitFinished = true;
            if (exitDeadline != null)
                exitDeadline.Stop();
            if (!string.IsNullOrEmpty(warning))
                MessageBox.Show(warning, "Почта Outlook", MessageBoxButtons.OK, MessageBoxIcon.Information);
            ExitThread();
        }

        private void ShowUnread()
        {
            if (exiting)
                return;
            if (unreadWindow == null)
            {
                unreadWindow = new UnreadWindow(demo, delegate(MailPreview message) { RequestOpen(message, false); });
                unreadWindow.FormClosed += delegate { unreadWindow = null; };
                unreadWindow.SetMessages(messages, refreshStatus);
                unreadWindow.Show();
            }
            if (unreadWindow.WindowState == FormWindowState.Minimized)
                unreadWindow.WindowState = FormWindowState.Normal;
            unreadWindow.Activate();
        }

        private void OnTickerDoubleClick(MailPreview message)
        {
            if (options.DoubleClick == TickerDoubleClick.UnreadList)
                ShowUnread();
            else
                RequestOpen(message, true);
        }

        private void RequestOpen(MailPreview mail, bool focus)
        {
            if (demo || exiting || mail == null)
                return;

            pendingOpen = mail;
            focusRequested = focus;
            SuspendScanForInteraction();
            ProcessPending();
        }

        private void OpenPending()
        {
            MailPreview mail = pendingOpen;
            bool focus = focusRequested;
            pendingOpen = null;
            RunOnOutlookThread(delegate
            {
                if (focus)
                    reader.Focus(mail);
                else
                    reader.Open(mail);
                return true;
            }, delegate(bool result, Exception error)
            {
                if (error != null)
                    NotifyError("Письмо недоступно. Проверьте, что Outlook открыт и письмо на месте.", error);

                refreshRequested = outlookRunning == true;
                ProcessPending();
            });
        }

        private void NotifyError(string message, Exception error)
        {
            tray.ShowBalloonTip(4500, "Почта Outlook", message + " (" + ErrorCode(error) + ")", ToolTipIcon.Info);
        }

        private void RunOnOutlookThread<T>(Func<T> operation, Action<T, Exception> complete)
        {
            working = true;
            RunBackground(operation, delegate(T result, Exception error)
            {
                working = false;
                complete(result, error);
            }, true);
        }

        private void RunBackground<T>(Func<T> operation, Action<T, Exception> complete, bool sta)
        {
            ThreadStart work = delegate
            {
                T result = default(T);
                Exception problem = null;
                try
                {
                    result = operation();
                }
                catch (Exception error)
                {
                    problem = error;
                }

                try
                {
                    window.BeginInvoke(new Action(delegate { complete(result, problem); }));
                }
                catch (InvalidOperationException)
                {
                    // The ticker was closed while Outlook was processing the request.
                }
            };

            if (sta)
            {
                var thread = new Thread(work) { IsBackground = true };
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
            }
            else
            {
                ThreadPool.QueueUserWorkItem(delegate { work(); });
            }
        }

        private static string ErrorCode(Exception error)
        {
            return "0x" + unchecked((uint)error.GetBaseException().HResult).ToString("X8");
        }

        private static MailPreview[] CreateSampleMessages()
        {
            DateTime now = DateTime.Now;
            return new[]
            {
                new MailPreview { EntryId = "1", Sender = "Ирина Петрова", Subject = "Утверждение комплекта документации",
                    SenderAddress = "irina@example.com", Recipient = "Николай Волков; Ольга Соколова; Конструкторский отдел",
                    FolderName = @"Рабочая почта\Проекты\Документация", SizeBytes = 31000,
                    Importance = TickerImportance.High, Received = now },
                new MailPreview { EntryId = "2", Sender = "Алексей Смирнов", Subject = "Протокол встречи готов",
                    SenderAddress = "alexey@example.com", Recipient = "Проектная группа",
                    FolderName = @"Рабочая почта\Входящие", SizeBytes = 78000,
                    Importance = TickerImportance.Normal, Received = now.AddMinutes(-11) },
                new MailPreview { EntryId = "3", Sender = "Отдел материаловедения", Subject = "Результаты испытаний образцов",
                    SenderAddress = "materials@example.com", Recipient = "Николай",
                    FolderName = @"Рабочая почта\Испытания\Декабрь", SizeBytes = 11500,
                    Importance = TickerImportance.Normal, Received = now.AddHours(-2) },
                new MailPreview { EntryId = "4", Sender = "Ольга Соколова", Subject = "График согласования на неделю",
                    SenderAddress = "olga@example.com", Recipient = "Николай",
                    FolderName = @"Второй ящик\Планирование", SizeBytes = 2600000,
                    Importance = TickerImportance.Low, Received = now.AddDays(-1) }
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                exiting = true;
                if (scanCancellation != null)
                {
                    scanCancellation.Cancel();
                    scanCancellation.Dispose();
                }
                if (launchCancellation != null)
                {
                    launchCancellation.Cancel();
                    launchCancellation.Dispose();
                }
                poll.Dispose();
                animation.Dispose();
                if (outlookWatch != null)
                    outlookWatch.Dispose();
                if (exitDeadline != null)
                    exitDeadline.Dispose();
                tray.Visible = false;
                trayAnimation.Dispose();
                tray.Dispose();
                if (unreadWindow != null)
                    unreadWindow.Dispose();
                window.Dispose();
                menu.Dispose();
                interfaceFont.Dispose();
                icon.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
