using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal class NikaSWindow : Form
    {
        private const int ResizeInset = 6;
        private const int CornerGripSize = 16;
        private const int WmGetMinMaxInfo = 0x0024;
        private const int WmNcCalcSize = 0x0083;
        private const int WmNcHitTest = 0x0084;
        private const int WmNcLeftButtonDown = 0x00A1;
        private const int WmSystemCommand = 0x0112;
        private const int ScMinimize = 0xF020;
        private const int ScMaximize = 0xF030;
        private const int ScRestore = 0xF120;
        private const int HtCaption = 2;
        private const int HtClient = 1;
        private const int HtLeft = 10;
        private const int HtRight = 11;
        private const int HtTop = 12;
        private const int HtTopLeft = 13;
        private const int HtTopRight = 14;
        private const int HtBottom = 15;
        private const int HtBottomLeft = 16;
        private const int HtBottomRight = 17;
        private const uint RefreshNonClientFrame = 0x0037;
        private const int DwmCornerPreference = 33;
        private const int DwmBorderColor = 34;
        private const int DwmImmersiveDarkMode = 20;
        private const int DwmImmersiveDarkModeLegacy = 19;
        private static readonly Color HeaderBackground = Color.FromArgb(255, 233, 168);
        private static readonly Color DarkHeaderBackground = Color.FromArgb(0x49, 0x3A, 0x18);

        private Control header;
        private readonly HeaderUnderlay headerUnderlay = new HeaderUnderlay { Visible = false, TabStop = false };
        private CornerResizeGrip resizeGrip;
        private NikaSSettingsButton closeButton;
        private CaptionButton minimizeButton;
        private CaptionButton maximizeButton;
        private bool chromeStyled;
        private bool chromeDark;
        private bool chromeMaximized;
        private Color chromeBorder;
        private string placementFile;
        private DialogPlacement initialPlacement;
        private Screen initialScreen;
        private bool rememberPlacement;
        private int normalDpi;

        protected void InitializeNikaSChrome()
        {
            if (header != null)
                return;
            header = BuildHeader();
            Controls.Add(header);
            Controls.Add(headerUnderlay);
            SizeGripStyle = SizeGripStyle.Hide;
            resizeGrip = new CornerResizeGrip(this);
            Controls.Add(resizeGrip);
            resizeGrip.BringToFront();
            LayoutResizeGrip();
        }

        internal void RememberPlacement(string fileName)
        {
            placementFile = fileName;
            initialPlacement = DialogPlacement.Load(fileName);
            if (initialPlacement == null)
                return;

            initialScreen = Screen.AllScreens.FirstOrDefault(screen =>
                string.Equals(screen.DeviceName, initialPlacement.Monitor, StringComparison.OrdinalIgnoreCase)) ??
                Screen.PrimaryScreen;
            if (initialScreen == null || initialScreen.WorkingArea.IsEmpty)
            {
                initialPlacement = null;
                initialScreen = null;
                return;
            }

            StartPosition = FormStartPosition.Manual;
            Bounds = initialPlacement.Restore(initialScreen.WorkingArea, 96, MinimumSize);
        }

        protected override void OnLoad(EventArgs args)
        {
            if (initialPlacement != null)
            {
                Rectangle workArea = initialScreen.WorkingArea;
                MinimumSize = new Size(Math.Min(MinimumSize.Width, workArea.Width),
                    Math.Min(MinimumSize.Height, workArea.Height));
                Bounds = initialPlacement.Restore(workArea, DeviceDpi, MinimumSize);
                initialPlacement = null;
                initialScreen = null;
            }
            normalDpi = DeviceDpi;
            rememberPlacement = placementFile != null;
            base.OnLoad(args);
        }

        protected override void OnFormClosed(FormClosedEventArgs args)
        {
            SavePlacement(final: true);
            base.OnFormClosed(args);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                SavePlacement(final: true);
            base.Dispose(disposing);
        }

        protected void SavePlacement(bool final)
        {
            if (!rememberPlacement)
                return;

            if (final)
                rememberPlacement = false;
            bool normal = WindowState == FormWindowState.Normal;
            Rectangle bounds = normal ? Bounds : RestoreBounds;
            if (bounds.Width <= 0 || bounds.Height <= 0)
                return;

            Screen screen = Screen.FromRectangle(bounds);
            Rectangle workArea = screen.WorkingArea;
            bounds.Offset(-workArea.Left, -workArea.Top);
            new DialogPlacement(screen.DeviceName, bounds, normal ? DeviceDpi : normalDpi).Save(placementFile);
        }

        private Control BuildHeader()
        {
            bool showMinimize = ControlBox && MinimizeBox;
            bool showMaximize = ControlBox && MaximizeBox;
            var titleBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 53,
                BackColor = HeaderBackground,
                ForeColor = NikaSColors.Ink,
                Padding = new Padding(17, 0, 10, 0),
                ColumnCount = 2 + (showMinimize ? 1 : 0) + (showMaximize ? 1 : 0) + (ControlBox ? 1 : 0),
                RowCount = 1,
                Visible = false
            };
            titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 43));
            titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int column = 2; column < titleBar.ColumnCount; column++)
                titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 36));
            titleBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var icon = new PictureBox { Size = new Size(33, 33), Anchor = AnchorStyles.Left, Margin = Padding.Empty };
            icon.Paint += delegate(object sender, PaintEventArgs args)
            {
                Icon currentIcon = Icon;
                if (currentIcon != null)
                    args.Graphics.DrawIcon(currentIcon, icon.ClientRectangle);
            };

            var titleFont = new Font("Segoe UI Semibold", 14.5f, FontStyle.Regular, GraphicsUnit.Point);
            titleBar.Disposed += delegate { titleFont.Dispose(); };
            var title = new Label
            {
                Text = Text,
                Font = titleFont,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                UseMnemonic = false,
                Dock = DockStyle.Fill,
                Margin = Padding.Empty
            };
            TextChanged += delegate { title.Text = Text; };

            titleBar.Controls.Add(icon, 0, 0);
            titleBar.Controls.Add(title, 1, 0);
            int buttonColumn = 2;
            if (showMinimize)
            {
                minimizeButton = new CaptionButton("Свернуть", minimize: true);
                minimizeButton.Click += delegate { SendSystemCommand(ScMinimize); };
                titleBar.Controls.Add(minimizeButton, buttonColumn++, 0);
            }
            if (showMaximize)
            {
                maximizeButton = new CaptionButton("Развернуть", minimize: false);
                maximizeButton.Click += delegate { ToggleMaximize(); };
                titleBar.Controls.Add(maximizeButton, buttonColumn++, 0);
            }
            if (ControlBox)
            {
                closeButton = new NikaSSettingsButton
                {
                    Text = "×",
                    AccessibleName = "Закрыть",
                    Kind = NikaSSettingsButtonKind.Close,
                    Styled = true,
                    CausesValidation = false,
                    Anchor = AnchorStyles.Right,
                    Size = new Size(34, 34),
                    Margin = Padding.Empty
                };
                closeButton.Click += delegate { Close(); };
                titleBar.Controls.Add(closeButton, buttonColumn, 0);
            }

            titleBar.MouseDown += HandleCaptionMouseDown;
            icon.MouseDown += HandleCaptionMouseDown;
            title.MouseDown += HandleCaptionMouseDown;
            return titleBar;
        }

        protected void ApplyNikaSChrome(bool styled, bool dark, Color border)
        {
            if (header == null || chromeStyled == styled && chromeDark == dark && chromeBorder == border)
                return;

            chromeStyled = styled;
            chromeDark = dark;
            chromeBorder = border;
            Padding = styled ? new Padding(ScaleResizeInset(DeviceDpi)) : Padding.Empty;
            header.BackColor = dark ? DarkHeaderBackground : HeaderBackground;
            header.ForeColor = dark ? DarkColors.Ink : NikaSColors.Ink;
            if (closeButton != null)
                closeButton.Dark = dark;
            if (minimizeButton != null)
                minimizeButton.Dark = dark;
            if (maximizeButton != null)
                maximizeButton.Dark = dark;
            header.Visible = styled;
            headerUnderlay.BackColor = header.BackColor;
            UpdateHeaderUnderlay();
            headerUnderlay.Visible = styled;
            if (resizeGrip != null)
                resizeGrip.Invalidate();
            if (IsHandleCreated)
                UpdateFrame();
        }

        protected override void OnHandleCreated(EventArgs args)
        {
            base.OnHandleCreated(args);
            if (chromeStyled || chromeDark)
                UpdateFrame();
        }

        protected override void OnDpiChanged(DpiChangedEventArgs args)
        {
            base.OnDpiChanged(args);
            if (chromeStyled)
                Padding = new Padding(ScaleResizeInset(args.DeviceDpiNew));
            if (WindowState == FormWindowState.Normal)
                normalDpi = args.DeviceDpiNew;
            LayoutResizeGrip();
        }

        protected override void OnSizeChanged(EventArgs args)
        {
            base.OnSizeChanged(args);
            bool maximized = WindowState == FormWindowState.Maximized;
            if (maximizeButton != null)
                maximizeButton.SetRestore(maximized);
            if (chromeMaximized != maximized)
            {
                chromeMaximized = maximized;
                if (chromeStyled && IsHandleCreated)
                    RefreshFrameBounds();
            }
            LayoutResizeGrip();
        }

        protected override void OnLayout(LayoutEventArgs args)
        {
            base.OnLayout(args);
            UpdateHeaderUnderlay();
            LayoutResizeGrip();
        }

        private bool CanResize
        {
            get
            {
                return WindowState == FormWindowState.Normal &&
                    (FormBorderStyle == FormBorderStyle.Sizable || FormBorderStyle == FormBorderStyle.SizableToolWindow);
            }
        }

        private Rectangle ResizeGripBounds
        {
            get
            {
                int size = (int)Math.Round(CornerGripSize * DeviceDpi / 96.0);
                return new Rectangle(ClientSize.Width - size, ClientSize.Height - size, size, size);
            }
        }

        private void LayoutResizeGrip()
        {
            if (resizeGrip == null)
                return;
            Rectangle bounds = ResizeGripBounds;
            if (resizeGrip.Bounds != bounds)
                resizeGrip.Bounds = bounds;
            resizeGrip.Visible = CanResize;
        }

        private void UpdateHeaderUnderlay()
        {
            if (!chromeStyled || header == null || headerUnderlay == null)
                return;

            Rectangle bounds = new Rectangle(0, 0, ClientSize.Width, header.Bottom);
            if (headerUnderlay.Bounds != bounds)
                headerUnderlay.Bounds = bounds;
        }

        private sealed class HeaderUnderlay : Control
        {
            protected override void WndProc(ref Message message)
            {
                if (message.Msg == WmNcHitTest)
                {
                    // Let the form handle resize hits in the colored margins.
                    message.Result = new IntPtr(-1);
                    return;
                }
                base.WndProc(ref message);
            }
        }

        private sealed class CornerResizeGrip : Control
        {
            private readonly NikaSWindow window;

            internal CornerResizeGrip(NikaSWindow window)
            {
                this.window = window;
                Name = "resizeGrip";
                TabStop = false;
                Cursor = Cursors.SizeNWSE;
                SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.UserPaint |
                    ControlStyles.OptimizedDoubleBuffer, true);
                BackColor = Color.Transparent;
            }

            protected override void OnPaint(PaintEventArgs args)
            {
                float scale = DeviceDpi / 96f;
                float right = Width - 3 * scale;
                float bottom = Height - 3 * scale;
                Color ink = SystemInformation.HighContrast ? SystemColors.ControlText :
                    window.chromeDark ? DarkColors.Secondary : NikaSColors.Secondary;
                using (var pen = new Pen(ink, Math.Max(1f, scale)))
                {
                    for (int length = 3; length <= 11; length += 4)
                        args.Graphics.DrawLine(pen, right - length * scale, bottom, right, bottom - length * scale);
                }
            }

            protected override void OnMouseDown(MouseEventArgs args)
            {
                base.OnMouseDown(args);
                if (args.Button == MouseButtons.Left && window.CanResize)
                    window.BeginNonClientDrag(HtBottomRight, PointToScreen(args.Location));
            }
        }

        private sealed class CaptionButton : Button
        {
            private const int WmLeftButtonDown = 0x0201;
            private const int WmLeftButtonUp = 0x0202;
            private const int WmLeftButtonDoubleClick = 0x0203;

            private readonly bool minimize;
            private bool restore;
            private bool hovered;
            private bool mousePressed;
            private bool dark;

            internal CaptionButton(string name, bool minimize)
            {
                this.minimize = minimize;
                AccessibleName = name;
                Anchor = AnchorStyles.Right;
                CausesValidation = false;
                Margin = Padding.Empty;
                Size = new Size(34, 34);
                TabStop = false;
            }

            internal bool Dark
            {
                set
                {
                    if (dark == value)
                        return;
                    dark = value;
                    Invalidate();
                }
            }

            internal void SetRestore(bool value)
            {
                if (restore == value)
                    return;
                restore = value;
                AccessibleName = restore ? "Восстановить" : "Развернуть";
                AccessibilityNotifyClients(AccessibleEvents.NameChange, -1);
                Invalidate();
            }

            protected override void WndProc(ref Message message)
            {
                if (message.Msg == WmLeftButtonDown || message.Msg == WmLeftButtonDoubleClick)
                {
                    // Track the client-area caption press directly. The stock Button pointer path
                    // can discard the release on this custom caption even though it owns the hit.
                    mousePressed = Enabled;
                    if (mousePressed)
                        Capture = true;
                    Invalidate();
                    message.Result = IntPtr.Zero;
                    return;
                }

                if (message.Msg == WmLeftButtonUp)
                {
                    long position = message.LParam.ToInt64();
                    var point = new Point(unchecked((short)position), unchecked((short)(position >> 16)));
                    bool activate = mousePressed && Enabled && ClientRectangle.Contains(point);
                    mousePressed = false;
                    if (Capture)
                        Capture = false;
                    Invalidate();
                    if (activate)
                        OnClick(EventArgs.Empty);
                    message.Result = IntPtr.Zero;
                    return;
                }

                base.WndProc(ref message);
            }

            protected override void OnMouseCaptureChanged(EventArgs args)
            {
                base.OnMouseCaptureChanged(args);
                if (mousePressed && !Capture)
                {
                    mousePressed = false;
                    Invalidate();
                }
            }

            protected override void OnPaint(PaintEventArgs paint)
            {
                Graphics graphics = paint.Graphics;
                Color background = Parent == null ? SystemColors.Control : Parent.BackColor;
                graphics.Clear(background);
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                float scale = DeviceDpi / 96f;
                if ((hovered || mousePressed) && Enabled)
                {
                    Color fill = dark ? DarkColors.Selected : NikaSColors.Selected;
                    using (var shape = NikaSSettingsGeometry.Rounded(ClientRectangle, 7 * scale))
                    using (var brush = new SolidBrush(fill))
                        graphics.FillPath(brush, shape);
                }

                float x = Width / 2f;
                float y = Height / 2f;
                Color ink = Enabled ? dark ? DarkColors.Ink : NikaSColors.Ink :
                    dark ? DarkColors.Secondary : SystemColors.GrayText;
                using (var pen = new Pen(ink, 1.25f * scale))
                {
                    if (minimize)
                        graphics.DrawLine(pen, x - 5 * scale, y + 3 * scale, x + 5 * scale, y + 3 * scale);
                    else if (restore)
                    {
                        graphics.DrawLines(pen, new[]
                        {
                            new PointF(x - 2 * scale, y - 5 * scale),
                            new PointF(x + 5 * scale, y - 5 * scale),
                            new PointF(x + 5 * scale, y + 2 * scale),
                            new PointF(x + 3 * scale, y + 2 * scale)
                        });
                        graphics.DrawRectangle(pen, x - 5 * scale, y - 2 * scale, 8 * scale, 7 * scale);
                    }
                    else
                        graphics.DrawRectangle(pen, x - 5 * scale, y - 4.5f * scale, 10 * scale, 9 * scale);
                }
            }

            protected override void OnMouseEnter(EventArgs args)
            {
                base.OnMouseEnter(args);
                hovered = true;
                Invalidate();
            }

            protected override void OnMouseLeave(EventArgs args)
            {
                base.OnMouseLeave(args);
                hovered = false;
                Invalidate();
            }
        }

        protected override void WndProc(ref Message message)
        {
            if (chromeStyled && message.Msg == WmGetMinMaxInfo && MaximizeBox && message.LParam != IntPtr.Zero)
            {
                base.WndProc(ref message);
                LimitMaximizedBounds(message.HWnd, message.LParam);
                return;
            }
            if (chromeStyled && message.Msg == WmNcCalcSize)
            {
                // Retain the native resizable window styles while using the client header.
                // Windows can extend the maximized frame beyond the monitor work area.
                if (message.LParam != IntPtr.Zero && IsZoomed(message.HWnd))
                    LimitMaximizedClientArea(message.LParam);
                message.Result = IntPtr.Zero;
                return;
            }
            if (message.Msg == WmNcHitTest && (chromeStyled || resizeGrip != null))
            {
                long position = message.LParam.ToInt64();
                var screen = new Point(unchecked((short)position), unchecked((short)(position >> 16)));
                Point point = PointToClient(screen);
                if (ClientRectangle.Contains(point))
                {
                    if (resizeGrip != null && CanResize && ResizeGripBounds.Contains(point))
                    {
                        message.Result = new IntPtr(HtBottomRight);
                        return;
                    }
                    if (chromeStyled)
                    {
                        message.Result = new IntPtr(WindowHitTest(point));
                        return;
                    }
                }
            }
            base.WndProc(ref message);
        }

        private int WindowHitTest(Point point)
        {
            if (!CanResize)
                return HtClient;

            int inset = Padding.Left;
            bool left = point.X < inset;
            bool right = point.X >= ClientSize.Width - inset;
            if (point.Y < inset)
                return left ? HtTopLeft : right ? HtTopRight : HtTop;
            if (point.Y >= ClientSize.Height - inset)
                return left ? HtBottomLeft : right ? HtBottomRight : HtBottom;
            if (left)
                return HtLeft;
            if (right)
                return HtRight;
            return HtClient;
        }

        private static int ScaleResizeInset(int dpi)
        {
            return (int)Math.Round(ResizeInset * dpi / 96.0);
        }

        private void HandleCaptionMouseDown(object sender, MouseEventArgs args)
        {
            if (args.Button != MouseButtons.Left)
                return;

            if (args.Clicks == 2)
            {
                if (MaximizeBox)
                    ToggleMaximize();
                return;
            }

            BeginNonClientDrag(HtCaption, ((Control)sender).PointToScreen(args.Location));
        }

        private void BeginNonClientDrag(int hit, Point screen)
        {
            var position = new IntPtr(unchecked((screen.Y << 16) | (screen.X & 0xFFFF)));
            ReleaseCapture();
            SendMessage(Handle, WmNcLeftButtonDown, new IntPtr(hit), position);
        }

        private void ToggleMaximize()
        {
            SendSystemCommand(WindowState == FormWindowState.Maximized ? ScRestore : ScMaximize);
        }

        private void SendSystemCommand(int command)
        {
            SendMessage(Handle, WmSystemCommand, new IntPtr(command), IntPtr.Zero);
        }

        private static void LimitMaximizedBounds(IntPtr window, IntPtr data)
        {
            if (window == IntPtr.Zero)
                return;
            Screen screen = Screen.FromHandle(window);
            Rectangle bounds = screen.Bounds;
            Rectangle work = screen.WorkingArea;
            var info = (WindowMinMaxInfo)Marshal.PtrToStructure(data, typeof(WindowMinMaxInfo));
            info.MaxPosition = new Point(work.Left - bounds.Left, work.Top - bounds.Top);
            info.MaxSize = new Point(work.Width, work.Height);
            Marshal.StructureToPtr(info, data, false);
        }

        private static void LimitMaximizedClientArea(IntPtr data)
        {
            // Both forms of WM_NCCALCSIZE start with the proposed RECT in screen coordinates.
            var proposed = (WindowRectangle)Marshal.PtrToStructure(data, typeof(WindowRectangle));
            Rectangle bounds = Rectangle.FromLTRB(proposed.Left, proposed.Top, proposed.Right, proposed.Bottom);
            Rectangle client = Rectangle.Intersect(bounds, Screen.FromRectangle(bounds).WorkingArea);
            if (client.Width <= 0 || client.Height <= 0 || client == bounds)
                return;

            var clipped = new WindowRectangle
            {
                Left = client.Left,
                Top = client.Top,
                Right = client.Right,
                Bottom = client.Bottom
            };
            Marshal.StructureToPtr(clipped, data, false);
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WindowRectangle
        {
            internal int Left;
            internal int Top;
            internal int Right;
            internal int Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WindowMinMaxInfo
        {
            internal Point Reserved;
            internal Point MaxSize;
            internal Point MaxPosition;
            internal Point MinTrackSize;
            internal Point MaxTrackSize;
        }

        private void UpdateFrame()
        {
            // These DWM hints are optional on Windows 10 and rejected there without changing the frame.
            int corners = chromeStyled ? 2 : 0;
            int border = chromeStyled ? ColorTranslator.ToWin32(chromeBorder) : -1;
            DwmSetWindowAttribute(Handle, DwmCornerPreference, ref corners, sizeof(int));
            DwmSetWindowAttribute(Handle, DwmBorderColor, ref border, sizeof(int));
            ApplyNativeDarkTitle(Handle, chromeDark);
            RefreshFrameBounds();
        }

        private void RefreshFrameBounds()
        {
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0, RefreshNonClientFrame);
        }

        protected static void ApplyNativeDarkTitle(IntPtr handle, bool dark)
        {
            int value = dark ? 1 : 0;
            if (DwmSetWindowAttribute(handle, DwmImmersiveDarkMode, ref value, sizeof(int)) != 0)
                DwmSetWindowAttribute(handle, DwmImmersiveDarkModeLegacy, ref value, sizeof(int));
        }

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern bool IsZoomed(IntPtr window);

        [DllImport("user32.dll", EntryPoint = "SendMessageW", ExactSpelling = true)]
        private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern bool SetWindowPos(IntPtr handle, IntPtr after, int x, int y, int width, int height, uint flags);

        [DllImport("dwmapi.dll", ExactSpelling = true)]
        private static extern int DwmSetWindowAttribute(IntPtr handle, int attribute, ref int value, int size);
    }
}
