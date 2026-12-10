using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed partial class TickerSettingsDialog
    {
        private const int SettingsResizeInset = 6;
        private const int WmNcCalcSize = 0x0083;
        private const int WmNcHitTest = 0x0084;
        private const int WmNcLeftButtonDown = 0x00A1;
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

        private Control settingsHeader;
        private readonly HeaderUnderlay headerUnderlay = new HeaderUnderlay { Visible = false, TabStop = false };
        private NikaSSettingsButton settingsClose;
        private bool settingsChromeStyled;
        private bool settingsChromeDark;

        private Control BuildSettingsHeader()
        {
            var header = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 53,
                BackColor = HeaderBackground,
                ForeColor = NikaSColors.Ink,
                Padding = new Padding(17, 0, 10, 0),
                ColumnCount = 3,
                RowCount = 1,
                Visible = false
            };
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 43));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 36));
            header.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var icon = new PictureBox { Size = new Size(33, 33), Anchor = AnchorStyles.Left, Margin = Padding.Empty };
            icon.Paint += delegate(object sender, PaintEventArgs args)
            {
                Icon currentIcon = Icon;
                if (currentIcon != null)
                    args.Graphics.DrawIcon(currentIcon, icon.ClientRectangle);
            };

            var titleFont = new Font("Segoe UI Semibold", 14.5f, FontStyle.Regular, GraphicsUnit.Point);
            header.Disposed += delegate { titleFont.Dispose(); };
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

            settingsClose = new NikaSSettingsButton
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
            settingsClose.Click += delegate { Close(); };

            header.Controls.Add(icon, 0, 0);
            header.Controls.Add(title, 1, 0);
            header.Controls.Add(settingsClose, 2, 0);
            header.MouseDown += DragSettingsWindow;
            icon.MouseDown += DragSettingsWindow;
            title.MouseDown += DragSettingsWindow;
            return header;
        }

        private void ApplySettingsChrome(bool styled, bool dark)
        {
            if (settingsHeader == null || settingsChromeStyled == styled && settingsChromeDark == dark)
                return;

            settingsChromeStyled = styled;
            settingsChromeDark = dark;
            Padding = styled ? new Padding(ScaleSettingsInset(DeviceDpi)) : Padding.Empty;
            settingsHeader.BackColor = dark ? DarkHeaderBackground : HeaderBackground;
            settingsHeader.ForeColor = dark ? DarkColors.Ink : NikaSColors.Ink;
            settingsClose.Dark = dark;
            settingsHeader.Visible = styled;
            headerUnderlay.BackColor = settingsHeader.BackColor;
            UpdateHeaderUnderlay();
            headerUnderlay.Visible = styled;
            if (IsHandleCreated)
                UpdateSettingsFrame();
        }

        protected override void OnHandleCreated(EventArgs args)
        {
            base.OnHandleCreated(args);
            if (settingsChromeStyled || settingsChromeDark)
                UpdateSettingsFrame();
        }

        protected override void OnDpiChanged(DpiChangedEventArgs args)
        {
            base.OnDpiChanged(args);
            if (settingsChromeStyled)
                Padding = new Padding(ScaleSettingsInset(args.DeviceDpiNew));
        }

        protected override void OnLayout(LayoutEventArgs args)
        {
            base.OnLayout(args);
            UpdateHeaderUnderlay();
        }

        private void UpdateHeaderUnderlay()
        {
            if (!settingsChromeStyled || settingsHeader == null || headerUnderlay == null)
                return;

            Rectangle bounds = new Rectangle(0, 0, ClientSize.Width, settingsHeader.Bottom);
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

        protected override void WndProc(ref Message message)
        {
            if (settingsChromeStyled && message.Msg == WmNcCalcSize)
            {
                // Retain the native resizable window styles while using the client header.
                message.Result = IntPtr.Zero;
                return;
            }
            if (settingsChromeStyled && message.Msg == WmNcHitTest)
            {
                long position = message.LParam.ToInt64();
                var screen = new Point(unchecked((short)position), unchecked((short)(position >> 16)));
                Point point = PointToClient(screen);
                if (ClientRectangle.Contains(point))
                {
                    message.Result = new IntPtr(SettingsWindowHitTest(point));
                    return;
                }
            }
            base.WndProc(ref message);
        }

        private int SettingsWindowHitTest(Point point)
        {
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

        private static int ScaleSettingsInset(int dpi)
        {
            return (int)Math.Round(SettingsResizeInset * dpi / 96.0);
        }

        private void DragSettingsWindow(object sender, MouseEventArgs args)
        {
            if (args.Button != MouseButtons.Left)
                return;

            Point screen = ((Control)sender).PointToScreen(args.Location);
            var position = new IntPtr(unchecked((screen.Y << 16) | (screen.X & 0xFFFF)));
            ReleaseCapture();
            SendMessage(Handle, WmNcLeftButtonDown, new IntPtr(HtCaption), position);
        }

        private void UpdateSettingsFrame()
        {
            // These DWM hints are optional on Windows 10 and rejected there without changing the frame.
            int corners = settingsChromeStyled ? 2 : 0;
            int border = settingsChromeStyled ? ColorTranslator.ToWin32(SettingsBorder) : -1;
            DwmSetWindowAttribute(Handle, DwmCornerPreference, ref corners, sizeof(int));
            DwmSetWindowAttribute(Handle, DwmBorderColor, ref border, sizeof(int));
            ApplyNativeDarkTitle(Handle, settingsChromeDark);
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0, RefreshNonClientFrame);
        }

        private static void ApplyNativeDarkTitle(IntPtr handle, bool dark)
        {
            int value = dark ? 1 : 0;
            if (DwmSetWindowAttribute(handle, DwmImmersiveDarkMode, ref value, sizeof(int)) != 0)
                DwmSetWindowAttribute(handle, DwmImmersiveDarkModeLegacy, ref value, sizeof(int));
        }

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll", EntryPoint = "SendMessageW", ExactSpelling = true)]
        private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern bool SetWindowPos(IntPtr handle, IntPtr after, int x, int y, int width, int height, uint flags);

        [DllImport("dwmapi.dll", ExactSpelling = true)]
        private static extern int DwmSetWindowAttribute(IntPtr handle, int attribute, ref int value, int size);
    }
}
