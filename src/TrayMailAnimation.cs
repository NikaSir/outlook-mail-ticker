using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal enum TrayMailFrame
    {
        Idle,
        Unread,
        Pulse
    }

    internal sealed class TrayMailPulse
    {
        private int ticksRemaining;

        internal int UnreadCount { get; private set; }
        internal bool IsAnimating { get { return ticksRemaining > 0; } }

        internal TrayMailFrame Frame
        {
            get
            {
                if (UnreadCount == 0)
                    return TrayMailFrame.Idle;
                return ticksRemaining % 2 == 0 ? TrayMailFrame.Unread : TrayMailFrame.Pulse;
            }
        }

        internal void Update(int unreadCount, bool newMail)
        {
            UnreadCount = Math.Max(0, unreadCount);
            if (UnreadCount == 0)
                ticksRemaining = 0;
            else if (newMail)
            {
                // A restart begins with the steady color so the next highlight is distinct.
                ticksRemaining = IsAnimating ? 4 : 3;
            }
        }

        internal void Advance()
        {
            if (IsAnimating)
                ticksRemaining--;
        }
    }

    internal struct TrayMailAppearance
    {
        internal readonly Size Size;
        internal readonly Color Envelope;
        internal readonly Color Outline;
        internal readonly Color Fill;
        internal readonly Color PulseOutline;
        internal readonly Color PulseFill;

        internal TrayMailAppearance(Size size, bool darkTaskbar, bool highContrast)
        {
            Size = size;
            Envelope = darkTaskbar ? Color.White : NikaSColors.Ink;
            Outline = Color.FromArgb(16, 35, 41);
            Fill = Color.FromArgb(255, 226, 106);
            PulseOutline = Outline;
            PulseFill = Color.FromArgb(255, 248, 200);
            if (highContrast)
            {
                Envelope = Color.FromArgb(SystemColors.WindowText.ToArgb());
                Outline = Color.FromArgb(SystemColors.Window.ToArgb());
                Fill = Envelope;
                PulseOutline = Color.FromArgb(SystemColors.Highlight.ToArgb());
                PulseFill = Color.FromArgb(SystemColors.HighlightText.ToArgb());
            }
        }

        internal bool Matches(TrayMailAppearance other)
        {
            return Size == other.Size && Envelope == other.Envelope &&
                Outline == other.Outline && Fill == other.Fill &&
                PulseOutline == other.PulseOutline && PulseFill == other.PulseFill;
        }

        internal static TrayMailAppearance Read()
        {
            bool darkTaskbar = SystemColorPreference.ReadDark("SystemUsesLightTheme", defaultDark: true);
            return new TrayMailAppearance(ReadSize(), darkTaskbar, SystemInformation.HighContrast);
        }

        private static Size ReadSize()
        {
            const int smallIconWidth = 49;
            const int smallIconHeight = 50;
            try
            {
                // The notification area belongs to the primary taskbar, even when the ticker is on another display.
                IntPtr taskbar = FindWindow("Shell_TrayWnd", null);
                uint dpi = taskbar == IntPtr.Zero ? GetDpiForSystem() : GetDpiForWindow(taskbar);
                if (dpi > 0)
                {
                    var size = new Size(GetSystemMetricsForDpi(smallIconWidth, dpi),
                        GetSystemMetricsForDpi(smallIconHeight, dpi));
                    if (size.Width > 0 && size.Height > 0)
                        return size;
                }
            }
            catch (EntryPointNotFoundException)
            {
                // Older Windows builds only expose system-wide icon metrics.
            }
            return SystemInformation.SmallIconSize;
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string className, string windowName);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern uint GetDpiForWindow(IntPtr window);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern uint GetDpiForSystem();

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern int GetSystemMetricsForDpi(int index, uint dpi);
    }

    internal sealed class TrayMailAnimation : IDisposable
    {
        private readonly NotifyIcon tray;
        private readonly Icon fallbackIcon;
        private TrayMailAppearance appearance;
        private Icon idleIcon;
        private readonly Timer timer;
        private readonly TrayMailPulse pulse = new TrayMailPulse();
        private Icon countIcon;
        private string displayedCount = "";
        private TrayMailFrame displayedFrame;
        private bool disposed;

        internal TrayMailAnimation(NotifyIcon tray, Icon fallbackIcon)
            : this(tray, fallbackIcon, TrayMailAppearance.Read())
        {
        }

        internal TrayMailAnimation(NotifyIcon tray, Icon fallbackIcon, TrayMailAppearance appearance)
        {
            this.tray = tray;
            this.fallbackIcon = fallbackIcon;
            timer = new Timer { Interval = 200 };
            timer.Tick += delegate { Advance(); };
            RefreshAppearance(appearance);
        }

        internal void RefreshAppearance()
        {
            RefreshAppearance(TrayMailAppearance.Read());
        }

        internal void RefreshAppearance(TrayMailAppearance updated)
        {
            if (appearance.Matches(updated))
                return;

            Icon previousIdle = idleIcon;
            idleIcon = LoadEnvelope(updated);
            appearance = updated;
            PresentFrame(true);
            if (previousIdle != null)
                previousIdle.Dispose();
        }

        private static Icon LoadEnvelope(TrayMailAppearance appearance)
        {
            Icon envelope = LoadIcon("TrayEnvelope.ico", appearance.Size);
            if (envelope == null || appearance.Envelope == Color.White)
                return envelope;

            using (envelope)
            using (Bitmap source = envelope.ToBitmap())
            using (var bitmap = new Bitmap(appearance.Size.Width, appearance.Size.Height, PixelFormat.Format32bppArgb))
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (var attributes = new ImageAttributes())
            {
                Color ink = appearance.Envelope;
                attributes.SetColorMatrix(new ColorMatrix
                {
                    Matrix00 = ink.R / 255f,
                    Matrix11 = ink.G / 255f,
                    Matrix22 = ink.B / 255f
                });
                graphics.DrawImage(source, new Rectangle(Point.Empty, appearance.Size), 0, 0,
                    source.Width, source.Height, GraphicsUnit.Pixel, attributes);
                return CreateIcon(bitmap);
            }
        }

        internal static Icon LoadIcon(string name, Size size)
        {
            using (Stream stream = typeof(TrayMailAnimation).Assembly.GetManifestResourceStream("OutlookMailTicker." + name))
            {
                if (stream == null)
                    return null;
                using (var icon = new Icon(stream, size))
                    return (Icon)icon.Clone();
            }
        }

        internal void Update(int unreadCount, bool newMail)
        {
            bool restart = unreadCount > 0 && newMail;
            pulse.Update(unreadCount, restart);
            PresentFrame();
            if (restart)
            {
                timer.Stop();
                timer.Start();
            }
            else if (!pulse.IsAnimating)
                timer.Stop();
        }

        private void Advance()
        {
            pulse.Advance();
            PresentFrame();
            if (!pulse.IsAnimating)
                timer.Stop();
        }

        private void PresentFrame(bool redraw = false)
        {
            TrayMailFrame frame = pulse.Frame;
            string label = TrayMailCount.Label(pulse.UnreadCount);
            if (!redraw && label == displayedCount && frame == displayedFrame)
                return;

            Icon replacement = null;
            if (frame != TrayMailFrame.Idle)
            {
                using (Bitmap bitmap = TrayMailCount.Render(appearance, label, frame == TrayMailFrame.Pulse))
                    replacement = CreateIcon(bitmap);
            }

            tray.Icon = replacement ?? idleIcon ?? fallbackIcon;
            if (countIcon != null)
                countIcon.Dispose();
            countIcon = replacement;
            displayedCount = label;
            displayedFrame = frame;
        }

        private static Icon CreateIcon(Bitmap bitmap)
        {
            IntPtr handle = bitmap.GetHicon();
            try
            {
                using (Icon borrowed = Icon.FromHandle(handle))
                    return (Icon)borrowed.Clone();
            }
            finally
            {
                DestroyIcon(handle);
            }
        }

        internal void Stop()
        {
            Update(0, false);
        }

        public void Dispose()
        {
            if (disposed)
                return;

            disposed = true;
            timer.Dispose();
            tray.Icon = fallbackIcon;
            if (idleIcon != null)
                idleIcon.Dispose();
            if (countIcon != null)
                countIcon.Dispose();
        }

        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DestroyIcon(IntPtr icon);
    }

    internal static class TrayMailCount
    {
        internal static string Label(int unreadCount)
        {
            if (unreadCount <= 0)
                return "";
            return unreadCount > 99 ? "99+" : unreadCount.ToString(CultureInfo.InvariantCulture);
        }

        internal static Bitmap Render(Size size, string label, bool highlighted)
        {
            return Render(new TrayMailAppearance(size, true, false), label, highlighted);
        }

        internal static Bitmap Render(TrayMailAppearance appearance, string label, bool highlighted)
        {
            const float emSize = 64f;
            Size size = appearance.Size;
            float stroke = 2.2f * Math.Min(size.Width, size.Height) / 16f;
            var bitmap = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppArgb);
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (Font font = CreateCountFont(emSize))
            using (FontFamily family = font.FontFamily)
            using (StringFormat format = StringFormat.GenericTypographic)
            using (var path = new GraphicsPath())
            using (var outlinePen = new Pen(highlighted ? appearance.PulseOutline : appearance.Outline, stroke)
                { LineJoin = LineJoin.Round })
            using (var fillBrush = new SolidBrush(highlighted ? appearance.PulseFill : appearance.Fill))
            {
                path.AddString(label, family, (int)font.Style, emSize, PointF.Empty, format);
                RectangleF ink = path.GetBounds();
                if (ink.IsEmpty)
                    return bitmap;

                // Fit the painted glyph outlines rather than the font's line box.
                float margin = stroke + 1f;
                float ratio = Math.Min((size.Width - margin) / ink.Width, (size.Height - margin) / ink.Height);
                float x = (size.Width - ink.Width * ratio) / 2f - ink.Left * ratio;
                float y = (size.Height - ink.Height * ratio) / 2f - ink.Top * ratio;
                using (var transform = new Matrix(ratio, 0, 0, ratio, x, y))
                    path.Transform(transform);

                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                graphics.DrawPath(outlinePen, path);
                graphics.FillPath(fillBrush, path);
            }
            return bitmap;
        }

        private static Font CreateCountFont(float emSize)
        {
            const string preferred = "Segoe UI Semibold";
            var font = new Font(preferred, emSize, FontStyle.Regular, GraphicsUnit.Pixel);
            if (string.Equals(font.Name, preferred, StringComparison.OrdinalIgnoreCase))
                return font;
            font.Dispose();
            return new Font(MailCardFont.DefaultFamily, emSize, FontStyle.Bold, GraphicsUnit.Pixel);
        }
    }
}
