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

    internal sealed class TrayMailAnimation : IDisposable
    {
        private readonly NotifyIcon tray;
        private readonly Icon fallbackIcon;
        private readonly Icon idleIcon;
        private readonly Size traySize;
        private readonly Timer timer;
        private readonly TrayMailPulse pulse = new TrayMailPulse();
        private Icon countIcon;
        private string displayedCount = "";
        private TrayMailFrame displayedFrame;
        private bool disposed;

        internal TrayMailAnimation(NotifyIcon tray, Icon fallbackIcon)
        {
            this.tray = tray;
            this.fallbackIcon = fallbackIcon;

            traySize = SystemInformation.SmallIconSize;
            idleIcon = LoadIcon("TrayEnvelope.ico", traySize);
            tray.Icon = idleIcon ?? fallbackIcon;
            timer = new Timer { Interval = 200 };
            timer.Tick += delegate { Advance(); };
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

        private void PresentFrame()
        {
            TrayMailFrame frame = pulse.Frame;
            string label = TrayMailCount.Label(pulse.UnreadCount);
            if (label == displayedCount && frame == displayedFrame)
                return;

            Icon replacement = null;
            if (frame != TrayMailFrame.Idle)
            {
                using (Bitmap bitmap = TrayMailCount.Render(traySize, label, frame == TrayMailFrame.Pulse))
                {
                    IntPtr handle = bitmap.GetHicon();
                    try
                    {
                        using (Icon borrowed = Icon.FromHandle(handle))
                            replacement = (Icon)borrowed.Clone();
                    }
                    finally
                    {
                        DestroyIcon(handle);
                    }
                }
            }

            tray.Icon = replacement ?? idleIcon ?? fallbackIcon;
            if (countIcon != null)
                countIcon.Dispose();
            countIcon = replacement;
            displayedCount = label;
            displayedFrame = frame;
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
        private static readonly Color Outline = Color.FromArgb(16, 35, 41);
        private static readonly Color Fill = Color.FromArgb(255, 226, 106);
        private static readonly Color Highlight = Color.FromArgb(255, 248, 200);

        internal static string Label(int unreadCount)
        {
            if (unreadCount <= 0)
                return "";
            return unreadCount > 99 ? "99+" : unreadCount.ToString(CultureInfo.InvariantCulture);
        }

        internal static Bitmap Render(Size size, string label, bool highlighted)
        {
            const float emSize = 64f;
            float stroke = 2.2f * Math.Min(size.Width, size.Height) / 16f;
            var bitmap = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppArgb);
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (Font font = CreateCountFont(emSize))
            using (FontFamily family = font.FontFamily)
            using (StringFormat format = StringFormat.GenericTypographic)
            using (var path = new GraphicsPath())
            using (var outlinePen = new Pen(Outline, stroke) { LineJoin = LineJoin.Round })
            using (var fillBrush = new SolidBrush(highlighted ? Highlight : Fill))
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
