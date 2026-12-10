using System;
using System.Drawing;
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

            Icon envelope = idleIcon ?? fallbackIcon;
            Icon replacement = null;
            if (frame != TrayMailFrame.Idle)
            {
                using (Bitmap bitmap = TrayMailCount.Render(envelope, traySize, label, frame == TrayMailFrame.Pulse))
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

            tray.Icon = replacement ?? envelope;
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
        private const int GridSize = 16;
        private static readonly Color Ink = Color.FromArgb(16, 35, 41);
        private static readonly Color Fill = Color.FromArgb(94, 234, 212);
        private static readonly Color Highlight = Color.FromArgb(146, 246, 223);

        // Grid-aligned glyphs keep all digits legible in a 16 px notification icon.
        private static readonly string[][] Digits =
        {
            new[] { " ## ", "#  #", "#  #", "#  #", "#  #", "#  #", " ## " },
            new[] { " ## ", "### ", " ## ", " ## ", " ## ", " ## ", "####" },
            new[] { " ## ", "#  #", "   #", "  # ", " #  ", "#   ", "####" },
            new[] { "### ", "   #", "   #", " ## ", "   #", "   #", "### " },
            new[] { "#  #", "#  #", "#  #", "####", "   #", "   #", "   #" },
            new[] { "####", "#   ", "#   ", "### ", "   #", "   #", "### " },
            new[] { " ## ", "#   ", "#   ", "### ", "#  #", "#  #", " ## " },
            new[] { "####", "   #", "  # ", "  # ", " #  ", " #  ", " #  " },
            new[] { " ## ", "#  #", "#  #", " ## ", "#  #", "#  #", " ## " },
            new[] { " ## ", "#  #", "#  #", " ###", "   #", "   #", " ## " }
        };
        private static readonly string[] CompactNine = { "###", "# #", "###", "  #", "###" };
        private static readonly string[] CompactPlus = { "   ", " # ", "###", " # ", "   " };

        internal static string Label(int unreadCount)
        {
            if (unreadCount <= 0)
                return "";
            return unreadCount > 99 ? "99+" : unreadCount.ToString(CultureInfo.InvariantCulture);
        }

        internal static Bitmap Render(Icon envelope, Size size, string label, bool highlighted)
        {
            var bitmap = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppArgb);
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (Bitmap envelopeBitmap = envelope.ToBitmap())
            {
                graphics.DrawImage(envelopeBitmap, new Rectangle(Point.Empty, size));
                if (label.Length != 0)
                    DrawBadge(graphics, size, label, highlighted);
            }
            return bitmap;
        }

        private static void DrawBadge(Graphics graphics, Size size, string label, bool highlighted)
        {
            const int padding = 2;
            bool overflow = label == "99+";
            string[] example = overflow ? CompactNine : Digits[0];
            int glyphWidth = example[0].Length;
            int glyphHeight = example.Length;
            int displayWidth = label.Length == 1 ? 5 : glyphWidth;
            int displayHeight = label.Length == 1 ? 8 : glyphHeight;
            int width = label.Length * (displayWidth + 1) - 1 + 2 * padding;
            int left = GridSize - width;
            int top = GridSize - displayHeight - 2 * padding;
            int glyphTop = top + padding;
            using (var ink = new SolidBrush(Ink))
            using (var fill = new SolidBrush(highlighted ? Highlight : Fill))
            {
                FillPixels(graphics, size, ink, left + 1, top, GridSize - 1, GridSize);
                FillPixels(graphics, size, ink, left, top + 1, GridSize, GridSize - 1);
                FillPixels(graphics, size, fill, left + 1, top + 1, GridSize - 1, GridSize - 1);
                for (int index = 0; index < label.Length; index++)
                {
                    char symbol = label[index];
                    string[] glyph = overflow ? (symbol == '+' ? CompactPlus : CompactNine) : Digits[symbol - '0'];
                    int glyphLeft = left + padding + index * (displayWidth + 1);
                    for (int row = 0; row < glyphHeight; row++)
                    {
                        int y = glyphTop + ScalePosition(row, glyphHeight, displayHeight);
                        int bottom = glyphTop + ScalePosition(row + 1, glyphHeight, displayHeight);
                        for (int column = 0; column < glyphWidth; column++)
                        {
                            if (glyph[row][column] == '#')
                            {
                                int x = glyphLeft + ScalePosition(column, glyphWidth, displayWidth);
                                int right = glyphLeft + ScalePosition(column + 1, glyphWidth, displayWidth);
                                FillPixels(graphics, size, ink, x, y, right, bottom);
                            }
                        }
                    }
                }
            }
        }

        private static void FillPixels(Graphics graphics, Size size, Brush brush, int left, int top, int right, int bottom)
        {
            graphics.FillRectangle(brush, Rectangle.FromLTRB(
                ScalePosition(left, GridSize, size.Width),
                ScalePosition(top, GridSize, size.Height),
                ScalePosition(right, GridSize, size.Width),
                ScalePosition(bottom, GridSize, size.Height)));
        }

        private static int ScalePosition(int position, int sourceLength, int targetLength)
        {
            return (position * targetLength + sourceLength / 2) / sourceLength;
        }
    }
}
