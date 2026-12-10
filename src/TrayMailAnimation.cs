using System;
using System.Collections.Generic;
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
        private const int GridSize = 16;
        private static readonly Color Outline = Color.FromArgb(16, 35, 41);
        private static readonly Color Fill = Color.FromArgb(255, 226, 106);
        private static readonly Color Highlight = Color.FromArgb(255, 248, 200);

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

        internal static Bitmap Render(Size size, string label, bool highlighted)
        {
            Rectangle[] digits = DigitPixels(size, label);
            int stroke = Math.Max(1, ScalePosition(1, GridSize, Math.Min(size.Width, size.Height)));
            Rectangle[] outline = Array.ConvertAll(digits, digit => Rectangle.Inflate(digit, stroke, stroke));
            var bitmap = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppArgb);
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (var outlineBrush = new SolidBrush(Outline))
            using (var fillBrush = new SolidBrush(highlighted ? Highlight : Fill))
            {
                graphics.FillRectangles(outlineBrush, outline);
                graphics.FillRectangles(fillBrush, digits);
            }
            return bitmap;
        }

        private static Rectangle[] DigitPixels(Size size, string label)
        {
            bool overflow = label == "99+";
            bool single = label.Length == 1;
            string[] example = overflow ? CompactNine : Digits[0];
            int glyphWidth = example[0].Length;
            int glyphHeight = example.Length;
            int width = single ? 12 : overflow ? 4 : 6;
            int height = single ? 14 : overflow ? 10 : 12;
            int gap = overflow ? 1 : 2;
            int left = (GridSize - (label.Length * width + (label.Length - 1) * gap)) / 2;
            int top = (GridSize - height) / 2;
            var pixels = new List<Rectangle>();
            for (int index = 0; index < label.Length; index++)
            {
                char symbol = label[index];
                string[] glyph = overflow ? (symbol == '+' ? CompactPlus : CompactNine) : Digits[symbol - '0'];
                int glyphLeft = left + index * (width + gap);
                for (int row = 0; row < glyphHeight; row++)
                {
                    int y = top + ScalePosition(row, glyphHeight, height);
                    int bottom = top + ScalePosition(row + 1, glyphHeight, height);
                    for (int column = 0; column < glyphWidth; column++)
                    {
                        if (glyph[row][column] != '#')
                            continue;
                        int x = glyphLeft + ScalePosition(column, glyphWidth, width);
                        int right = glyphLeft + ScalePosition(column + 1, glyphWidth, width);
                        pixels.Add(Rectangle.FromLTRB(
                            ScalePosition(x, GridSize, size.Width),
                            ScalePosition(y, GridSize, size.Height),
                            ScalePosition(right, GridSize, size.Width),
                            ScalePosition(bottom, GridSize, size.Height)));
                    }
                }
            }
            return pixels.ToArray();
        }

        private static int ScalePosition(int position, int sourceLength, int targetLength)
        {
            return (position * targetLength + sourceLength / 2) / sourceLength;
        }
    }
}
