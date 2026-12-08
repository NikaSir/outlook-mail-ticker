using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class TrayMailAnimation : IDisposable
    {
        private static readonly int[] Sequence = { 0, 1, 2, 3, 2, 1 };

        private readonly NotifyIcon tray;
        private readonly Icon idleIcon;
        private readonly Icon[] frames;
        private readonly Timer timer;
        private readonly bool hasFrames;

        private int frame;

        internal TrayMailAnimation(NotifyIcon tray, Icon fallbackIcon)
        {
            this.tray = tray;

            Size traySize = SystemInformation.SmallIconSize;
            frames = new[]
            {
                LoadIcon("Wing0.ico", traySize),
                LoadIcon("Tray.ico", traySize),
                LoadIcon("Wing2.ico", traySize),
                LoadIcon("Wing3.ico", traySize)
            };
            hasFrames = true;
            foreach (Icon icon in frames)
                if (icon == null)
                    hasFrames = false;
            idleIcon = frames[1] ?? fallbackIcon;
            tray.Icon = idleIcon;
            timer = new Timer { Interval = 220 };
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

        internal void Update(bool hasUnread)
        {
            if (!hasFrames || !hasUnread)
            {
                Stop();
            }
            else if (!timer.Enabled)
            {
                frame = 0;
                tray.Icon = frames[Sequence[frame]];
                timer.Start();
            }
        }

        private void Advance()
        {
            frame = (frame + 1) % Sequence.Length;
            tray.Icon = frames[Sequence[frame]];
        }

        internal void Stop()
        {
            if (!timer.Enabled)
                return;
            timer.Stop();
            tray.Icon = idleIcon;
        }

        public void Dispose()
        {
            Stop();
            timer.Dispose();
            foreach (Icon icon in frames)
                if (icon != null)
                    icon.Dispose();
        }
    }
}
