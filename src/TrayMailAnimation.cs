using System;
using System.Drawing;
using System.IO;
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
        private bool hasUnread;
        private int ticksRemaining;

        internal bool IsAnimating { get { return ticksRemaining > 0; } }

        internal TrayMailFrame Frame
        {
            get
            {
                if (!hasUnread)
                    return TrayMailFrame.Idle;
                return ticksRemaining % 2 == 0 ? TrayMailFrame.Unread : TrayMailFrame.Pulse;
            }
        }

        internal void Update(bool unread, bool newMail)
        {
            hasUnread = unread;
            if (!unread)
                ticksRemaining = 0;
            else if (newMail)
            {
                // A restart begins with the small dot so the next peak is a distinct pulse.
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
        private readonly Icon unreadIcon;
        private readonly Icon pulseIcon;
        private readonly Timer timer;
        private readonly TrayMailPulse pulse = new TrayMailPulse();
        private bool disposed;

        internal TrayMailAnimation(NotifyIcon tray, Icon fallbackIcon)
        {
            this.tray = tray;
            this.fallbackIcon = fallbackIcon;

            Size traySize = SystemInformation.SmallIconSize;
            idleIcon = LoadIcon("TrayEnvelope.ico", traySize);
            unreadIcon = LoadIcon("TrayUnread.ico", traySize);
            pulseIcon = LoadIcon("TrayPulse.ico", traySize);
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

        internal void Update(bool hasUnread, bool newMail)
        {
            bool restart = hasUnread && newMail && unreadIcon != null && pulseIcon != null;
            pulse.Update(hasUnread, restart);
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
            Icon icon = idleIcon ?? fallbackIcon;
            switch (pulse.Frame)
            {
                case TrayMailFrame.Unread:
                    icon = unreadIcon ?? icon;
                    break;
                case TrayMailFrame.Pulse:
                    icon = pulseIcon ?? unreadIcon ?? icon;
                    break;
            }
            if (tray.Icon != icon)
                tray.Icon = icon;
        }

        internal void Stop()
        {
            Update(false, false);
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
            if (unreadIcon != null)
                unreadIcon.Dispose();
            if (pulseIcon != null)
                pulseIcon.Dispose();
        }
    }
}
