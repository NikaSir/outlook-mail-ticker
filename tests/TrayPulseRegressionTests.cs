using System;
using System.Drawing;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class TrayPulseRegressionTests
{
    internal static void Run()
    {
        var pulse = new TrayMailPulse();
        AssertFrame(pulse, TrayMailFrame.Idle, false, 0);
        pulse.Update(1, false);
        AssertFrame(pulse, TrayMailFrame.Unread, false, 1);

        pulse.Update(2, true);
        AssertFrame(pulse, TrayMailFrame.Pulse, true, 2);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, true, 2);
        pulse.Update(1, false);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Pulse, true, 1);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, false, 1);
        pulse.Update(1, false);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, false, 1);

        pulse.Update(99, true);
        pulse.Update(100, true);
        AssertFrame(pulse, TrayMailFrame.Unread, true, 100);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Pulse, true, 100);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, true, 100);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Pulse, true, 100);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, false, 100);

        pulse.Update(101, true);
        pulse.Update(0, false);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Idle, false, 0);

        if (TrayMailCount.Label(0) != "" || TrayMailCount.Label(9) != "9" ||
            TrayMailCount.Label(10) != "10" || TrayMailCount.Label(99) != "99" ||
            TrayMailCount.Label(100) != "99+" || TrayMailCount.Label(int.MaxValue) != "99+")
            throw new InvalidOperationException("Unexpected label for the unread mail count.");
        string trayText = TickerContext.TrayText(int.MaxValue, new string('я', 100));
        if (!trayText.StartsWith("Непрочитанных: 2147483647 · ", StringComparison.Ordinal) ||
            trayText.Length != 63 || !trayText.EndsWith("…", StringComparison.Ordinal) ||
            TickerContext.TrayText(0, "Ожидание Outlook") != "Ожидание Outlook")
            throw new InvalidOperationException("The tray tooltip should keep the exact unread count and current status.");

        AssertCountRendered(16);
        AssertCountRendered(20);
        AssertEnvelopeIsUsedAtZero();
    }

    private static void AssertFrame(TrayMailPulse pulse, TrayMailFrame frame, bool animating, int unread)
    {
        if (pulse.Frame != frame || pulse.IsAnimating != animating || pulse.UnreadCount != unread)
            throw new InvalidOperationException("Unexpected tray animation frame or timer state.");
    }

    private static void AssertCountRendered(int pixels)
    {
        var size = new Size(pixels, pixels);
        using (Bitmap single = TrayMailCount.Render(size, "1", false))
        using (Bitmap twoDigits = TrayMailCount.Render(size, "10", false))
        using (Bitmap full = TrayMailCount.Render(size, "99+", false))
        using (Bitmap pulse = TrayMailCount.Render(size, "99+", true))
        {
            Color outline = Color.FromArgb(16, 35, 41);
            Color fill = Color.FromArgb(255, 226, 106);
            Color highlight = Color.FromArgb(255, 248, 200);
            AssertPixel(single, 5, 0, outline);
            AssertPixel(single, 5, 1, fill);
            AssertPixel(single, 13, 14, fill);
            AssertPixel(single, 13, 15, outline);
            AssertPixel(twoDigits, 3, 2, fill);
            AssertPixel(twoDigits, 11, 2, fill);
            AssertPixel(twoDigits, 7, 13, outline);
            AssertPixel(twoDigits, 11, 13, fill);
            AssertPixel(full, 1, 3, fill);
            AssertPixel(full, 6, 3, fill);
            AssertPixel(full, 12, 5, fill);
            AssertPixel(pulse, 12, 5, highlight);
            AssertPixel(single, 1, 8, Color.Transparent);
            AssertPixel(twoDigits, 0, 0, Color.Transparent);
            AssertPixel(full, 0, 0, Color.Transparent);
            AssertPixel(pulse, 0, 0, Color.Transparent);
        }
    }

    private static void AssertEnvelopeIsUsedAtZero()
    {
        using (var tray = new NotifyIcon())
        using (var animation = new TrayMailAnimation(tray, SystemIcons.Application))
        {
            Icon idle = tray.Icon;
            animation.Update(1, false);
            if (tray.Icon == idle)
                throw new InvalidOperationException("An unread count should replace the envelope.");
            animation.Update(0, false);
            if (tray.Icon != idle)
                throw new InvalidOperationException("The envelope should return when the unread count is zero.");
        }
    }

    private static void AssertPixel(Bitmap image, int x, int y, Color expected)
    {
        Color actual = image.GetPixel((x * image.Width + 8) / 16, (y * image.Height + 8) / 16);
        if (expected.A == 0 ? actual.A != 0 : actual.ToArgb() != expected.ToArgb())
            throw new InvalidOperationException("Unread icon pixel differs at " + image.Width + " px.");
    }
}
