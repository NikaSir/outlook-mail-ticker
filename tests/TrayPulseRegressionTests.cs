using System;
using System.Drawing;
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
    }

    private static void AssertFrame(TrayMailPulse pulse, TrayMailFrame frame, bool animating, int unread)
    {
        if (pulse.Frame != frame || pulse.IsAnimating != animating || pulse.UnreadCount != unread)
            throw new InvalidOperationException("Unexpected tray animation frame or timer state.");
    }

    private static void AssertCountRendered(int pixels)
    {
        var size = new Size(pixels, pixels);
        Icon envelope = SystemIcons.Application;
        using (Bitmap idle = TrayMailCount.Render(envelope, size, "", false))
        using (Bitmap single = TrayMailCount.Render(envelope, size, "1", false))
        using (Bitmap twoDigits = TrayMailCount.Render(envelope, size, "10", false))
        using (Bitmap full = TrayMailCount.Render(envelope, size, "99+", false))
        using (Bitmap pulse = TrayMailCount.Render(envelope, size, "99+", true))
        {
            int envelopeRow = (3 * pixels + 8) / 16;
            Color envelopeTop = idle.GetPixel(pixels / 2, envelopeRow);
            if (full.Size != size || pulse.Size != size ||
                single.GetPixel(pixels / 2, envelopeRow) != envelopeTop ||
                twoDigits.GetPixel(pixels / 2, envelopeRow) != envelopeTop ||
                full.GetPixel(pixels / 2, envelopeRow) != envelopeTop)
                throw new InvalidOperationException("The badge should leave the top of the icon visible at " + pixels + " px.");

            Color ink = Color.FromArgb(16, 35, 41);
            Color fill = Color.FromArgb(94, 234, 212);
            Color highlight = Color.FromArgb(146, 246, 223);
            AssertPixel(single, 10, 5, fill);
            AssertPixel(single, 10, 6, ink);
            AssertPixel(single, 12, 6, ink);
            AssertPixel(single, 13, 13, ink);
            AssertPixel(single, 13, 14, fill);
            AssertPixel(twoDigits, 6, 7, ink);
            AssertPixel(twoDigits, 11, 7, ink);
            AssertPixel(twoDigits, 13, 9, ink);
            AssertPixel(twoDigits, 11, 13, ink);
            AssertPixel(full, 3, 9, ink);
            AssertPixel(full, 7, 9, ink);
            AssertPixel(full, 12, 11, ink);
            AssertPixel(full, 11, 9, fill);
            AssertPixel(pulse, 3, 9, ink);
            AssertPixel(pulse, 7, 9, ink);
            AssertPixel(pulse, 12, 11, ink);
            AssertPixel(pulse, 11, 9, highlight);
        }
    }

    private static void AssertPixel(Bitmap image, int x, int y, Color expected)
    {
        Color actual = image.GetPixel((x * image.Width + 8) / 16, (y * image.Height + 8) / 16);
        if (actual.ToArgb() != expected.ToArgb())
            throw new InvalidOperationException("Unread badge pixel differs at " + image.Width + " px.");
    }
}
