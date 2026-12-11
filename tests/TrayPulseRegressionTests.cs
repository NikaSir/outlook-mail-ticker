using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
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
        AssertCountRendered(24);
        AssertCountRendered(28);
        AssertCountRendered(32);
        AssertEnvelopeIsUsedAtZero();
        AssertAppearanceRefreshKeepsCount();
        string screenshots = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrEmpty(screenshots))
            CaptureTrayCounts(screenshots);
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
            Rectangle singleInk = CountInkBounds(single, false);
            Rectangle doubleInk = CountInkBounds(twoDigits, false);
            Rectangle fullInk = CountInkBounds(full, false);
            Rectangle pulseInk = CountInkBounds(pulse, true);
            if (singleInk.Height < pixels * 3 / 5 || doubleInk.Height < pixels / 2 ||
                doubleInk.Width <= singleInk.Width || fullInk.Width < pixels * 2 / 3 ||
                fullInk.Height < pixels / 3 || pulseInk.Height < pixels / 3)
                throw new InvalidOperationException("The unread label is too small at " + pixels + " px.");
        }
    }

    private static Rectangle CountInkBounds(Bitmap image, bool highlighted)
    {
        Rectangle bounds = Rectangle.Empty;
        bool outlined = false;
        for (int y = 0; y < image.Height; y++)
        {
            for (int x = 0; x < image.Width; x++)
            {
                Color pixel = image.GetPixel(x, y);
                if (pixel.A < 128)
                    continue;
                if (pixel.R < 90 && pixel.G < 100 && pixel.B < 120)
                    outlined = true;
                if (pixel.R < 158 || pixel.G < 135 || (highlighted ? pixel.B < 132 : pixel.B >= 132))
                    continue;
                var location = new Rectangle(x, y, 1, 1);
                bounds = bounds.IsEmpty ? location : Rectangle.Union(bounds, location);
            }
        }

        if (!outlined || image.GetPixel(0, 0).A != 0 ||
            image.GetPixel(image.Width - 1, image.Height - 1).A != 0)
            throw new InvalidOperationException("The count needs a dark outline on a transparent background.");
        return bounds;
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

    private static void AssertAppearanceRefreshKeepsCount()
    {
        var dark = new TrayMailAppearance(new Size(16, 16), true, false);
        var light = new TrayMailAppearance(new Size(16, 16), false, false);
        var contrast = new TrayMailAppearance(new Size(32, 32), false, true);
        if (light.Envelope == dark.Envelope || contrast.Envelope.ToArgb() != SystemColors.WindowText.ToArgb() ||
            contrast.Outline.ToArgb() != SystemColors.Window.ToArgb() ||
            contrast.PulseOutline.ToArgb() != SystemColors.Highlight.ToArgb() ||
            contrast.PulseFill.ToArgb() != SystemColors.HighlightText.ToArgb())
            throw new InvalidOperationException("The tray palette should follow the taskbar and high contrast colors.");

        using (var tray = new NotifyIcon())
        using (var animation = new TrayMailAnimation(tray, SystemIcons.Application, dark))
        {
            Icon idle = tray.Icon;
            animation.Update(100, false);
            Icon originalCount = tray.Icon;
            animation.RefreshAppearance(dark);
            if (tray.Icon != originalCount)
                throw new InvalidOperationException("The same appearance should keep the existing tray icon.");
            animation.RefreshAppearance(light);
            Icon recoloredCount = tray.Icon;
            if (recoloredCount == originalCount || recoloredCount == idle)
                throw new InvalidOperationException("A taskbar theme change should redraw the current tray label.");
            animation.RefreshAppearance(contrast);
            if (tray.Icon == recoloredCount || tray.Icon == idle || tray.Icon.Size != contrast.Size)
                throw new InvalidOperationException("A DPI or contrast change should rebuild the current label at the new size.");
        }
    }

    private static void CaptureTrayCounts(string directory)
    {
        Directory.CreateDirectory(directory);
        string[] labels = { "1", "42", "99+" };
        using (var image = new Bitmap(376, 288))
        using (Graphics graphics = Graphics.FromImage(image))
        using (var font = new Font("Segoe UI", 13f, GraphicsUnit.Pixel))
        {
            graphics.InterpolationMode = InterpolationMode.NearestNeighbor;
            graphics.PixelOffsetMode = PixelOffsetMode.Half;
            for (int row = 0; row < 4; row++)
            {
                bool dark = row < 2;
                int size = row % 2 == 0 ? 16 : 20;
                int top = row * 72;
                using (var surface = new SolidBrush(dark ? DarkColors.Canvas : NikaSColors.Canvas))
                    graphics.FillRectangle(surface, 0, top, image.Width, 72);
                TextRenderer.DrawText(graphics, size + " px", font, new Point(14, top + 25),
                    dark ? DarkColors.Ink : NikaSColors.Ink, TextFormatFlags.NoPadding);
                for (int column = 0; column < labels.Length; column++)
                {
                    int left = 72 + 100 * column;
                    using (Bitmap icon = TrayMailCount.Render(new Size(size, size), labels[column], false))
                    {
                        graphics.DrawImageUnscaled(icon, left, top + (72 - size) / 2);
                        graphics.DrawImage(icon, new Rectangle(left + 28, top + (72 - 3 * size) / 2, 3 * size, 3 * size),
                            new Rectangle(0, 0, size, size), GraphicsUnit.Pixel);
                    }
                }
            }
            image.Save(Path.Combine(directory, "Tray-Count-Segoe-UI.png"), ImageFormat.Png);
        }
    }
}
