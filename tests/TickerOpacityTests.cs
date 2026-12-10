using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class TickerOpacityTests
{
    private const BindingFlags PrivateInstance = BindingFlags.Instance | BindingFlags.NonPublic;
    private const int Transparency = 60;
    private const int PanelAlpha = 102;
    private const string EmptyCaption = "Нет писем по фильтру";

    internal static void Run()
    {
        using (var window = TickerWindow.Create(false, new TickerOptions()))
        {
            SetFixtureSizeAndTransparency(window);
            foreach (TickerTheme theme in new[] { TickerTheme.NikaS, TickerTheme.Classic })
            {
                window.ApplyOptions(new TickerOptions { Theme = theme });
                CheckRibbon(window, theme, 760);
                CheckRibbon(window, theme, 225);
            }
        }

        string directory = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(directory))
            CaptureBuiltRibbon(directory);
    }

    private static void CheckRibbon(TickerWindow window, TickerTheme theme, int width)
    {
        window.Width = width;
        window.SetMessages(new MailPreview[0]);
        window.SetEmptyCaption(null);
        int left = (int)typeof(TickerWindow).GetProperty("ContentLeft", PrivateInstance).GetValue(window, null);
        using (var frame = RenderFrame(window))
        {
            for (int x = 4; x < frame.Width - 4; x++)
                RequireAlpha(frame, x, frame.Height / 2, PanelAlpha, "Empty ribbon at x=" + x);
            RequireAlpha(frame, 0, 0, theme == TickerTheme.NikaS ? 0 : PanelAlpha, "Outer corner");
        }

        window.SetEmptyCaption(EmptyCaption);
        using (var frame = RenderFrame(window))
        {
            RequireAlpha(frame, left + 6, 5, PanelAlpha, "Background above the empty status");
            RequireAlpha(frame, frame.Width - 6, frame.Height / 2, PanelAlpha, "Right resize area");
        }

        var message = new MailPreview { EntryId = "one", StoreId = "store", Sender = "Ирина", Subject = "Письмо" };
        window.SetMessages(new[] { message });
        window.SetMailStale(true);
        using (var frame = RenderFrame(window))
        {
            RequireAlpha(frame, left - 2, frame.Height / 2, PanelAlpha, "Left margin next to mail");
            RequireAlpha(frame, frame.Width - 6, frame.Height / 2, PanelAlpha, "Right margin next to mail");
            if (frame.GetPixel(left + 25, frame.Height / 2).A <= PanelAlpha)
                throw new InvalidOperationException("The mail card should retain its own readable background.");
        }
        if (window.Leading != message || !window.AccessibleDescription.Contains("Непрочитанных писем: 1") ||
            !window.AccessibleDescription.Contains("устарели"))
            throw new InvalidOperationException("The card, accessible count and stale status should remain available.");
        window.SetMailStale(false);
    }

    private static void SetFixtureSizeAndTransparency(Form window)
    {
        window.Width = 760;
        // Avoid ChangeTransparency here because it writes the user's saved layout.
        object layout = window.GetType().GetField("layout", PrivateInstance).GetValue(window);
        layout.GetType().GetField("Transparency", PrivateInstance).SetValue(layout, Transparency);
    }

    private static Bitmap RenderFrame(Form window)
    {
        var bitmap = new Bitmap(window.ClientSize.Width, window.ClientSize.Height, PixelFormat.Format32bppPArgb);
        try
        {
            using (var graphics = Graphics.FromImage(bitmap))
                window.GetType().GetMethod("DrawFrame", PrivateInstance).Invoke(window, new object[] { graphics, true });
            return bitmap;
        }
        catch
        {
            bitmap.Dispose();
            throw;
        }
    }

    private static void RequireAlpha(Bitmap frame, int x, int y, int expected, string label)
    {
        int actual = frame.GetPixel(x, y).A;
        if (actual != expected)
            throw new InvalidOperationException(label + " expected alpha " + expected + ", got " + actual + ".");
    }

    private static void CaptureBuiltRibbon(string directory)
    {
        Directory.CreateDirectory(directory);
        Assembly build = Assembly.LoadFrom(Path.GetFullPath("OutlookMailTicker.exe"));
        Type windowType = build.GetType(typeof(TickerWindow).FullName, true);
        Type optionsType = build.GetType(typeof(TickerOptions).FullName, true);
        Type messageType = build.GetType(typeof(MailPreview).FullName, true);
        object options = Activator.CreateInstance(optionsType, true);
        var create = windowType.GetMethod("Create", BindingFlags.Static | BindingFlags.NonPublic);
        using (var window = (Form)create.Invoke(null, new[] { (object)false, options }))
        {
            SetFixtureSizeAndTransparency(window);
            object message = Activator.CreateInstance(messageType, true);
            SetFixtureMailField(message, "EntryId", "sample");
            SetFixtureMailField(message, "StoreId", "demo");
            SetFixtureMailField(message, "Sender", "Ирина Соколова");
            SetFixtureMailField(message, "Subject", "Материалы к совещанию");
            SetFixtureMailField(message, "Received", DateTime.Today.AddHours(11).AddMinutes(58));
            SetFixtureMailField(message, "SizeBytes", 796365);
            Array messages = Array.CreateInstance(messageType, 1);
            messages.SetValue(message, 0);
            windowType.GetMethod("SetMessages", PrivateInstance).Invoke(window, new object[] { messages });
            using (var frame = RenderFrame(window))
            using (var image = new Bitmap(frame.Width + 24, frame.Height + 24))
            {
                using (var graphics = Graphics.FromImage(image))
                using (var grid = new SolidBrush(Color.FromArgb(130, 153, 170)))
                {
                    graphics.Clear(Color.FromArgb(218, 228, 235));
                    for (int y = 0; y < image.Height; y += 14)
                        for (int x = y / 14 % 2 * 14; x < image.Width; x += 28)
                            graphics.FillRectangle(grid, x, y, 14, 14);
                    graphics.DrawImageUnscaled(frame, 12, 12);
                }
                image.Save(Path.Combine(directory, "Ticker-Ribbon-Opacity.png"), ImageFormat.Png);
            }
        }
    }
    private static void SetFixtureMailField(object mail, string name, object value)
    {
        mail.GetType().GetField(name, PrivateInstance).SetValue(mail, value);
    }

}
