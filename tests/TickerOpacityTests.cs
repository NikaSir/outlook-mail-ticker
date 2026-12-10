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
            window.SetMessages(new MailPreview[0]);
            RequireCompactCount(window);
            int wideWidth = window.Width;
            window.Width = 300;
            RequireCompactCount(window);
            window.Width = wideWidth;
            window.SetEmptyCaption(EmptyCaption);
            int left = (int)typeof(TickerWindow).GetProperty("ContentLeft", PrivateInstance).GetValue(window, null);
            int right = (int)typeof(TickerWindow).GetProperty("ContentRight", PrivateInstance).GetValue(window, null);
            using (var frame = RenderFrame(window))
            {
                int y = frame.Height / 2;
                RequireAlpha(frame, left - 2, y, 255, "Unread count background");
                RequireAlpha(frame, frame.Width - right / 2, y, 255, "Settings button background");
                RequireAlpha(frame, left + 8, y, 255, "Empty status background");
                RequireAlpha(frame, frame.Width - right - 60, y, PanelAlpha, "Unused space in the mail area");
                RequireAlpha(frame, 0, 0, 0, "Rounded outer corner");
            }

            window.SetEmptyCaption(null);
            using (var frame = RenderFrame(window))
                RequireAlpha(frame, left + 8, frame.Height / 2, PanelAlpha, "Mail area after removing the status");

            window.ApplyOptions(new TickerOptions { Theme = TickerTheme.Classic });
            window.SetEmptyCaption(EmptyCaption);
            left = (int)typeof(TickerWindow).GetProperty("ContentLeft", PrivateInstance).GetValue(window, null);
            using (var frame = RenderFrame(window))
            {
                int y = frame.Height / 2;
                RequireAlpha(frame, left - 2, y, 255, "Classic unread count background");
                RequireAlpha(frame, left + 8, y, 255, "Classic empty status background");
                RequireAlpha(frame, frame.Width - 75, y, PanelAlpha, "Unused space in the Classic mail area");
                RequireAlpha(frame, frame.Width - 12, y, PanelAlpha, "Classic border without a settings button");
            }
        }

        string directory = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(directory))
            CaptureBuiltRibbon(directory);
    }

    private static void RequireCompactCount(TickerWindow window)
    {
        Rectangle bounds = (Rectangle)typeof(TickerWindow).GetProperty("CountBounds", PrivateInstance).GetValue(window, null);
        int numericWidth = (int)typeof(TickerWindow).GetField("countWidth", PrivateInstance).GetValue(window);
        if (bounds.Width != numericWidth)
            throw new InvalidOperationException("The unread count should reserve only its numeric width at any ticker width.");
        if (window.AccessibleDescription != "Непрочитанных писем: 0")
            throw new InvalidOperationException("The compact count should retain its full accessible description.");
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
            windowType.GetMethod("SetMessages", PrivateInstance).Invoke(window, new object[] { Array.CreateInstance(messageType, 0) });
            windowType.GetMethod("SetEmptyCaption", PrivateInstance).Invoke(window, new object[] { EmptyCaption });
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
}
