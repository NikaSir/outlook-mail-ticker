using System;
using System.Drawing;
using System.IO;
using OutlookMailTicker;

internal static class ColorModeRegressionTests
{
    internal static void Run()
    {
        string path = Path.GetTempFileName();
        try
        {
            File.WriteAllLines(path, new[] { "NikaSPanelColor=FFFFFF", "NikaSSubjectTextColor=121314" });
            TickerOptions options = Read(path);
            Require(options.ColorMode == TickerColorMode.Light && !options.UseDarkColors,
                "Older settings should continue to use their light colors.");
            ColorEquals(Color.White, options.PanelColor, "Migrated light panel");
            ColorEquals(Color.FromArgb(0x12, 0x13, 0x14), options.GetCardTextColor(MailMarquee.Role.Subject),
                "Migrated light text");

            var sharedFont = new MailCardFont("Arial", 17f, FontStyle.Italic);
            options.SetCardFont(MailMarquee.Role.Subject, sharedFont);
            options.ColorMode = TickerColorMode.Dark;
            Require(options.UseDarkColors && options.GetCardFont(MailMarquee.Role.Subject).Matches(sharedFont),
                "Changing the color mode should preserve the custom font.");
            ColorEquals(DarkColors.Canvas, options.PanelColor, "Default dark NikaS panel");
            ColorEquals(DarkColors.Ink, options.GetCardTextColor(MailMarquee.Role.Subject), "Default dark subject");
            options.PanelColor = Color.Navy;
            options.SetCardTextColor(MailMarquee.Role.Subject, Color.AliceBlue);
            options.SetCardBackground(TickerImportance.High, Color.Purple);
            options.SetCardStripe(TickerImportance.High, Color.Orange);

            var copy = options.Copy();
            copy.PanelColor = Color.Black;
            copy.SetCardTextColor(MailMarquee.Role.Subject, Color.WhiteSmoke);
            ColorEquals(Color.Navy, options.PanelColor, "Editing a draft should leave the dark panel intact");
            ColorEquals(Color.AliceBlue, options.GetCardTextColor(MailMarquee.Role.Subject),
                "Editing a draft should leave the dark card text intact");

            options.Theme = TickerTheme.Classic;
            options.PanelColor = Color.DarkSlateBlue;
            options.ColorMode = TickerColorMode.System;
            File.WriteAllLines(path, options.Serialize());
            options = Read(path);
            Require(options.Theme == TickerTheme.Classic && options.ColorMode == TickerColorMode.System &&
                options.UseDarkColors == SystemColorPreference.IsDark, "System mode should persist and follow Windows.");

            options.ColorMode = TickerColorMode.Dark;
            ColorEquals(Color.DarkSlateBlue, options.PanelColor, "Saved Classic dark panel");
            options.Theme = TickerTheme.NikaS;
            ColorEquals(Color.Navy, options.PanelColor, "Saved NikaS dark panel");
            ColorEquals(Color.AliceBlue, options.GetCardTextColor(MailMarquee.Role.Subject), "Saved dark text");
            ColorEquals(Color.Purple, options.GetCardBackground(TickerImportance.High), "Saved dark card");
            ColorEquals(Color.Orange, options.GetCardStripe(TickerImportance.High), "Saved dark priority stripe");
            Require(options.GetCardFont(MailMarquee.Role.Subject).Matches(sharedFont), "The shared font should survive a save.");

            options.ResetCardAppearance();
            ColorEquals(DarkColors.Canvas, options.PanelColor, "Reset dark panel");
            options.ColorMode = TickerColorMode.Light;
            ColorEquals(Color.White, options.PanelColor, "Resetting dark colors should keep the saved light panel");
            ColorEquals(Color.FromArgb(0x12, 0x13, 0x14), options.GetCardTextColor(MailMarquee.Role.Subject),
                "Resetting dark colors should keep the saved light text");

            File.WriteAllLines(path, new[] { "ColorMode=unknown", "NikaSDarkPanelColor=not-a-color" });
            options = Read(path);
            Require(options.ColorMode == TickerColorMode.Light, "An invalid mode should fall back to Light.");
            options.ColorMode = TickerColorMode.Dark;
            ColorEquals(DarkColors.Canvas, options.PanelColor, "An invalid dark color should fall back to the dark default");
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static TickerOptions Read(string path)
    {
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "The color mode settings should load successfully.");
        return options;
    }

    private static void ColorEquals(Color expected, Color actual, string message)
    {
        Require(expected.ToArgb() == actual.ToArgb(), message + ". Expected " + expected + ", got " + actual + ".");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
