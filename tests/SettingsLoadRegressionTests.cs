using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class SettingsLoadRegressionTests
{
    internal static void Run()
    {
        string localData = Path.Combine(Path.GetTempPath(), "ticker-settings-" + Guid.NewGuid().ToString("N"));
        string settingsDirectory = Path.Combine(localData, "OutlookMailTicker");
        string path = Path.Combine(settingsDirectory, "options.txt");
        Directory.CreateDirectory(localData);
        try
        {
            ExpectFailure(null);
            ExpectFailure(Path.Combine(localData, "missing-local-data", "OutlookMailTicker", "options.txt"));
            ExpectDefaults(path);
            Directory.CreateDirectory(settingsDirectory);
            ExpectDefaults(path);

            const string legacy = "user@-host.example";
            string exclusion = "ExcludedFolder=" + Encode("entry") + "|" + Encode("store") + "|";
            File.WriteAllLines(path, new[]
            {
                "LaunchOutlook=False",
                "KeepOutlookRunning=False",
                "Folder=" + Encode("old allow-list"),
                exclusion,
                exclusion,
                "ExcludedSender=" + Encode(legacy)
            });
            TickerOptions options;
            Exception error;
            Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
                "Legacy settings should load successfully.");
            Require(!options.LaunchOutlook && !options.KeepOutlookRunning,
                "The user's Outlook launch options should be retained.");
            Require(options.ExcludedFolders.Length == 1 && options.ExcludedFolders[0].EntryId == "entry" &&
                options.ExcludedFolders[0].StoreId == "store" && options.ExcludedFolders[0].Name == "",
                "Old folder allow-lists should be ignored and duplicate exclusions should be removed.");
            Require(options.ExcludedSenderAddresses.Length == 1 && options.ExcludedSenderAddresses[0] == legacy,
                "An address accepted by an older version should stay excluded.");

            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                ExpectFailure(path);

            CheckThemeSettings(path);
            CheckCardAppearance(path);
            CheckInvalidCardAppearance(path);

            foreach (string malformed in new[]
            {
                "ExcludedFolder",
                "ExcludedFolder=" + Encode("entry") + "||" + Encode("Inbox"),
                exclusion + "*",
                "ExcludedSender",
                "ExcludedSender=" + Encode("not an address"),
                "ExcludedSender=" + Convert.ToBase64String(new byte[] { 0xff })
            })
            {
                File.WriteAllLines(path, new[] { "LaunchOutlook=False", malformed });
                ExpectFailure(path);
            }
            File.WriteAllText(path, "");
            ExpectFailure(path);
        }
        finally
        {
            Directory.Delete(localData, true);
        }
    }

    private static void CheckThemeSettings(string path)
    {
        Color classicPanel = Color.FromArgb(0x20, 0x30, 0x40);
        Color nikasPanel = Color.FromArgb(0xfd, 0xfa, 0xef);
        File.WriteAllLines(path, new[] { "PaletteVersion=2", "PanelColor=203040", "Theme=invalid" });
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.Theme == TickerTheme.NikaS &&
            options.PanelColor.ToArgb() == NikaSColors.Surface.ToArgb(),
            "Settings from before the theme picker and unknown themes should use the NikaS default palette.");

        TickerOptions edit = options.Copy();
        edit.PanelColor = nikasPanel;
        edit.Theme = TickerTheme.Classic;
        Require(edit.PanelColor.ToArgb() == classicPanel.ToArgb() &&
            options.PanelColor.ToArgb() == NikaSColors.Surface.ToArgb(),
            "Theme changes in a draft should preserve the other palette and leave active settings untouched.");

        File.WriteAllLines(path, edit.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.Theme == TickerTheme.Classic &&
            options.PanelColor.ToArgb() == classicPanel.ToArgb(),
            "Classic and its custom colors should survive a save and reload.");

        options.Theme = TickerTheme.NikaS;
        Require(options.PanelColor.ToArgb() == nikasPanel.ToArgb(),
            "Switching back to NikaS should restore its independent palette.");
    }

    private static void CheckCardAppearance(string path)
    {
        Color classicMetadata = Color.FromArgb(0x20, 0x30, 0x40);
        Color nikasMetadata = Color.FromArgb(0x40, 0x30, 0x20);
        File.WriteAllLines(path, new[]
        {
            "Theme=Classic", "PaletteVersion=2", "FontFamily=" + Encode("Arial"), "FontSize=20",
            "MetadataColor=203040", "NikaSMetadataColor=403020"
        });
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "Legacy typography settings should load successfully.");

        var metadata = new[] { MailMarquee.Role.Received, MailMarquee.Role.Size, MailMarquee.Role.Recipient };
        var roles = (MailMarquee.Role[])Enum.GetValues(typeof(MailMarquee.Role));
        foreach (TickerTheme theme in new[] { TickerTheme.Classic, TickerTheme.NikaS })
        {
            options.Theme = theme;
            Color expectedMetadata = theme == TickerTheme.Classic ? classicMetadata : nikasMetadata;
            foreach (MailMarquee.Role role in metadata)
                Require(options.GetCardTextColor(role).ToArgb() == expectedMetadata.ToArgb(),
                    "Each metadata field should inherit the saved color for its theme.");
            foreach (MailMarquee.Role role in roles)
            {
                bool subject = role == MailMarquee.Role.Subject;
                CheckFont(options.GetCardFont(role), "Arial", subject ? 20f : 17.2f,
                    subject ? FontStyle.Bold : FontStyle.Regular, "Legacy font for " + role + " in " + theme);
            }
        }

        options.Theme = TickerTheme.Classic;
        TickerOptions draft = options.Copy();
        for (int index = 0; index < roles.Length; index++)
        {
            draft.SetCardFont(roles[index], new MailCardFont("Tahoma", 14f + index, FontStyle.Italic));
            draft.SetCardTextColor(roles[index], Color.FromArgb(0x10, 0x20, 0x30 + index));
        }
        CheckFont(options.GetCardFont(MailMarquee.Role.Subject), "Arial", 20f, FontStyle.Bold,
            "Editing a draft should leave the active font intact.");
        Require(options.GetCardTextColor(MailMarquee.Role.Received).ToArgb() == classicMetadata.ToArgb(),
            "Editing a draft should leave the active color intact.");

        File.WriteAllLines(path, draft.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null &&
            options.Theme == TickerTheme.Classic, "Per-field settings should reload in the edited theme.");
        for (int index = 0; index < roles.Length; index++)
        {
            CheckFont(options.GetCardFont(roles[index]), "Tahoma", 14f + index, FontStyle.Italic,
                "Saved font for " + roles[index]);
            Require(options.GetCardTextColor(roles[index]).ToArgb() ==
                Color.FromArgb(0x10, 0x20, 0x30 + index).ToArgb(), "Saved color for " + roles[index]);
        }

        options.Theme = TickerTheme.NikaS;
        CheckFont(options.GetCardFont(MailMarquee.Role.Subject), "Arial", 20f, FontStyle.Bold,
            "Editing Classic should keep the saved NikaS font.");
        Require(options.GetCardTextColor(MailMarquee.Role.Received).ToArgb() == nikasMetadata.ToArgb(),
            "Editing Classic should keep the saved NikaS color.");
        options.ResetCardAppearance();
        var defaults = new TickerOptions();
        foreach (MailMarquee.Role role in roles)
        {
            MailCardFont expected = defaults.GetCardFont(role);
            CheckFont(options.GetCardFont(role), expected.Family, expected.Size, expected.Style,
                "Reset font for " + role);
            Require(options.GetCardTextColor(role).ToArgb() == defaults.GetCardTextColor(role).ToArgb(),
                "Reset color for " + role);
        }
        options.Theme = TickerTheme.Classic;
        CheckFont(options.GetCardFont(roles[0]), "Tahoma", 14f, FontStyle.Italic,
            "Resetting NikaS should keep the edited Classic font.");
        Require(options.GetCardTextColor(roles[0]).ToArgb() == Color.FromArgb(0x10, 0x20, 0x30).ToArgb(),
            "Resetting NikaS should keep the edited Classic color.");
    }

    private static void CheckFont(MailCardFont actual, string family, float size, FontStyle style, string message)
    {
        Require(actual.Family == family && Math.Abs(actual.Size - size) < 0.01f && actual.Style == style,
            message + ": expected " + family + " " + size + " " + style + ", got " +
            actual.Family + " " + actual.Size + " " + actual.Style + ".");
    }

    private static void CheckInvalidCardAppearance(string path)
    {
        File.WriteAllLines(path, new[]
        {
            "Theme=Classic", "PaletteVersion=2", "FontFamily=" + Encode("Arial"), "FontSize=10", "MetadataColor=203040",
            "ReceivedFontFamily=invalid-base64?", "ReceivedFontSize=NaN", "ReceivedFontStyle=99",
            "ReceivedTextColor=invalid", "SizeFontSize=1", "RecipientFontSize=100"
        });
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "Invalid appearance values should leave the settings usable.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Received), "Arial", 8.6f, FontStyle.Regular,
            "Invalid appearance should fall back to the inherited font.");
        Require(options.GetCardTextColor(MailMarquee.Role.Received).ToArgb() == Color.FromArgb(0x20, 0x30, 0x40).ToArgb(),
            "An invalid text color should fall back to the inherited color.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Size), "Arial", 8.6f, FontStyle.Regular,
            "A size below the minimum should be clamped.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Recipient), "Arial", 26f, FontStyle.Regular,
            "A size above the maximum should be clamped.");
        File.WriteAllLines(path, options.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "Repaired typography settings should reload.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Received), "Arial", 8.6f, FontStyle.Regular,
            "Saving should preserve the smallest inherited font size.");
    }

    internal static void CheckThemeDialog()
    {
        using (var font = new Font("Segoe UI", 10f))
        using (var dialog = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            var display = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Плашка");
            var addresses = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Исключения адресов");
            var theme = FindControls(display).OfType<ComboBox>().Single(box => box.AccessibleName == "Оформление");
            var address = FindControls(addresses).OfType<TextBox>().Single(box => box.AccessibleName == "Адрес отправителя");
            var save = FindControls(addresses).OfType<Button>().Single(button => button.Text == "Сохранить");
            var list = FindControls(addresses).OfType<ListBox>().Single();

            tabs.SelectedTab = addresses;
            Require(address.Visible, "The NikaS address editor should be available on the address exclusions tab.");
            address.Text = "not an address";
            save.PerformClick();
            Require(list.Items.Count == 0, "The inline editor should reject invalid addresses.");
            address.Text = "Mail@Example.com";
            save.PerformClick();
            address.Text = "mail@example.com";
            save.PerformClick();
            Require(list.Items.Count == 1 && (string)list.Items[0] == "mail@example.com",
                "The inline editor should normalize and deduplicate sender exclusions.");

            tabs.SelectedTab = display;
            theme.SelectedItem = "Классическое";
            tabs.SelectedTab = addresses;
            Require(!address.Visible && list.Items.Count == 1, "Classic should keep the shared exclusions and hide the inline editor.");
            dialog.AcceptButton.PerformClick();
            Require(dialog.Result != null && dialog.Result.Theme == TickerTheme.Classic &&
                dialog.Result.ExcludedSenderAddresses.SequenceEqual(new[] { "mail@example.com" }),
                "Applying a theme should retain the edited sender exclusions.");
        }
    }

    internal static void CheckCardAppearanceDialog()
    {
        var current = new TickerOptions { PanelColor = Color.LightGoldenrodYellow };
        var defaults = new TickerOptions();
        string[] labels = { "Отправитель", "Тема", "Время получения", "Размер письма", "Кому", "Отправитель важного письма" };
        foreach (MailMarquee.Role role in MailMarquee.Roles)
        {
            int index = (int)role;
            current.SetCardFont(role, new MailCardFont("Tahoma", 16f + index, FontStyle.Italic));
            current.SetCardTextColor(role, Color.FromArgb(0x20, 0x30, 0x40 + index));
        }

        using (var font = new Font("Segoe UI", 10f))
        using (var dialog = new TickerSettingsDialog(current, 20, true, null, font))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Шрифт и цвет");
            Control[] controls = FindControls(tabs.SelectedTab).ToArray();
            Button[] buttons = controls.OfType<Button>().ToArray();
            foreach (MailMarquee.Role role in MailMarquee.Roles)
            {
                string label = labels[(int)role];
                Button fieldFont = buttons.Single(button => button.AccessibleName == "Шрифт — " + label);
                Button fieldColor = buttons.Single(button => button.AccessibleName == "Цвет — " + label);
                Require(fieldFont.Text.Contains("Tahoma") && fieldFont.Text.Contains("курсив") &&
                    fieldColor.BackColor.ToArgb() == current.GetCardTextColor(role).ToArgb(),
                    "Each field should show its current appearance for " + label + ".");
            }

            var sample = controls.OfType<Panel>().Single(panel => panel.AccessibleName == "Пример плашки письма");
            var important = controls.OfType<CheckBox>().Single(checkBox => checkBox.Text == "Важное письмо в примере");
            important.Checked = true;
            CheckSampleBackground(sample, current.PanelColor);

            var reset = FindControls(dialog).OfType<Button>().Single(button => button.Text == "По умолчанию");
            var resetAll = FindControls(dialog).OfType<Button>().Single(button => button.Text == "Всё по умолчанию");
            var save = (Button)dialog.AcceptButton;
            var cancel = (Button)dialog.CancelButton;
            Require(tabs.SelectedTab.AutoScroll && sample.Top > important.Parent.Bottom,
                "The appearance page should keep the preview below its header and allow scrolling.");
            CheckSettingsFooter(dialog, reset, resetAll, cancel, save);
            Size initialSize = dialog.Size;
            dialog.Size = dialog.MinimumSize;
            CheckSettingsFooter(dialog, reset, resetAll, cancel, save);
            dialog.Size = initialSize;

            reset.PerformClick();
            CheckSampleBackground(sample, defaults.PanelColor);
            Require(current.PanelColor.ToArgb() == Color.LightGoldenrodYellow.ToArgb() &&
                current.GetCardFont(MailMarquee.Role.Subject).Family == "Tahoma",
                "Preview and reset should leave the active settings untouched until applied.");
            dialog.AcceptButton.PerformClick();
            Require(dialog.Result != null && dialog.Result.PanelColor.ToArgb() == defaults.PanelColor.ToArgb() &&
                dialog.Result.GetCardFont(MailMarquee.Role.Subject).Matches(defaults.GetCardFont(MailMarquee.Role.Subject)),
                "Applying the appearance reset should return the defaults from the draft.");
        }

        string screenshots = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(screenshots))
            CaptureSettingsScreenshots(screenshots);
    }

    private static void CheckSettingsFooter(Form dialog, Button reset, Button resetAll, Button cancel, Button save)
    {
        Rectangle resetBounds = reset.Parent.RectangleToScreen(reset.Bounds);
        Rectangle resetAllBounds = resetAll.Parent.RectangleToScreen(resetAll.Bounds);
        Rectangle cancelBounds = cancel.Parent.RectangleToScreen(cancel.Bounds);
        Rectangle saveBounds = save.Parent.RectangleToScreen(save.Bounds);
        Rectangle client = dialog.RectangleToScreen(dialog.ClientRectangle);
        Require(client.Contains(resetBounds) && client.Contains(resetAllBounds) && client.Contains(cancelBounds) &&
            client.Contains(saveBounds) && resetBounds.Right <= cancelBounds.Left &&
            resetAllBounds.Right <= cancelBounds.Left && cancelBounds.Right <= saveBounds.Left,
            "The settings footer should keep its reset and commit actions visible and separate.");
    }

    private static void CheckSampleBackground(Panel sample, Color expected)
    {
        using (var preview = new Bitmap(sample.Width, sample.Height))
        {
            sample.DrawToBitmap(preview, new Rectangle(0, 0, preview.Width, preview.Height));
            Require(preview.GetPixel(preview.Width / 2, preview.Height - preview.Height / 8).ToArgb() == expected.ToArgb(),
                "The preview should paint the current draft background.");
        }
    }

    private static void CaptureSettingsScreenshots(string directory)
    {
        Directory.CreateDirectory(directory);
        Application.EnableVisualStyles();
        var fixture = new TickerOptions { PanelColor = Color.FromArgb(0xFD, 0xFA, 0xEF), PriorityColor = NikaSColors.Action };
        foreach (MailMarquee.Role role in MailMarquee.Roles)
        {
            bool subject = role == MailMarquee.Role.Subject;
            fixture.SetCardFont(role, new MailCardFont("Segoe UI", subject ? 14.67f : 13.33f,
                subject ? FontStyle.Bold : FontStyle.Regular));
        }

        using (var font = new Font("Segoe UI", 10f))
        using (var icon = new Icon(Path.Combine("src", "Ticker.ico"), new Size(32, 32)))
        using (var dialog = new TickerSettingsDialog(fixture, 20, false, null, font))
        {
            dialog.Icon = icon;
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Плашка");
            CaptureSettingsWindow(dialog, Path.Combine(directory, "Settings-Display.png"));

            tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Шрифт и цвет");
            FindControls(tabs.SelectedTab).OfType<CheckBox>().Single(box => box.Text == "Важное письмо в примере").Checked = true;
            CaptureSettingsWindow(dialog, Path.Combine(directory, "Settings-Font-And-Color.png"));
        }
    }

    private static void CaptureSettingsWindow(Form dialog, string path)
    {
        Application.DoEvents();
        dialog.Refresh();
        using (var bitmap = new Bitmap(dialog.Width, dialog.Height))
        {
            const uint renderFullContent = 2;
            bool captured;
            using (Graphics graphics = Graphics.FromImage(bitmap))
            {
                IntPtr device = graphics.GetHdc();
                try { captured = PrintWindow(dialog.Handle, device, renderFullContent); }
                finally { graphics.ReleaseHdc(device); }
            }
            if (!captured || !ContainsContent(bitmap))
                dialog.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
            Require(ContainsContent(bitmap), "The settings screenshot should contain painted controls.");
            bitmap.Save(path, ImageFormat.Png);
        }
    }

    private static bool ContainsContent(Bitmap bitmap)
    {
        int light = 0;
        int dark = 0;
        for (int y = 10; y < bitmap.Height - 10; y += 6)
            for (int x = 10; x < bitmap.Width - 10; x += 6)
            {
                Color pixel = bitmap.GetPixel(x, y);
                if (pixel.GetBrightness() > 0.9f)
                    light++;
                else if (pixel.GetBrightness() < 0.45f)
                    dark++;
            }
        return light > 50 && dark > 20;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PrintWindow(IntPtr window, IntPtr device, uint flags);

    private static System.Collections.Generic.IEnumerable<Control> FindControls(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (Control descendant in FindControls(child))
                yield return descendant;
        }
    }

    private static void ExpectDefaults(string path)
    {
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null &&
            options.Theme == TickerTheme.NikaS && options.ExcludedFolders.Length == 0 &&
            options.ExcludedSenderAddresses.Length == 0,
            "An absent options file should be treated as a first run.");
    }

    private static void ExpectFailure(string path)
    {
        TickerOptions options;
        Exception error;
        Require(!TickerOptions.TryLoadFromPath(path, out options, out error) && options == null && error != null,
            "Inaccessible or malformed settings should not produce permissive defaults.");
    }

    private static string Encode(string value)
    {
        return Convert.ToBase64String(Encoding.UTF8.GetBytes(value));
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
