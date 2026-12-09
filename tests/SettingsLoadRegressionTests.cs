using System;
using System.Drawing;
using System.IO;
using System.Linq;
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
