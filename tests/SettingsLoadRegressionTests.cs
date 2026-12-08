using System;
using System.IO;
using System.Text;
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

    private static void ExpectDefaults(string path)
    {
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null &&
            options.ExcludedFolders.Length == 0 && options.ExcludedSenderAddresses.Length == 0,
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
