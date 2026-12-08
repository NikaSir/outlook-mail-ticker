using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Security;
using System.Text;

namespace OutlookMailTicker
{
    internal enum TickerVisibility { OnUnread, Always, Never }
    internal enum TickerView { Compact, Expanded, SingleLine }
    internal enum TickerDoubleClick { UnreadList, FocusMessage }
    internal enum TickerImportance { Any, Low, Normal, High }

    internal sealed class TickerOptions
    {
        internal const int MinimumSpeed = 15;
        internal const int MaximumSpeed = 250;
        internal const int MinimumFontSize = 10;
        internal const int MaximumFontSize = 26;
        internal const int MaximumAge = 5256000;

        internal TickerVisibility Visibility = TickerVisibility.OnUnread;
        internal TickerView View = TickerView.Compact;
        internal TickerDoubleClick DoubleClick = TickerDoubleClick.UnreadList;
        internal TickerImportance Importance = TickerImportance.Any;
        internal bool AlwaysOnTop = true;
        internal bool AutoDock = true;
        internal bool LaunchOutlook = true;
        internal bool KeepOutlookRunning = true;
        internal bool CloseOutlookOnExit;
        internal int Speed = 58;
        internal int MinAgeMinutes;
        internal int MaxAgeMinutes;
        internal TickerFolder[] ExcludedFolders = new TickerFolder[0];
        internal string[] ExcludedSenderAddresses = new string[0];
        internal Color PanelColor = Color.FromArgb(240, 237, 230);
        internal Color SenderColor = Color.FromArgb(53, 70, 79);
        internal Color SubjectColor = Color.FromArgb(24, 34, 41);
        internal Color MetadataColor = Color.FromArgb(75, 88, 98);
        internal Color PriorityColor = Color.FromArgb(187, 95, 31);
        internal string FontFamily = "Segoe UI";
        internal int FontSize = 13;

        internal TickerOptions Copy()
        {
            var copy = (TickerOptions)MemberwiseClone();
            copy.ExcludedFolders = ExcludedFolders == null
                ? new TickerFolder[0] : (TickerFolder[])ExcludedFolders.Clone();
            copy.ExcludedSenderAddresses = ExcludedSenderAddresses == null
                ? new string[0] : (string[])ExcludedSenderAddresses.Clone();
            return copy;
        }

        internal static TickerOptions Load(bool demo)
        {
            var options = new TickerOptions();
            try
            {
                string path = SettingsFile.GetPath(GetFileName(demo));
                if (path == null || !File.Exists(path))
                    return options;

                var settings = new Dictionary<string, string>(StringComparer.Ordinal);
                var excludedFolders = new List<TickerFolder>();
                var excludedSenders = new List<string>();
                foreach (string line in File.ReadLines(path))
                {
                    int separator = line.IndexOf('=');
                    if (separator <= 0)
                        continue;
                    string key = line.Substring(0, separator);
                    string value = line.Substring(separator + 1);
                    if (key == "ExcludedFolder")
                    {
                        TickerFolder folder = ReadFolder(value);
                        if (folder != null && !excludedFolders.Exists(item => SameFolder(item, folder)))
                            excludedFolders.Add(folder);
                    }
                    else if (key == "ExcludedSender")
                    {
                        excludedSenders.Add(Decode(value));
                    }
                    // Legacy Folder entries were an allow-list. Keep them out of exclusions.
                    else if (key != "Folder")
                    {
                        settings[key] = value;
                    }
                }

                options.Visibility = ReadEnum(settings, "Visibility", options.Visibility);
                options.View = ReadEnum(settings, "View", options.View);
                options.DoubleClick = ReadEnum(settings, "DoubleClick", options.DoubleClick);
                options.Importance = ReadEnum(settings, "Importance", options.Importance);
                options.AlwaysOnTop = ReadBool(settings, "AlwaysOnTop", options.AlwaysOnTop);
                options.AutoDock = ReadBool(settings, "AutoDock", options.AutoDock);
                options.LaunchOutlook = ReadBool(settings, "LaunchOutlook", options.LaunchOutlook);
                options.KeepOutlookRunning = ReadBool(settings, "KeepOutlookRunning", options.KeepOutlookRunning);
                options.CloseOutlookOnExit = ReadBool(settings, "CloseOutlookOnExit", options.CloseOutlookOnExit);
                options.Speed = ReadInt(settings, "Speed", options.Speed, MinimumSpeed, MaximumSpeed);
                options.MinAgeMinutes = ReadInt(settings, "MinAge", options.MinAgeMinutes, 0, MaximumAge);
                options.MaxAgeMinutes = ReadInt(settings, "MaxAge", options.MaxAgeMinutes, 0, MaximumAge);
                if (options.MaxAgeMinutes != 0 && options.MinAgeMinutes > options.MaxAgeMinutes)
                    options.MinAgeMinutes = options.MaxAgeMinutes;
                options.FontSize = ReadInt(settings, "FontSize", options.FontSize, MinimumFontSize, MaximumFontSize);
                string encodedFont;
                if (settings.TryGetValue("FontFamily", out encodedFont))
                {
                    string decoded = Decode(encodedFont);
                    if (!string.IsNullOrWhiteSpace(decoded))
                        options.FontFamily = decoded;
                }
                if (!settings.ContainsKey("PaletteVersion"))
                {
                    RemoveOldDefault(settings, "PanelColor", "19222F");
                    RemoveOldDefault(settings, "SenderColor", "99D5F4");
                    RemoveOldDefault(settings, "SubjectColor", "F6F9FD");
                    RemoveOldDefault(settings, "MetadataColor", "B9C9DA");
                    RemoveOldDefault(settings, "PriorityColor", "FFC36E");
                }
                options.PanelColor = ReadColor(settings, "PanelColor", options.PanelColor);
                options.SenderColor = ReadColor(settings, "SenderColor", options.SenderColor);
                options.SubjectColor = ReadColor(settings, "SubjectColor", options.SubjectColor);
                options.MetadataColor = ReadColor(settings, "MetadataColor", options.MetadataColor);
                options.PriorityColor = ReadColor(settings, "PriorityColor", options.PriorityColor);
                options.ExcludedFolders = excludedFolders.ToArray();
                options.ExcludedSenderAddresses = NormalizeSenderAddresses(excludedSenders);
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error))
                    throw;
            }

            return options;
        }

        internal bool TrySave(bool demo, out Exception error)
        {
            var lines = new List<string>
            {
                "Visibility=" + Visibility,
                "View=" + View,
                "DoubleClick=" + DoubleClick,
                "Importance=" + Importance,
                "AlwaysOnTop=" + AlwaysOnTop,
                "AutoDock=" + AutoDock,
                "LaunchOutlook=" + LaunchOutlook,
                "KeepOutlookRunning=" + KeepOutlookRunning,
                "CloseOutlookOnExit=" + CloseOutlookOnExit,
                "Speed=" + Speed.ToString(CultureInfo.InvariantCulture),
                "MinAge=" + MinAgeMinutes.ToString(CultureInfo.InvariantCulture),
                "MaxAge=" + MaxAgeMinutes.ToString(CultureInfo.InvariantCulture),
                "FontFamily=" + Encode(FontFamily),
                "FontSize=" + FontSize.ToString(CultureInfo.InvariantCulture),
                "PaletteVersion=2",
                "PanelColor=" + FormatColor(PanelColor),
                "SenderColor=" + FormatColor(SenderColor),
                "SubjectColor=" + FormatColor(SubjectColor),
                "MetadataColor=" + FormatColor(MetadataColor),
                "PriorityColor=" + FormatColor(PriorityColor)
            };

            foreach (TickerFolder folder in ExcludedFolders ?? new TickerFolder[0])
            {
                if (folder == null || string.IsNullOrEmpty(folder.EntryId))
                    continue;
                lines.Add("ExcludedFolder=" + Encode(folder.EntryId) + "|" + Encode(folder.StoreId) + "|" + Encode(folder.Name));
            }
            foreach (string address in NormalizeSenderAddresses(ExcludedSenderAddresses))
                lines.Add("ExcludedSender=" + Encode(address));

            return SettingsFile.TrySave(GetFileName(demo), path => File.WriteAllLines(path, lines), out error);
        }

        internal static bool SameFolder(TickerFolder first, TickerFolder second)
        {
            return string.Equals(first.EntryId, second.EntryId, StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(first.StoreId, second.StoreId, StringComparison.OrdinalIgnoreCase);
        }

        internal static string NormalizeSenderAddress(string value, bool validateStructure = false)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;

            string input = value.Trim();
            if (input.IndexOf('@') <= 0 || input.IndexOf('\r') >= 0 || input.IndexOf('\n') >= 0)
                return null;

            try
            {
                var mailbox = new MailAddress(input);
                if (mailbox.DisplayName.Length != 0 ||
                    !string.Equals(mailbox.Address, input, StringComparison.OrdinalIgnoreCase))
                    return null;

                string local = mailbox.User;
                string host = mailbox.Host;
                bool literal = host[0] == '[';
                string normalizedHost = literal ? host : NormalizeDomain(host);
                if (validateStructure && !HasValidAddressStructure(local, normalizedHost, literal))
                    return null;

                // Older versions accepted domains that the stricter editor now rejects.
                return (local + "@" + (normalizedHost ?? host)).ToLowerInvariant();
            }
            catch (FormatException)
            {
                return null;
            }
        }

        private static bool HasValidAddressStructure(string local, string host, bool literal)
        {
            if (host == null)
                return false;

            int localBytes = Encoding.UTF8.GetByteCount(local);
            if (localBytes > 64 || localBytes + 1 + host.Length > 254)
                return false;

            if (local[0] != '"' && (local[0] == '.' || local[local.Length - 1] == '.' || local.Contains("..")))
                return false;

            return !literal || IsValidAddressLiteral(host.Substring(1, host.Length - 2));
        }

        private static string NormalizeDomain(string host)
        {
            try
            {
                var domain = new IdnMapping { UseStd3AsciiRules = true };
                string ascii = domain.GetAscii(host);
                return ascii.EndsWith(".", StringComparison.Ordinal) ? null : ascii;
            }
            catch (ArgumentException)
            {
                return null;
            }
        }

        private static bool IsValidAddressLiteral(string literal)
        {
            if (literal.StartsWith("IPv6:", StringComparison.OrdinalIgnoreCase))
                return literal.IndexOf('%') < 0 && Uri.CheckHostName(literal.Substring(5)) == UriHostNameType.IPv6;

            string[] parts = literal.Split('.');
            if (parts.Length != 4)
                return false;

            foreach (string part in parts)
            {
                byte octet;
                if (part.Length > 3 || part.IndexOf('\0') >= 0 ||
                    !byte.TryParse(part, NumberStyles.None, CultureInfo.InvariantCulture, out octet))
                    return false;
            }
            return true;
        }

        internal static string[] NormalizeSenderAddresses(IEnumerable<string> addresses)
        {
            var unique = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string address in addresses ?? new string[0])
            {
                string normalized = NormalizeSenderAddress(address);
                if (normalized != null && seen.Add(normalized))
                    unique.Add(normalized);
            }
            return unique.ToArray();
        }

        private static string GetFileName(bool demo)
        {
            return demo ? "demo-options.txt" : "options.txt";
        }

        private static TickerFolder ReadFolder(string raw)
        {
            string[] parts = raw.Split('|');
            if (parts.Length != 3)
                return null;
            string entryId = Decode(parts[0]);
            string storeId = Decode(parts[1]);
            if (string.IsNullOrEmpty(entryId) || string.IsNullOrEmpty(storeId))
                return null;
            string name = Decode(parts[2]);
            return new TickerFolder { EntryId = entryId, StoreId = storeId, Name = name };
        }

        private static string Encode(string value)
        {
            return Convert.ToBase64String(Encoding.UTF8.GetBytes(value ?? ""));
        }

        private static string Decode(string value)
        {
            try { return Encoding.UTF8.GetString(Convert.FromBase64String(value)); }
            catch (FormatException) { return ""; }
        }

        private static T ReadEnum<T>(Dictionary<string, string> settings, string key, T fallback) where T : struct
        {
            string value;
            T parsed;
            return settings.TryGetValue(key, out value) && Enum.TryParse(value, out parsed) &&
                Enum.IsDefined(typeof(T), parsed) ? parsed : fallback;
        }

        private static bool ReadBool(Dictionary<string, string> settings, string key, bool fallback)
        {
            string value;
            bool parsed;
            return settings.TryGetValue(key, out value) && bool.TryParse(value, out parsed) ? parsed : fallback;
        }

        private static int ReadInt(Dictionary<string, string> settings, string key, int fallback, int minimum, int maximum)
        {
            string value;
            int parsed;
            return settings.TryGetValue(key, out value) &&
                int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed) ?
                Math.Max(minimum, Math.Min(maximum, parsed)) : fallback;
        }

        private static string FormatColor(Color value)
        {
            return (value.ToArgb() & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
        }

        private static Color ReadColor(Dictionary<string, string> settings, string key, Color fallback)
        {
            string value;
            int parsed;
            return settings.TryGetValue(key, out value) && value.Length == 6 &&
                int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out parsed) ?
                Color.FromArgb(unchecked((int)0xFF000000) | parsed) : fallback;
        }

        private static void RemoveOldDefault(Dictionary<string, string> settings, string key, string formerDefault)
        {
            string value;
            if (settings.TryGetValue(key, out value) && string.Equals(value, formerDefault, StringComparison.OrdinalIgnoreCase))
                settings.Remove(key);
        }
    }

    internal static class SettingsFile
    {
        internal static string GetPath(string fileName)
        {
            string directory = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return string.IsNullOrEmpty(directory) ? null : Path.Combine(directory, "OutlookMailTicker", fileName);
        }

        internal static bool TrySave(string fileName, Action<string> writeContents, out Exception error)
        {
            string temporary = null;
            try
            {
                string path = GetPath(fileName);
                if (path == null)
                    throw new IOException("Папка локальных данных пользователя недоступна.");

                Directory.CreateDirectory(Path.GetDirectoryName(path));
                temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                writeContents(temporary);
                if (File.Exists(path))
                    File.Replace(temporary, path, null);
                else
                    File.Move(temporary, path);
                temporary = null;
                error = null;
                return true;
            }
            catch (Exception failure)
            {
                if (!IsAccessError(failure))
                    throw;
                error = failure;
                return false;
            }
            finally
            {
                if (temporary != null)
                {
                    try { File.Delete(temporary); }
                    catch (Exception failure)
                    {
                        if (!IsAccessError(failure))
                            throw;
                    }
                }
            }
        }

        internal static bool IsAccessError(Exception error)
        {
            return error is IOException || error is UnauthorizedAccessException || error is SecurityException;
        }
    }
}
