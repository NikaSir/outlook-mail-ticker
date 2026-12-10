using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.InteropServices;

namespace OutlookMailTicker
{
    internal static class MailNotificationSound
    {
        internal const string DefaultAlias = "MailBeep";
        internal const string CustomWave = "CustomWave";

        private const uint Asynchronous = 0x0001;
        private const uint NoDefault = 0x0002;
        private const uint Alias = 0x00010000;
        private const uint FileName = 0x00020000;
        private const uint SystemAudio = 0x00200000;

        internal sealed class Choice
        {
            internal readonly string Value;
            internal readonly string Label;

            internal Choice(string value, string label)
            {
                Value = value;
                Label = label;
            }

            public override string ToString() { return Label; }
        }

        internal static readonly ReadOnlyCollection<Choice> Choices = Array.AsReadOnly(new[]
        {
            new Choice(DefaultAlias, "Новое письмо Windows"),
            new Choice("Notification.Default", "Уведомление Windows"),
            new Choice("Notification.IM", "Мгновенное сообщение Windows"),
            new Choice("Notification.Reminder", "Напоминание Windows"),
            new Choice("SystemAsterisk", "Сведения Windows"),
            new Choice(CustomWave, "Свой WAV-файл")
        });

        internal static string NormalizeChoice(string value)
        {
            foreach (Choice choice in Choices)
                if (string.Equals(value, choice.Value, StringComparison.OrdinalIgnoreCase))
                    return choice.Value;
            return DefaultAlias;
        }

        internal static bool IsLocalWavePath(string path)
        {
            if (string.IsNullOrEmpty(path) || path.Length < 7 || path[1] != ':' ||
                (path[2] != '\\' && path[2] != '/') || path.IndexOf(':', 2) >= 0 ||
                !path.EndsWith(".wav", StringComparison.OrdinalIgnoreCase))
                return false;

            char drive = char.ToUpperInvariant(path[0]);
            if (drive < 'A' || drive > 'Z')
                return false;

            for (int index = 3; index < path.Length; index++)
            {
                char character = path[index];
                if (char.IsControl(character) || "*?<>|\"".IndexOf(character) >= 0)
                    return false;
            }
            return true;
        }

        internal static bool Play(string choice, string wavePath)
        {
            string value = NormalizeChoice(choice);
            const uint commonFlags = Asynchronous | NoDefault | SystemAudio;
            if (value != CustomWave)
                return PlaySound(value, IntPtr.Zero, commonFlags | Alias);

            return IsLocalWavePath(wavePath) && File.Exists(wavePath) &&
                PlaySound(wavePath, IntPtr.Zero, commonFlags | FileName);
        }

        [DllImport("winmm.dll", EntryPoint = "PlaySoundW", CharSet = CharSet.Unicode, ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PlaySound(string soundName, IntPtr module, uint flags);
    }
}
