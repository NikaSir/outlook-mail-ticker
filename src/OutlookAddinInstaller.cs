using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using Microsoft.Win32;

namespace OutlookMailTicker
{
    internal static class OutlookAddinInstaller
    {
        private const string ProgId = "NikaS.OutlookMailTicker.Addin";
        private const string ClassId = "{18BB805B-78F9-46FB-81B9-B52BF73BDA16}";
        private const string ClassName = ProgId + ".Connect";
        private const string DllName = ProgId + ".dll";
        private const string OwnerValue = "NikaSOutlookMailTickerOwner";
        private const string ClassPath = @"Software\Classes\CLSID\" + ClassId;
        private const string ProgIdPath = @"Software\Classes\" + ProgId;
        private const string AddinPath = @"Software\Microsoft\Office\Outlook\Addins\" + ProgId;
        private const string SettingsPath = @"Software\NikaS\OutlookMailTicker\OutlookAddin";

        internal static void Install(string executablePath)
        {
            string ticker = Path.GetFullPath(executablePath);
            if (!string.Equals(Path.GetFileName(ticker), "OutlookMailTicker.exe", StringComparison.OrdinalIgnoreCase) ||
                new DriveInfo(Path.GetPathRoot(ticker)).DriveType != DriveType.Fixed || !File.Exists(ticker))
                throw new InvalidOperationException("Запустите OutlookMailTicker.exe из распакованной папки на локальном диске.");

            string source = Path.Combine(Path.GetDirectoryName(ticker), DllName);
            if (!File.Exists(source))
                throw new InvalidOperationException("Распакуйте архив Ленты целиком. Рядом с программой должна быть надстройка Outlook.");

            using (var user64 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var user32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
            {
                // Class IDs are redirected. ProgIDs, Outlook discovery and our settings are shared.
                var previous = new[]
                {
                    RegistryRegistration.Capture(user64, ClassPath),
                    RegistryRegistration.Capture(user32, ClassPath),
                    RegistryRegistration.Capture(user64, ProgIdPath),
                    RegistryRegistration.Capture(user64, SettingsPath),
                    RegistryRegistration.Capture(user64, AddinPath)
                };
                string assemblyName;
                string deployed = Deploy(source, out assemblyName);
                string codeBase = new Uri(deployed).AbsoluteUri;
                int changing = 0;
                try
                {
                    changing++;
                    RegisterClass(user64, assemblyName, codeBase);
                    changing++;
                    RegisterClass(user32, assemblyName, codeBase);
                    changing++;
                    using (var key = CreateOwnedKey(user64, ProgIdPath))
                    using (var clsid = key.CreateSubKey("CLSID"))
                    {
                        key.SetValue("", ClassName);
                        clsid.SetValue("", ClassId);
                    }
                    changing++;
                    using (var key = CreateOwnedKey(user64, SettingsPath))
                        key.SetValue("TickerPath", ticker);

                    // Outlook discovery is enabled only after both registry views and the local path are ready.
                    changing++;
                    using (var key = CreateOwnedKey(user64, AddinPath))
                    {
                        key.SetValue("FriendlyName", "NikaS — Дерево переписки");
                        key.SetValue("Description", "Открывает дерево переписки выбранного письма в Ленте Outlook.");
                        key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                    }
                }
                catch (Exception error)
                {
                    var failures = new List<Exception>();
                    while (changing > 0)
                    {
                        try { previous[--changing].Restore(); }
                        catch (Exception rollbackError) { failures.Add(rollbackError); }
                    }
                    if (failures.Count == 0)
                        throw;
                    failures.Insert(0, error);
                    throw new InvalidOperationException("Не удалось установить надстройку и восстановить прежнюю регистрацию.",
                        new AggregateException(failures));
                }
            }
        }

        private static string Deploy(string source, out string assemblyName)
        {
            using (var input = File.Open(source, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var sha = SHA256.Create())
            {
                AssemblyName assembly = AssemblyName.GetAssemblyName(source);
                if (!string.Equals(assembly.Name, ProgId, StringComparison.Ordinal))
                    throw new InvalidOperationException("Файл надстройки Outlook не соответствует комплекту Ленты.");
                assemblyName = assembly.FullName;
                string hash = BitConverter.ToString(sha.ComputeHash(input)).Replace("-", "");
                string directory = SettingsFile.GetPath(Path.Combine("OutlookAddin", hash));
                if (directory == null)
                    throw new IOException("Папка локальных данных пользователя недоступна.");
                Directory.CreateDirectory(directory);
                string destination = Path.Combine(directory, DllName);
                if (File.Exists(destination))
                {
                    using (var existing = File.OpenRead(destination))
                        if (hash == BitConverter.ToString(sha.ComputeHash(existing)).Replace("-", ""))
                            return destination;
                }

                string staged = destination + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    input.Position = 0;
                    using (var output = File.Open(staged, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                        input.CopyTo(output);
                    if (File.Exists(destination))
                        File.Replace(staged, destination, null);
                    else
                        File.Move(staged, destination);
                    return destination;
                }
                finally
                {
                    if (File.Exists(staged))
                        File.Delete(staged);
                }
            }
        }

        private static void RegisterClass(RegistryKey root, string assembly, string codeBase)
        {
            using (var key = CreateOwnedKey(root, ClassPath))
            using (var progId = key.CreateSubKey("ProgID"))
            using (var server = key.CreateSubKey("InprocServer32"))
            {
                key.SetValue("", ClassName);
                progId.SetValue("", ProgId);
                server.SetValue("", "mscoree.dll");
                server.SetValue("ThreadingModel", "Both");
                server.SetValue("Class", ClassName);
                server.SetValue("Assembly", assembly);
                server.SetValue("RuntimeVersion", "v4.0.30319");
                server.SetValue("CodeBase", codeBase);
            }
        }

        private static RegistryKey CreateOwnedKey(RegistryKey root, string path)
        {
            var key = root.CreateSubKey(path);
            try
            {
                key.SetValue(OwnerValue, ClassId);
                return key;
            }
            catch
            {
                key.Dispose();
                throw;
            }
        }

        private sealed class RegistryRegistration
        {
            private readonly RegistryKey root;
            private readonly string path;
            private readonly RegistrySnapshot snapshot;

            private RegistryRegistration(RegistryKey root, string path, RegistrySnapshot snapshot)
            {
                this.root = root;
                this.path = path;
                this.snapshot = snapshot;
            }

            internal static RegistryRegistration Capture(RegistryKey root, string path)
            {
                using (var key = root.OpenSubKey(path))
                {
                    if (key == null)
                        return new RegistryRegistration(root, path, null);
                    if (!string.Equals(key.GetValue(OwnerValue) as string, ClassId, StringComparison.Ordinal))
                        throw new InvalidOperationException("Обнаружена другая регистрация кнопки Outlook с тем же идентификатором.");
                    return new RegistryRegistration(root, path, new RegistrySnapshot(key));
                }
            }

            internal void Restore()
            {
                root.DeleteSubKeyTree(path, false);
                if (snapshot != null)
                    using (var key = root.CreateSubKey(path))
                        snapshot.WriteTo(key);
            }
        }

        private sealed class RegistrySnapshot
        {
            private readonly Dictionary<string, Tuple<object, RegistryValueKind>> values =
                new Dictionary<string, Tuple<object, RegistryValueKind>>();
            private readonly Dictionary<string, RegistrySnapshot> children = new Dictionary<string, RegistrySnapshot>();

            internal RegistrySnapshot(RegistryKey key)
            {
                foreach (string name in key.GetValueNames())
                    values.Add(name, Tuple.Create(key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames),
                        key.GetValueKind(name)));
                foreach (string name in key.GetSubKeyNames())
                    using (var child = key.OpenSubKey(name))
                        children.Add(name, new RegistrySnapshot(child));
            }

            internal void WriteTo(RegistryKey key)
            {
                foreach (var value in values)
                    key.SetValue(value.Key, value.Value.Item1, value.Value.Item2);
                foreach (var child in children)
                    using (var childKey = key.CreateSubKey(child.Key))
                        child.Value.WriteTo(childKey);
            }
        }
    }
}
