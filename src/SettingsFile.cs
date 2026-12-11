using System;
using System.IO;
using System.Security;

namespace OutlookMailTicker
{
    internal static class SettingsFile
    {
        internal const string OptionsFileName = "options.txt";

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
