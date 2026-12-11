using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("NikaS.OutlookMailTicker.Addin")]
[assembly: AssemblyVersion("1.0.1.0")]
[assembly: ComVisible(false)]

namespace NikaS.OutlookMailTicker.Addin
{
    [ComVisible(true), ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int mode,
            [MarshalAs(UnmanagedType.IDispatch)] object addIn,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int mode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), ComImport, Guid("000C0396-0000-0000-C000-000000000046"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), Guid("3C348529-5691-478A-B46D-F2FFDC911C5F"),
        InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IConversationRibbonCallbacks
    {
        [DispId(1)] void ShowConversation([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("18BB805B-78F9-46FB-81B9-B52BF73BDA16"),
        ProgId("NikaS.OutlookMailTicker.Addin"), ClassInterface(ClassInterfaceType.None),
        ComDefaultInterface(typeof(IConversationRibbonCallbacks))]
    public sealed class Connect : IConversationRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility
    {
        private const string SettingsKey = @"Software\NikaS\OutlookMailTicker\OutlookAddin";
        private const string TickerExecutable = "OutlookMailTicker.exe";
        private const int ExplorerClass = 34;
        private const int MailClass = 43;
        private bool opening;

        public void OnConnection(object application, int mode, object addIn, ref Array custom) { }
        public void OnDisconnection(int mode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            if (ribbonId != "Microsoft.Outlook.Explorer")
                return null;

            // The NikaS.OfficeLinks add-in uses the same qualified group on Outlook's Mail tab.
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" " +
                "xmlns:nikas=\"urn:nikas:outlook:service\"><ribbon><tabs>" +
                "<tab idMso=\"TabMail\"><group idQ=\"nikas:OutlookService\" label=\"Сервис\">" +
                "<button id=\"NikaSTickerConversation\" label=\"Дерево переписки\" " +
                "size=\"large\" showImage=\"true\" imageMso=\"ArrangeByConversation\" " +
                "screentip=\"Дерево переписки\" supertip=\"Откройте дерево для одного выделенного письма в Ленте Outlook.\" " +
                "onAction=\"ShowConversation\"/></group></tab></tabs></ribbon></customUI>";
        }

        public void ShowConversation(object control)
        {
            if (opening)
                return;

            opening = true;
            try
            {
                string entryId;
                string storeId;
                if (!TryReadSelectedMail(control, out entryId, out storeId))
                {
                    Notify("Выделите одно письмо в списке Outlook.");
                    return;
                }

                StartTicker(entryId, storeId);
            }
            catch (Exception error)
            {
                Notify("Не удалось открыть дерево в Ленте Outlook (0x" +
                    unchecked((uint)error.GetBaseException().HResult).ToString("X8", CultureInfo.InvariantCulture) + ").");
            }
            finally
            {
                opening = false;
            }
        }

        internal static bool TryReadSelectedMail(object control, out string entryId, out string storeId)
        {
            entryId = null;
            storeId = null;
            if (control == null)
                return false;

            object explorer = null;
            object selection = null;
            object item = null;
            object folder = null;
            try
            {
                explorer = ((dynamic)control).Context;
                if (explorer == null || (int)((dynamic)explorer).Class != ExplorerClass)
                    return false;

                selection = ((dynamic)explorer).Selection;
                if (selection == null || (int)((dynamic)selection).Count != 1)
                    return false;

                item = ((dynamic)selection)[1];
                if (item == null || (int)((dynamic)item).Class != MailClass ||
                    !IsMailMessageClass((string)((dynamic)item).MessageClass))
                    return false;

                string selectedEntryId = ((dynamic)item).EntryID;
                if (!IsMapiId(selectedEntryId))
                    return false;

                folder = ((dynamic)item).Parent;
                string selectedStoreId = folder == null ? null : ((dynamic)folder).StoreID;
                if (!IsMapiId(selectedStoreId))
                    return false;

                entryId = selectedEntryId;
                storeId = selectedStoreId;
                return true;
            }
            finally
            {
                Release(folder);
                Release(item);
                Release(selection);
                Release(explorer);
            }
        }

        private static bool IsMailMessageClass(string value)
        {
            return value != null && (string.Equals(value, "IPM.Note", StringComparison.OrdinalIgnoreCase) ||
                value.StartsWith("IPM.Note.", StringComparison.OrdinalIgnoreCase));
        }

        private static bool IsMapiId(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length > 4096 || value.Length % 2 != 0)
                return false;

            foreach (char character in value)
            {
                if ((character < '0' || character > '9') && (character < 'a' || character > 'f') &&
                    (character < 'A' || character > 'F'))
                    return false;
            }
            return true;
        }

        private static void StartTicker(string entryId, string storeId)
        {
            string executable;
            using (var settings = Registry.CurrentUser.OpenSubKey(SettingsKey))
            {
                executable = settings == null ? null : settings.GetValue("TickerPath", null,
                    RegistryValueOptions.DoNotExpandEnvironmentNames) as string;
            }

            if (!IsLocalTickerPath(executable) || !File.Exists(executable))
            {
                Notify("Установите кнопку «Дерево переписки» из настроек Ленты Outlook.");
                return;
            }

            using (Process.Start(new ProcessStartInfo(executable,
                "--outlook-conversation " + entryId + " " + storeId)
            {
                UseShellExecute = false,
                WorkingDirectory = Path.GetDirectoryName(executable)
            })) { }
        }

        private static bool IsLocalTickerPath(string path)
        {
            if (string.IsNullOrEmpty(path) || path.Length < 3 || path[1] != ':' || path[2] != '\\' ||
                path.IndexOf(':', 2) >= 0 ||
                !string.Equals(Path.GetFileName(path), TickerExecutable, StringComparison.OrdinalIgnoreCase))
                return false;

            return new DriveInfo(Path.GetPathRoot(path)).DriveType == DriveType.Fixed;
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }

        private static void Notify(string message)
        {
            MessageBox.Show(message, "Дерево переписки", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
