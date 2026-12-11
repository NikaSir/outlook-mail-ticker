using System;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;

namespace OutlookMailTicker
{
    internal sealed class OutlookConversationCommand : IDisposable
    {
        internal const string Switch = "--outlook-conversation";
        private const int MaximumIdLength = 4096;
        private const int ConnectionTimeout = 2500;
        private readonly Action<MailPreview> receive;
        private readonly string pipeName;
        private readonly PipeSecurity security;
        private readonly object gate = new object();
        private NamedPipeServerStream active;
        private bool disposed;

        internal OutlookConversationCommand(Action<MailPreview> receive, Guid? isolatedChannel = null)
        {
            this.receive = receive;
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
            {
                pipeName = PipeName(identity.User, isolatedChannel);
                security = new PipeSecurity();
                security.SetAccessRuleProtection(true, false);
                security.AddAccessRule(new PipeAccessRule(identity.User, PipeAccessRights.FullControl, AccessControlType.Allow));
            }
            var listener = new Thread(Listen) { IsBackground = true, Name = "Outlook conversation command" };
            listener.Start();
        }

        internal static MailPreview Parse(string[] args)
        {
            if (args.Length != 3 || !string.Equals(args[0], Switch, StringComparison.OrdinalIgnoreCase))
                return null;
            return ParseIds(args[1], args[2]);
        }

        private static MailPreview ParseIds(string entryId, string storeId)
        {
            return IsValidId(entryId) && IsValidId(storeId)
                ? new MailPreview { EntryId = entryId, StoreId = storeId }
                : null;
        }

        private static bool IsValidId(string id)
        {
            if (string.IsNullOrEmpty(id) || id.Length > MaximumIdLength || id.Length % 2 != 0)
                return false;
            foreach (char character in id)
            {
                if (!(character >= '0' && character <= '9') && !(character >= 'A' && character <= 'F') &&
                    !(character >= 'a' && character <= 'f'))
                    return false;
            }
            return true;
        }

        internal static bool Send(MailPreview mail, Guid? isolatedChannel = null)
        {
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
            using (var pipe = new NamedPipeClientStream(".", PipeName(identity.User, isolatedChannel), PipeDirection.Out,
                PipeOptions.None, TokenImpersonationLevel.Identification))
            {
                try
                {
                    pipe.Connect(ConnectionTimeout);
                    uint serverProcessId;
                    if (GetNamedPipeServerProcessId(pipe.SafePipeHandle, out serverProcessId) && serverProcessId != 0)
                        AllowSetForegroundWindow(serverProcessId);
                    byte[] data = Encoding.ASCII.GetBytes(mail.EntryId + "\n" + mail.StoreId + "\n");
                    pipe.Write(data, 0, data.Length);
                    return true;
                }
                catch (TimeoutException) { return false; }
                catch (IOException) { return false; }
                catch (UnauthorizedAccessException) { return false; }
            }
        }

        private static string PipeName(SecurityIdentifier user, Guid? isolatedChannel)
        {
            using (Process process = Process.GetCurrentProcess())
                return "NikaS.OutlookMailTicker.Conversation." + user.Value + "." + process.SessionId +
                    (isolatedChannel.HasValue ? "." + isolatedChannel.Value.ToString("N") : "");
        }

        private void Listen()
        {
            while (true)
            {
                try
                {
                    NamedPipeServerStream pipe;
                    lock (gate)
                    {
                        if (disposed)
                            return;
                        pipe = new NamedPipeServerStream(pipeName, PipeDirection.In, 1, PipeTransmissionMode.Byte,
                            PipeOptions.Asynchronous, MaximumIdLength * 2 + 2, 0, security);
                        active = pipe;
                    }
                    MailPreview mail;
                    using (pipe)
                    {
                        pipe.WaitForConnection();
                        mail = Read(pipe);
                    }
                    if (mail != null)
                        receive(mail);
                }
                catch (IOException) { Thread.Sleep(150); }
                catch (ObjectDisposedException) { return; }
                catch (UnauthorizedAccessException) { return; }
                finally
                {
                    lock (gate)
                        active = null;
                }
            }
        }

        private static MailPreview Read(NamedPipeServerStream pipe)
        {
            var buffer = new byte[MaximumIdLength * 2 + 2];
            int length = 0;
            int separators = 0;
            var elapsed = Stopwatch.StartNew();
            while (length < buffer.Length && separators < 2)
            {
                int remaining = ConnectionTimeout - (int)elapsed.ElapsedMilliseconds;
                if (remaining <= 0)
                    return null;
                Task<int> pending = pipe.ReadAsync(buffer, length, buffer.Length - length);
                if (Task.WhenAny(pending, Task.Delay(remaining)).GetAwaiter().GetResult() != pending)
                {
                    // Closing the server cancels any outstanding read. Observe its failure.
                    pending.ContinueWith(task => GC.KeepAlive(task.Exception), TaskContinuationOptions.OnlyOnFaulted);
                    return null;
                }
                int count = pending.GetAwaiter().GetResult();
                if (count == 0)
                    break;
                for (int i = length; i < length + count; i++)
                    if (buffer[i] == '\n')
                        separators++;
                length += count;
            }

            if (separators != 2 || length == 0 || buffer[length - 1] != '\n')
                return null;
            string[] ids = Encoding.ASCII.GetString(buffer, 0, length - 1).Split('\n');
            return ids.Length == 2 ? ParseIds(ids[0], ids[1]) : null;
        }

        public void Dispose()
        {
            lock (gate)
            {
                disposed = true;
                if (active != null)
                    active.Dispose();
            }
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetNamedPipeServerProcessId(SafePipeHandle pipe, out uint serverProcessId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool AllowSetForegroundWindow(uint processId);
    }
}
