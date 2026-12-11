using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OutlookMailTicker;

namespace NikaS.OutlookMailTicker.Addin
{
    internal sealed class PaneReadResult
    {
        internal readonly PaneConversation Conversation;
        internal readonly bool CanRetry;

        internal PaneReadResult(PaneConversation conversation, bool canRetry = false)
        {
            Conversation = conversation;
            CanRetry = canRetry;
        }
    }

    internal sealed class PaneWorkerClient : IDisposable
    {
        private const int RequestTimeout = 15000;
        private readonly string executable;
        private readonly SemaphoreSlim pending = new SemaphoreSlim(1);
        private readonly object gate = new object();
        private Process worker;
        private volatile bool disposed;

        internal PaneWorkerClient(string executable)
        {
            this.executable = executable;
        }

        internal async Task<PaneReadResult> ReadAsync(string entryId, string storeId)
        {
            if (!OutlookPaneProtocol.IsValidId(entryId) || !OutlookPaneProtocol.IsValidId(storeId))
                throw new ArgumentException("The selected Outlook item must have valid identifiers.");
            await pending.WaitAsync().ConfigureAwait(false);
            try
            {
                using (var cancellation = new CancellationTokenSource())
                {
                    CancellationToken token = cancellation.Token;
                    Task<PaneConversation> read = Task.Run(() => Exchange(entryId, storeId, token), token);
                    if (await Task.WhenAny(read, Task.Delay(RequestTimeout, token)).ConfigureAwait(false) == read)
                    {
                        cancellation.Cancel();
                        return new PaneReadResult(await read.ConfigureAwait(false));
                    }

                    cancellation.Cancel();
                    StopWorker();
                    IgnoreFailure(read);
                    return new PaneReadResult(PaneConversation.Message("Outlook не успел загрузить переписку."), true);
                }
            }
            catch (Exception error)
            {
                if (!(error is IOException) && !(error is InvalidDataException) && !(error is Win32Exception) &&
                    !(error is InvalidOperationException) && !(error is UnauthorizedAccessException) &&
                    !(error is ArgumentException))
                    throw;
                StopWorker();
                return new PaneReadResult(PaneConversation.Message("Не удалось загрузить переписку через Ленту Outlook."),
                    error is IOException);
            }
            finally
            {
                pending.Release();
            }
        }

        private static void IgnoreFailure(Task task)
        {
            task.ContinueWith(fault => GC.KeepAlive(fault.Exception), TaskContinuationOptions.OnlyOnFaulted);
        }

        private PaneConversation Exchange(string entryId, string storeId, CancellationToken token)
        {
            Process active;
            lock (gate)
            {
                if (disposed)
                    return PaneConversation.Message("Панель переписки закрыта.");
                token.ThrowIfCancellationRequested();
                if (worker == null)
                    worker = StartWorker();
                active = worker;
            }
            OutlookPaneProtocol.WriteRequest(active.StandardInput.BaseStream, entryId, storeId);
            PaneConversation result = OutlookPaneProtocol.ReadConversation(active.StandardOutput.BaseStream);
            if (result == null)
                throw new EndOfStreamException();
            return result;
        }

        private Process StartWorker()
        {
            if (string.IsNullOrEmpty(executable) || !Path.IsPathRooted(executable) || !File.Exists(executable) ||
                !string.Equals(Path.GetFileName(executable), "OutlookMailTicker.exe", StringComparison.OrdinalIgnoreCase) ||
                new DriveInfo(Path.GetPathRoot(executable)).DriveType != DriveType.Fixed)
                throw new InvalidOperationException("The registered Outlook Mail Ticker executable is unavailable.");

            string arguments;
            using (Process outlook = Process.GetCurrentProcess())
                arguments = OutlookPaneProtocol.WorkerSwitch + " " + outlook.Id.ToString(CultureInfo.InvariantCulture);
            var start = new ProcessStartInfo(executable, arguments)
            {
                WorkingDirectory = Path.GetDirectoryName(executable),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true
            };
            Process child = Process.Start(start);
            if (child == null)
                throw new InvalidOperationException("The Outlook pane worker could not start.");
            return child;
        }

        private void StopWorker()
        {
            Process active;
            lock (gate)
            {
                active = worker;
                worker = null;
            }
            if (active == null)
                return;
            using (active)
            {
                try
                {
                    if (!active.HasExited)
                        active.Kill();
                }
                catch (InvalidOperationException) { }
                catch (Win32Exception) { }
            }
        }

        public void Dispose()
        {
            // Reject queued work immediately without waiting for process startup on Outlook's UI thread.
            disposed = true;
            Task.Run((Action)StopWorker);
        }
    }
}
