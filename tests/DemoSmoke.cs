using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

internal static class DemoSmoke
{
    private const int StartupTimeoutMilliseconds = 15000;
    private const int MessageTimeoutMilliseconds = 2000;
    private const int ExitTimeoutMilliseconds = 10000;
    private const uint MessageFlags = 0x0001 | 0x0002; // SMTO_BLOCK | SMTO_ABORTIFHUNG
    private const uint GetText = 0x000D;
    private const uint Close = 0x0010;
    private const uint LeftButtonDown = 0x0201;
    private const uint LeftButtonUp = 0x0202;
    private const int LeftButton = 0x0001;

    private static int Main(string[] args)
    {
        try
        {
            Require(args.Length == 1, "Expected the path of the unpacked executable.");
            VerifyDemo(Path.GetFullPath(args[0]));
            Console.WriteLine("PASS Packaged demo ticker, unread list, and graceful exit without Outlook");
            return 0;
        }
        catch (Exception failure)
        {
            Console.Error.WriteLine(failure);
            return 1;
        }
    }

    private static void VerifyDemo(string executable)
    {
        Require(OutlookIsStopped(), "The demo smoke test requires a runner without Outlook running.");

        using (Process demo = Process.Start(new ProcessStartInfo(executable, "--demo")
        {
            WorkingDirectory = Path.GetDirectoryName(executable),
            UseShellExecute = false
        }))
        {
            try
            {
                Require(demo.WaitForInputIdle(StartupTimeoutMilliseconds), "The packaged demo did not start its message loop.");
                IntPtr ticker = WaitForVisibleWindow(demo, "Почта Outlook — демо");
                ClientRectangle bounds;
                Require(GetClientRect(ticker, out bounds) && bounds.Right > 0 && bounds.Bottom > 0,
                    "The demo ticker has an empty client area.");
                Require(MonitorFromWindow(ticker, 0) != IntPtr.Zero, "The demo ticker is outside the desktop.");

                // Click in the client area without moving the desktop pointer or targeting another process.
                var center = new IntPtr((bounds.Right / 2) | ((bounds.Bottom / 2) << 16));
                Send(ticker, LeftButtonDown, LeftButton, center);
                Send(ticker, LeftButtonUp, 0, center);
                Send(ticker, LeftButtonDown, LeftButton, center);
                Send(ticker, LeftButtonUp, 0, center);

                IntPtr unread = WaitForVisibleWindow(demo, "Непрочитанные письма Outlook — демо");
                Require(AreDpiAwarenessContextsEqual(new IntPtr(-4), GetWindowDpiAwarenessContext(unread)),
                    "The unpacked demo unread window did not use per-monitor DPI V2.");
                List<string> labels = ReadVisibleChildText(unread);
                Require(labels.Contains("Демо · 4 письма"), "The demo list did not show four sample messages.");
                Require(!labels.Contains("Открыть в Outlook"), "The demo list exposes the Outlook action.");
                Require(OutlookIsStopped(), "Outlook started while using the packaged demo.");

                Send(ticker, Close, 0, IntPtr.Zero);
                Require(demo.WaitForExit(ExitTimeoutMilliseconds), "The demo did not exit after its window closed.");
                Require(demo.ExitCode == 0, "The demo exited with code " + demo.ExitCode + ".");
                Require(OutlookIsStopped(), "Outlook started when the demo exited.");
            }
            finally
            {
                if (!demo.HasExited)
                {
                    try { demo.Kill(); }
                    catch (InvalidOperationException) { if (!demo.HasExited) throw; }
                    demo.WaitForExit(ExitTimeoutMilliseconds);
                }
            }
        }
    }

    private static bool OutlookIsStopped()
    {
        Process[] processes = Process.GetProcessesByName("OUTLOOK");
        foreach (Process process in processes)
            process.Dispose();
        return processes.Length == 0;
    }

    private static IntPtr WaitForVisibleWindow(Process demo, string caption)
    {
        var timer = Stopwatch.StartNew();
        var titles = new List<string>();
        do
        {
            titles.Clear();
            IntPtr found = FindVisibleWindow(demo.Id, caption, titles);
            if (found != IntPtr.Zero)
                return found;
            if (demo.WaitForExit(50))
                throw new InvalidOperationException("The demo exited before showing " + caption + ". Exit code: " + demo.ExitCode + ".");
        } while (timer.ElapsedMilliseconds < StartupTimeoutMilliseconds);

        throw new InvalidOperationException("The demo window is not visible: " + caption +
            ". Windows owned by the demo: " + string.Join(", ", titles));
    }

    private static IntPtr FindVisibleWindow(int processId, string caption, List<string> titles)
    {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate(IntPtr window, IntPtr state)
        {
            uint owner;
            GetWindowThreadProcessId(window, out owner);
            if (owner != (uint)processId)
                return true;

            // GetWindowText can return an empty caption for a borderless window in another process.
            string title = WindowText(window);
            bool visible = IsWindowVisible(window);
            if (title.Length > 0)
                titles.Add((visible ? "visible: " : "hidden: ") + title);
            if (!visible || !string.Equals(title, caption, StringComparison.Ordinal))
                return true;
            found = window;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    private static List<string> ReadVisibleChildText(IntPtr parent)
    {
        var labels = new List<string>();
        EnumChildWindows(parent, delegate(IntPtr child, IntPtr state)
        {
            if (!IsWindowVisible(child))
                return true;

            string text = WindowText(child);
            if (text.Length != 0)
                labels.Add(text);
            return true;
        }, IntPtr.Zero);
        return labels;
    }

    private static string WindowText(IntPtr window)
    {
        var buffer = new StringBuilder(128);
        UIntPtr length;
        IntPtr sent = ReadText(window, GetText, new UIntPtr((uint)buffer.Capacity), buffer,
            MessageFlags, MessageTimeoutMilliseconds, out length);
        return sent != IntPtr.Zero && length != UIntPtr.Zero ? buffer.ToString() : "";
    }

    private static void Send(IntPtr window, uint message, int buttons, IntPtr position)
    {
        UIntPtr result;
        if (SendMessageTimeout(window, message, new UIntPtr((uint)buttons), position,
            MessageFlags, MessageTimeoutMilliseconds, out result) == IntPtr.Zero)
            throw new Win32Exception(Marshal.GetLastWin32Error(), "The demo window did not process message " + message + ".");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ClientRectangle
    {
        internal int Left;
        internal int Top;
        internal int Right;
        internal int Bottom;
    }

    private delegate bool WindowVisitor(IntPtr window, IntPtr state);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool EnumWindows(WindowVisitor visitor, IntPtr state);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool EnumChildWindows(IntPtr parent, WindowVisitor visitor, IntPtr state);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool IsWindowVisible(IntPtr window);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool GetClientRect(IntPtr window, out ClientRectangle bounds);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr MonitorFromWindow(IntPtr window, uint flags);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);

    [DllImport("user32.dll", ExactSpelling = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AreDpiAwarenessContextsEqual(IntPtr first, IntPtr second);

    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", ExactSpelling = true, SetLastError = true)]
    private static extern IntPtr SendMessageTimeout(IntPtr window, uint message, UIntPtr wParam, IntPtr lParam,
        uint flags, uint timeout, out UIntPtr result);

    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", ExactSpelling = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr ReadText(IntPtr window, uint message, UIntPtr wParam, StringBuilder text,
        uint flags, uint timeout, out UIntPtr result);
}
