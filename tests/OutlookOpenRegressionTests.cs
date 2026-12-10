using System;
using System.IO;
using System.Runtime.InteropServices;
using OutlookMailTicker;

internal static class OutlookOpenRegressionTests
{
    internal static void Run()
    {
        var active = new Explorer { WindowState = 1 };
        var other = new Explorer();
        var inbox = new Explorer();
        var application = new Application(active, other, inbox);
        OutlookLifecycle.ActivateExplorer(application, null);
        Require(active.Activations == 1 && active.WindowState == 2 && active.Displays == 0 && other.Activations == 0,
            "The minimized active Explorer should be restored and activated in place.");

        other.WindowState = 0;
        OutlookLifecycle.ActivateExplorer(new Application(null, other, inbox), null);
        Require(other.Activations == 1 && other.WindowState == 0 && other.Displays == 0 && inbox.Activations == 0,
            "An existing maximized Explorer should stay maximized and take focus.");

        OutlookLifecycle.ActivateExplorer(new Application(null, null, inbox), null);
        Require(inbox.Displays == 1 && inbox.Activations == 1,
            "Without an Explorer, the default Inbox should be displayed and activated.");

        int checks = 0;
        try
        {
            OutlookLifecycle.ActivateExplorer(new Application(null, null, inbox), () => checks++ == 0);
            throw new InvalidOperationException("A cancelled command should stop before displaying the Inbox.");
        }
        catch (OperationCanceledException)
        {
            Require(inbox.Displays == 1 && inbox.Activations == 1,
                "A cancelled command should neither display nor activate the Inbox.");
        }

        CheckReuseAfterAutomationFailure();
        CheckLaunchArguments();
    }

    private static void CheckReuseAfterAutomationFailure()
    {
        var explorer = new Explorer
        {
            ActivationError = new COMException("Outlook refused to activate the window", unchecked((int)0x80020009))
        };
        var application = new Application(explorer, null, null);
        Func<bool> activate = () =>
        {
            OutlookLifecycle.ActivateExplorer(application, null);
            return true;
        };
        int requests = 0;
        Func<bool> reuse = () =>
        {
            requests++;
            return true;
        };

        Require(OutlookLifecycle.ActivateOrReuse(activate, reuse, null) == OutlookOpenResult.ReuseRequested &&
            requests == 1, "DISP_E_EXCEPTION should request reuse through Outlook exactly once.");
        Require(OutlookLifecycle.ActivateOrReuse(() => false, () => false, null) == OutlookOpenResult.LaunchRequested,
            "The same command should report a new start if Outlook is no longer running.");

        explorer.ActivationError = null;
        Require(OutlookLifecycle.ActivateOrReuse(activate, reuse, null) == OutlookOpenResult.Activated &&
            requests == 1, "Successful Explorer activation should not launch Outlook again.");

        explorer.ActivationError = new COMException("Outlook closed during activation", unchecked((int)0x80020009));
        int checks = 0;
        try
        {
            OutlookLifecycle.ActivateOrReuse(activate, reuse, () => checks++ == 0);
            throw new InvalidOperationException("Cancellation should prevent a fallback launch.");
        }
        catch (OperationCanceledException)
        {
            Require(requests == 1, "The fallback should never run after the command is cancelled.");
        }
    }

    private static void CheckLaunchArguments()
    {
        string path = Path.Combine(Path.GetTempPath(), "Office", "OUTLOOK.EXE");
        var reuse = OutlookLifecycle.CreateStartInfo(path, true);
        Require(reuse.Arguments == "/recycle" && reuse.FileName == path && !reuse.UseShellExecute &&
            reuse.WorkingDirectory == Path.GetDirectoryName(path),
            "The explicit fallback should use /recycle with the verified Outlook executable.");
        Require(OutlookLifecycle.CreateStartInfo(path, false).Arguments == "",
            "Automatic startup should retain its original launch arguments.");
    }

    private static void Require(bool expected, string message)
    {
        if (!expected)
            throw new InvalidOperationException(message);
    }

    public sealed class Application
    {
        private readonly Explorer active;
        public readonly ExplorerCollection Explorers;
        private readonly Explorer inbox;

        public Application(Explorer active, Explorer other, Explorer inbox)
        {
            this.active = active;
            Explorers = new ExplorerCollection(other);
            this.inbox = inbox;
        }

        public Explorer ActiveExplorer() { return active; }
        public Namespace GetNamespace(string name)
        {
            Require(name == "MAPI", "The Outlook namespace should be MAPI.");
            return new Namespace(inbox);
        }
    }

    public sealed class ExplorerCollection
    {
        private readonly Explorer explorer;
        public ExplorerCollection(Explorer explorer) { this.explorer = explorer; }
        public int Count { get { return explorer == null ? 0 : 1; } }
        public Explorer Item(int index)
        {
            Require(index == 1 && explorer != null, "The first Outlook Explorer is at index 1.");
            return explorer;
        }
    }

    public sealed class Namespace
    {
        private readonly Explorer inbox;
        public Namespace(Explorer inbox) { this.inbox = inbox; }
        public Folder GetDefaultFolder(int folder)
        {
            Require(folder == 6, "The default folder should be the Inbox.");
            return new Folder(inbox);
        }
    }

    public sealed class Folder
    {
        private readonly Explorer explorer;
        public Folder(Explorer explorer) { this.explorer = explorer; }
        public Explorer GetExplorer() { return explorer; }
    }

    public sealed class Explorer
    {
        public int WindowState { get; set; }
        public Exception ActivationError { get; set; }
        public int Displays { get; private set; }
        public int Activations { get; private set; }
        public void Display() { Displays++; }
        public void Activate()
        {
            if (ActivationError != null)
                throw ActivationError;
            Activations++;
        }
    }
}
