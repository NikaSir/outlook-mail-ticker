using System;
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
        public int Displays { get; private set; }
        public int Activations { get; private set; }
        public void Display() { Displays++; }
        public void Activate() { Activations++; }
    }
}
