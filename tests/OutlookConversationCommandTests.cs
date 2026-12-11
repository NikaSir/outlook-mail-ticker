using System;
using System.Threading;
using OutlookMailTicker;

internal static class OutlookConversationCommandTests
{
    internal static void Run()
    {
        MailPreview command = OutlookConversationCommand.Parse(new[]
        {
            OutlookConversationCommand.Switch, "00A7EF", "B100A2"
        });
        Require(command != null && command.EntryId == "00A7EF" && command.StoreId == "B100A2",
            "The ribbon command keeps both Outlook identity fields.");
        Require(OutlookConversationCommand.Parse(new[]
        {
            OutlookConversationCommand.Switch, "00A7EF", "& not a store"
        }) == null, "The command rejects non-MAPI arguments.");
        Require(OutlookConversationCommand.Parse(new[]
        {
            OutlookConversationCommand.Switch, new string('A', 4098), "B100A2"
        }) == null, "The command rejects oversized identifiers.");

        var channel = Guid.NewGuid();
        MailPreview received = null;
        using (var ready = new ManualResetEvent(false))
        using (var listener = new OutlookConversationCommand(delegate(MailPreview mail)
        {
            received = mail;
            ready.Set();
        }, channel))
        {
            Require(OutlookConversationCommand.Send(command, channel) && ready.WaitOne(3000),
                "A second instance forwards the captured Explorer selection to the local listener.");
            Require(received != null && received.EntryId == command.EntryId && received.StoreId == command.StoreId,
                "The IPC channel forwards the exact message and store identifiers together.");
        }

        const string shortBody = "Привет\r\nПроверочный текст";
        Require(OutlookReader.LimitPreviewText(shortBody) == shortBody, "Short previews preserve plain text.");
        string longBody = new string('А', 31999) + "\U0001F642" + new string('Б', 100);
        string limited = OutlookReader.LimitPreviewText(longBody);
        Require(limited.StartsWith(new string('А', 31999) + "\r\n", StringComparison.Ordinal) &&
            !limited.Contains("Б"), "Long previews omit trailing content without splitting a Unicode character.");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
