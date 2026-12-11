using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using OutlookMailTicker;

internal static class OutlookConversationTests
{
    private const int MapiNoSupport = unchecked((int)0x80040102);
    private const int MapiNotFound = unchecked((int)0x8004010F);
    private const string StoreColumn = "https://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
    private const string InternetId = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";
    private const string ReplyTo = "http://schemas.microsoft.com/mapi/proptag/0x1042001F";
    private const string Sender = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F";
    private static readonly DateTime Date = new DateTime(2026, 12, 8, 12, 0, 0);

    internal static void Run()
    {
        ReadAcrossStoresAndPreserveBranches();
        DoNotSubstituteAncestorForMissingReply();
        DistinguishOutlookParentAndRoot();
        HandleAmbiguousTransportIdentifier();
        RetainReadableNodesAfterFailure();
        HandleUnavailableConversationAndCancellation();
        Console.WriteLine("PASS Outlook conversation tree, direct reply references and partial reads");
    }

    private static void ReadAcrossStoresAndPreserveBranches()
    {
        var sent = new Message("same-id", "sent", "My original request") { SentOn = Date };
        var meeting = new Message("meeting", "archive", "Meeting request");
        var selected = new Message("same-id", "inbox", "Fresh reply with changed subject") { UnRead = true };
        var earlierReply = new Message("earlier", "archive", "Earlier reply");
        sent.Children.Add(meeting);
        sent.Children.Add(earlierReply);
        meeting.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { sent },
            new Row(sent, "<first@example.test>", null, "Original sender"),
            new Row(selected, "<fresh@example.test>", "<first@example.test>", "Reply sender"));

        OutlookConversationSnapshot result = Read(selected);
        Require(result.Nodes.Select(node => node.Message.Subject).SequenceEqual(
            new[] { "My original request", "Meeting request", "Fresh reply with changed subject", "Earlier reply" }),
            "The native branches should include messages from Sent and Archive and retain an intermediate meeting item.");
        Require(result.Nodes[0].ParentId == null && result.Nodes[1].ParentId == result.Nodes[0].Id &&
            result.Nodes[2].ParentId == result.Nodes[1].Id && result.Nodes[3].ParentId == result.Nodes[0].Id,
            "The native branch structure should remain intact when a mail header identifies an item in another branch.");
        Require(result.SelectedId == result.Nodes[2].Id && result.Nodes[2].IsUnread &&
            !result.Nodes[0].IsUnread && !result.IsPartial, "EntryID and StoreID together should identify the selected unread message.");
        Require(result.ReplyToId == result.Nodes[0].Id && result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "An exact header match must take priority over a different Outlook parent.");
        Require(result.Nodes[0].Message.Sender == "Original sender" && result.Nodes[0].Message.Received == Date &&
            result.Nodes[0].Message.FolderName == @"\sent\folder",
            "The sent item should keep metadata and the navigable store from the corresponding Outlook item.");
    }

    private static void DoNotSubstituteAncestorForMissingReply()
    {
        var outlookParent = new Message("older", "old", "Same subject");
        var selected = new Message("new", "inbox", "Same subject");
        outlookParent.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { outlookParent },
            new Row(outlookParent, "<older@example.test>", null, null),
            new Row(selected, "<new@example.test>", "<moved-or-deleted@example.test>", null));

        OutlookConversationSnapshot result = Read(selected);
        Require(result.Nodes.Length == 2 && result.ReplyToId == null &&
            result.ReplyToStatus == OutlookReplyToStatus.Unavailable,
            "An unavailable explicit parent must not be replaced by an Outlook ancestor with the same subject.");
    }

    private static void DistinguishOutlookParentAndRoot()
    {
        var first = new Message("first", "sent", "Start");
        var selected = new Message("second", "inbox", "Response");
        first.Children.Add(selected);
        var conversation = new Conversation(new[] { first }) { TableFailure = true };
        first.Conversation = selected.Conversation = conversation;

        OutlookConversationSnapshot reply = Read(selected);
        Require(reply.ReplyToStatus == OutlookReplyToStatus.Outlook && reply.ReplyToId == reply.Nodes[0].Id &&
            !reply.IsPartial && reply.Nodes[1].Message.Sender == "Selected sender",
            "The native parent and cached selected sender should survive an unavailable metadata table.");
        OutlookConversationSnapshot root = Read(first);
        Require(root.ReplyToStatus == OutlookReplyToStatus.None && root.ReplyToId == null,
            "A root in a complete tree has no Outlook parent.");
    }

    private static void HandleAmbiguousTransportIdentifier()
    {
        var original = new Message("first", "sent", "Original");
        var copy = new Message("copy", "archive", "Copy");
        var selected = new Message("second", "inbox", "Reply");
        var rows = new[] { new Row(original, "<shared@example.test>", null, null),
            new Row(copy, "<shared@example.test>", null, null),
            new Row(selected, "<reply@example.test>", "<shared@example.test>", null) };
        selected.Conversation = new Conversation(new[] { original, copy, selected }, rows);
        OutlookConversationSnapshot uncertain = Read(selected);
        Require(uncertain.ReplyToStatus == OutlookReplyToStatus.Unavailable && uncertain.ReplyToId == null,
            "Conflicting copies must not produce an arbitrary parent.");

        copy.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { original, copy }, rows);
        OutlookConversationSnapshot known = Read(selected);
        Require(known.ReplyToStatus == OutlookReplyToStatus.Confirmed &&
            known.ReplyToId == known.Nodes.Single(node => node.Message.EntryId == "copy").Id,
            "The Outlook parent corroborates which copy should be selected when it matches the exact header.");
    }

    private static void RetainReadableNodesAfterFailure()
    {
        var broken = new Message("broken", "sent", "Unavailable children");
        var root = new Message("root", "inbox", "Another branch");
        var selected = new Message("new", "inbox", "Fresh");
        broken.ChildrenUnavailable = true;
        root.Children.Add(selected);
        selected.Children.Add(root);
        selected.Conversation = new Conversation(new[] { broken, root, selected });

        OutlookConversationSnapshot result = Read(selected);
        Require(result.IsPartial && result.Nodes.Length == 3 && result.SelectedId == result.Nodes[2].Id,
            "A failed branch must keep other nodes, with duplicate and cyclic item identities visited once.");
        Require(result.ReplyToStatus == OutlookReplyToStatus.Outlook && result.ReplyToId == result.Nodes[1].Id,
            "A valid native parent can still be shown for the selected item in a partial tree.");

        selected.Conversation = new Conversation(new[] { broken });
        OutlookConversationSnapshot missing = Read(selected);
        Require(missing.IsPartial && missing.Nodes[1].Message.EntryId == "new" &&
            missing.SelectedId == missing.Nodes[1].Id && missing.ReplyToStatus == OutlookReplyToStatus.Unavailable,
            "The selected snapshot should remain available if Outlook omits the selected part of the tree.");
    }

    private static void HandleUnavailableConversationAndCancellation()
    {
        var selected = new Message("selected", "inbox", "Selected");
        Require(Read(selected) == null, "Outlook may not expose a conversation for an item.");
        selected.Unsupported = true;
        Require(Read(selected) == null, "An unsupported store should behave like no conversation.");
        selected.Unsupported = false;
        selected.Conversation = new Conversation(new Message[0]);
        Require(Read(selected) == null, "An empty Outlook collection should behave like no conversation.");

        selected.Conversation = new Conversation(new[] { selected });
        using (var cancellation = new CancellationTokenSource())
        {
            selected.Conversation.OnGetChildren = cancellation.Cancel;
            try
            {
                Read(selected, cancellation.Token);
                throw new InvalidOperationException("Closing a request must cancel an in-progress tree walk.");
            }
            catch (OperationCanceledException)
            {
                Require(cancellation.IsCancellationRequested, "Cancellation should be observed inside the Outlook walk.");
            }
        }
    }

    private static OutlookConversationSnapshot Read(Message message, CancellationToken token = default(CancellationToken))
    {
        return OutlookReader.ReadItemConversation(message, new MailPreview
        {
            EntryId = message.EntryID,
            StoreId = message.Parent.StoreID,
            Sender = "Selected sender"
        }, token);
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    public sealed class Message
    {
        public readonly List<Message> Children = new List<Message>();
        public readonly string EntryID;
        public readonly Folder Parent;
        public readonly string Subject;
        public DateTime SentOn = new DateTime(4501, 1, 1);
        public readonly DateTime ReceivedTime = Date;
        public bool UnRead;
        public bool Unsupported;
        public bool ChildrenUnavailable;
        public Conversation Conversation;

        public Message(string entryId, string storeId, string subject)
        {
            EntryID = entryId;
            Parent = new Folder(storeId);
            Subject = subject;
        }

        public Conversation GetConversation()
        {
            if (Unsupported)
                throw new COMException("The store has no conversations.", MapiNoSupport);
            return Conversation;
        }
    }

    public sealed class Folder
    {
        public readonly string StoreID;
        public string FolderPath { get { return @"\" + StoreID + @"\folder"; } }

        public Folder(string storeId) { StoreID = storeId; }
    }

    public sealed class Conversation
    {
        private readonly Message[] roots;
        private readonly Row[] rows;
        public bool TableFailure;
        public Action OnGetChildren;

        public Conversation(Message[] roots, params Row[] rows)
        {
            this.roots = roots;
            this.rows = rows;
        }

        public Collection GetRootItems() { return new Collection(roots); }

        public Collection GetChildren(object item)
        {
            if (OnGetChildren != null)
                OnGetChildren();
            var message = (Message)item;
            if (message.ChildrenUnavailable)
                throw new COMException("The item moved while Outlook traversed its children.", MapiNotFound);
            return new Collection(message.Children);
        }

        public Table GetTable()
        {
            if (TableFailure)
                throw new COMException("The conversation table is unavailable.", MapiNoSupport);
            return new Table(rows);
        }
    }

    public sealed class Collection
    {
        private readonly IList<Message> messages;
        public int Count { get { return messages.Count; } }
        public Message this[int index] { get { return messages[index]; } }

        public Collection(IList<Message> messages) { this.messages = messages; }
    }

    public sealed class Table
    {
        private readonly Row[] rows;
        private int index;
        public readonly Columns Columns = new Columns();
        public bool EndOfTable { get { return index == rows.Length; } }

        public Table(Row[] rows) { this.rows = rows; }

        public Row GetNextRow() { return rows[index++]; }
    }

    public sealed class Columns
    {
        public object Add(string name) { return null; }
    }

    public sealed class Row
    {
        private readonly string storeId;
        private readonly Dictionary<string, string> values;

        public Row(Message message, string messageId, string replyId, string sender)
        {
            storeId = message.Parent.StoreID;
            values = new Dictionary<string, string>
            {
                { "EntryID", message.EntryID },
                { InternetId, messageId },
                { ReplyTo, replyId },
                { Sender, sender }
            };
        }

        public string BinaryToString(string name)
        {
            Require(name == StoreColumn, "Only Outlook's store ID should be read as binary table data.");
            return storeId;
        }

        public string this[string name]
        {
            get
            {
                string value;
                return values.TryGetValue(name, out value) ? value : null;
            }
        }
    }
}
