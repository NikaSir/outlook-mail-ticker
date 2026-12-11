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
    private const int InvalidArgument = unchecked((int)0x80070057);
    private const string StoreColumn = "https://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
    private const string StoreColumnHttp = "http://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
    private const string InternetId = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";
    private const string ReplyTo = "http://schemas.microsoft.com/mapi/proptag/0x1042001F";
    private const string ReplyToAnsi = "http://schemas.microsoft.com/mapi/proptag/0x1042001E";
    private const string Sender = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F";
    private static readonly DateTime Date = new DateTime(2026, 12, 8, 12, 0, 0);

    internal static void Run()
    {
        ReadAcrossStoresAndPreserveBranches();
        DoNotSubstituteAncestorForMissingReply();
        DistinguishOutlookParentAndRoot();
        HandleAmbiguousTransportIdentifier();
        RetainReadableNodesAfterFailure();
        ReadConversationWhenAnOptionalColumnRejectsAProperty();
        ContinueAfterRejectedNativeNodes();
        RecoverRejectedRootsFromConversationRows();
        RetrySelectedItemLookupWithoutStore();
        RejectAnUnrelatedSelectedItemAfterRetry();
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
        broken.ChildrenFailure = new COMException("The item moved while Outlook traversed its children.", MapiNotFound);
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

    private static void ReadConversationWhenAnOptionalColumnRejectsAProperty()
    {
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Reply with another subject");
        original.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { original },
            new Row(original, "<original@example.test>", null, "Original sender"),
            new Row(selected, "<reply@example.test>", "<original@example.test>", "Reply sender"));
        selected.Conversation.ColumnSet.OnAdd = name =>
        {
            if (name == ReplyTo)
                throw RejectedArgument();
        };

        OutlookConversationSnapshot result = Read(selected);
        Require(selected.Conversation.ColumnSet.Added.Contains(ReplyToAnsi) && result.Nodes.Length == 2 &&
            result.ReplyToId == result.Nodes[0].Id && result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "An Outlook rejection mapped to ArgumentException should allow the ANSI field and keep the native tree.");

        selected.Conversation.ColumnSet.OnAdd = name =>
        {
            if (name == ReplyTo || name == ReplyToAnsi)
                throw RejectedArgument();
        };
        result = Read(selected);
        Require(result.Nodes.Length == 2 && result.ReplyToId == result.Nodes[0].Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Outlook,
            "When neither optional header field is accepted, keep the Outlook parent without claiming a confirmed reply.");
    }

    private static void ContinueAfterRejectedNativeNodes()
    {
        var unreadable = new Message("unreadable", "archive", "Unavailable item");
        var broken = new Message("broken", "sent", "Unavailable children");
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Fresh reply");
        original.Children.Add(selected);
        broken.ChildrenFailure = RejectedArgument();
        selected.Conversation = new Conversation(new[] { unreadable, broken, original }) { RejectedRootIndex = 0 };

        OutlookConversationSnapshot result = Read(selected);
        Require(result.IsPartial && result.Nodes.Select(node => node.Message.EntryId)
            .SequenceEqual(new[] { "broken", "original", "reply" }) && result.SelectedId == result.Nodes[2].Id &&
            result.ReplyToId == result.Nodes[1].Id && result.ReplyToStatus == OutlookReplyToStatus.Outlook,
            "Mapped argument errors for an Outlook item index or child list should not discard a healthy branch.");
    }

    private static void RecoverRejectedRootsFromConversationRows()
    {
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Fresh reply");
        var forwarded = new Message("forwarded", "archive", "FW: Original request") { ConversationParent = original };
        var inaccessible = new Message("inaccessible", "archive", "Same subject");
        selected.Conversation = new Conversation(new Message[0],
            new Row(original, "<original@example.test>", null, "Original sender"),
            new Row(inaccessible, "<inaccessible@example.test>", null, null),
            new Row(forwarded, "<forwarded@example.test>", null, "Sender"),
            new Row(selected, "<reply@example.test>", "<original@example.test>", "Author")) { RootFailure = RejectedArgument() };

        OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(selected, Preview(selected),
            CancellationToken.None, (entryId, storeId) =>
            {
                if (entryId == original.EntryID && storeId == original.Parent.StoreID)
                    return original;
                if (entryId == forwarded.EntryID && storeId == forwarded.Parent.StoreID)
                    return forwarded;
                if (entryId == selected.EntryID && storeId == selected.Parent.StoreID)
                    return selected;
                throw RejectedArgument();
            });
        OutlookConversationNode parent = result.Nodes.Single(node => node.Message.EntryId == original.EntryID);
        OutlookConversationNode reply = result.Nodes.Single(node => node.Id == result.SelectedId);
        OutlookConversationNode forward = result.Nodes.Single(node => node.Message.EntryId == forwarded.EntryID);
        Require(result.IsPartial && result.Nodes.Length == 3 && reply.Message.EntryId == selected.EntryID &&
            reply.ParentId == parent.Id && reply.ParentFromHeader && result.ReplyToId == parent.Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "Rejected native roots should recover only exact table items and connect the confirmed header parent.");
        Require(forward.ParentId == parent.Id && !forward.ParentFromHeader,
            "A recovered forward without In-Reply-To should use the parent identity returned by Outlook.");
    }

    private static void RetrySelectedItemLookupWithoutStore()
    {
        var selected = new Message("canonical", "inbox", "Fresh reply");
        selected.Conversation = new Conversation(new[] { selected });
        MailPreview preview = Preview(selected);
        preview.EntryId = "original-id";
        foreach (var failure in new[] { RejectedArgument(), new COMException("Missing item.", MapiNotFound) })
        {
            var session = new Session(
                (entryId, storeId) => ReferenceEquals(storeId, Type.Missing) ? selected : ThrowLookup(failure),
                (first, second) => (first == preview.EntryId && second == selected.EntryID) ||
                    (second == preview.EntryId && first == selected.EntryID));

            OutlookConversationSnapshot result = OutlookReader.ReadConversationFromSession(session, preview, CancellationToken.None);
            Require(session.Requests.Count == 2 && session.Requests.All(request => request.Item1 == preview.EntryId) &&
                Equals(session.Requests[0].Item2, preview.StoreId) && ReferenceEquals(session.Requests[1].Item2, Type.Missing),
                "Retry the very same entry via Outlook's default lookup only after the explicit StoreID lookup fails.");
            Require(result.Nodes.Length == 1 && result.Nodes[0].Id == result.SelectedId &&
                result.Nodes[0].Message.EntryId == selected.EntryID && result.Nodes[0].Message.Sender == preview.Sender,
                "An Outlook-confirmed alternate EntryID should select the canonical item and retain its cached metadata.");
        }
    }

    private static void RejectAnUnrelatedSelectedItemAfterRetry()
    {
        var selected = new Message("reported-id", "inbox", "Same subject");
        var foreignStore = new Message(selected.EntryID, "other-store", "Same subject");
        var otherItem = new Message("different-entry", selected.Parent.StoreID, "Same subject");
        foreach (var unrelated in new[] { foreignStore, otherItem })
        {
            var failure = RejectedArgument();
            var session = new Session(
                (entryId, storeId) => ReferenceEquals(storeId, Type.Missing) ? unrelated : ThrowLookup(failure),
                (first, second) => false);

            Exception lookupError = null;
            try
            {
                OutlookReader.ReadConversationFromSession(session, Preview(selected), CancellationToken.None);
            }
            catch (Exception error)
            {
                lookupError = error;
            }
            Require(session.Requests.Count == 2 && lookupError is OutlookConversationLoadException &&
                lookupError.InnerException != null && lookupError.InnerException.HResult == InvalidArgument &&
                unrelated.ConversationReads == 0,
                "Reject an unrelated fallback item and retain the original Outlook stage failure and HRESULT.");
        }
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
        return OutlookReader.ReadItemConversation(message, Preview(message), token);
    }

    private static MailPreview Preview(Message message)
    {
        return new MailPreview
        {
            EntryId = message.EntryID,
            StoreId = message.Parent.StoreID,
            Sender = "Selected sender"
        };
    }

    private static Exception RejectedArgument()
    {
        Exception error = Marshal.GetExceptionForHR(InvalidArgument, new IntPtr(-1));
        Require(error is ArgumentException && error.HResult == InvalidArgument,
            "The runtime must map the Outlook HRESULT to ArgumentException, as real COM interop does.");
        return error;
    }

    private static Message ThrowLookup(Exception error) { throw error; }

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
        public Exception ChildrenFailure;
        public Conversation Conversation;
        public Message ConversationParent;
        public int ConversationReads;

        public Message(string entryId, string storeId, string subject)
        {
            EntryID = entryId;
            Parent = new Folder(storeId);
            Subject = subject;
        }

        public Conversation GetConversation()
        {
            ConversationReads++;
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
        public readonly Columns ColumnSet = new Columns();
        public Exception RootFailure;
        public int RejectedRootIndex = -1;

        public Conversation(Message[] roots, params Row[] rows)
        {
            this.roots = roots;
            this.rows = rows;
        }

        public Collection GetRootItems()
        {
            if (RootFailure != null)
                throw RootFailure;
            return new Collection(roots, RejectedRootIndex);
        }

        public Collection GetChildren(object item)
        {
            if (OnGetChildren != null)
                OnGetChildren();
            var message = (Message)item;
            if (message.ChildrenFailure != null)
                throw message.ChildrenFailure;
            return new Collection(message.Children);
        }

        public object GetParent(object item) { return ((Message)item).ConversationParent; }

        public Table GetTable()
        {
            if (TableFailure)
                throw new COMException("The conversation table is unavailable.", MapiNoSupport);
            return new Table(rows, ColumnSet);
        }
    }

    public sealed class Session
    {
        private readonly Func<string, object, Message> openItem;
        private readonly Func<string, string, bool> compareItems;
        public readonly List<Tuple<string, object>> Requests = new List<Tuple<string, object>>();

        public Session(Func<string, object, Message> openItem, Func<string, string, bool> compareItems)
        {
            this.openItem = openItem;
            this.compareItems = compareItems;
        }

        public object GetItemFromID(string entryId, object storeId)
        {
            Requests.Add(Tuple.Create(entryId, storeId));
            return openItem(entryId, storeId);
        }

        public bool CompareEntryIDs(string first, string second) { return compareItems(first, second); }
    }

    public sealed class Collection
    {
        private readonly IList<Message> messages;
        private readonly int rejectedIndex;
        public int Count { get { return messages.Count; } }
        public Message this[int index]
        {
            get
            {
                if (index == rejectedIndex)
                    throw RejectedArgument();
                return messages[index];
            }
        }

        public Collection(IList<Message> messages, int rejectedIndex = -1)
        {
            this.messages = messages;
            this.rejectedIndex = rejectedIndex;
        }
    }

    public sealed class Table
    {
        private readonly Row[] rows;
        private int index;
        public readonly Columns Columns;
        public bool EndOfTable { get { return index == rows.Length; } }

        public Table(Row[] rows, Columns columns)
        {
            this.rows = rows;
            Columns = columns;
        }

        public Row GetNextRow() { return rows[index++]; }
    }

    public sealed class Columns
    {
        public readonly List<string> Added = new List<string>();
        public Action<string> OnAdd;

        public object Add(string name)
        {
            if (OnAdd != null)
                OnAdd(name);
            Added.Add(name);
            return null;
        }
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
                { ReplyToAnsi, replyId },
                { Sender, sender }
            };
        }

        public string BinaryToString(string name)
        {
            Require(name == StoreColumn || name == StoreColumnHttp,
                "Only Outlook's store ID should be read as binary table data.");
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
