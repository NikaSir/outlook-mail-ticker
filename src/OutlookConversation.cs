using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.CSharp.RuntimeBinder;

namespace OutlookMailTicker
{
    internal enum OutlookReplyToStatus { None, Confirmed, Outlook, Unavailable }

    internal sealed class OutlookConversationNode
    {
        internal readonly int Id;
        internal readonly int? ParentId;
        internal readonly MailPreview Message;
        internal readonly bool IsUnread;

        internal OutlookConversationNode(int id, int? parentId, MailPreview message, bool isUnread)
        {
            Id = id;
            ParentId = parentId;
            Message = message;
            IsUnread = isUnread;
        }
    }

    internal sealed class OutlookConversationSnapshot
    {
        internal readonly OutlookConversationNode[] Nodes;
        internal readonly int? SelectedId;
        internal readonly int? ReplyToId;
        internal readonly OutlookReplyToStatus ReplyToStatus;
        internal readonly bool IsPartial;

        internal OutlookConversationSnapshot(OutlookConversationNode[] nodes, int? selectedId, int? replyToId,
            OutlookReplyToStatus replyToStatus, bool isPartial)
        {
            Nodes = nodes;
            SelectedId = selectedId;
            ReplyToId = replyToId;
            ReplyToStatus = replyToStatus;
            IsPartial = isPartial;
        }
    }

    internal sealed partial class OutlookReader
    {
        private const int NoConversationSupport = unchecked((int)0x80040102);
        private const int MethodNotImplemented = unchecked((int)0x80004001);
        private const string ConversationStoreColumn = "https://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
        private const string ReplyToColumn = "http://schemas.microsoft.com/mapi/proptag/0x1042001F";
        private const string ReplyToAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x1042001E";

        internal OutlookConversationSnapshot ReadConversation(MailPreview selected, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            OutlookConversationSnapshot result = null;
            WithItem(selected, (application, item) => result = ReadItemConversation(item, selected, token));
            return result;
        }

        internal static OutlookConversationSnapshot ReadItemConversation(object item, MailPreview selected,
            CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            object conversation = null;
            try
            {
                conversation = ((dynamic)item).GetConversation();
                if (conversation == null)
                    return null;
                return new ConversationRead(conversation, selected, token).Read();
            }
            catch (COMException error)
            {
                if (conversation == null &&
                    (error.ErrorCode == NoConversationSupport || error.ErrorCode == MethodNotImplemented))
                    return null;
                throw;
            }
            finally
            {
                Release(conversation);
            }
        }

        private sealed class ConversationRead
        {
            private readonly object conversation;
            private readonly MailPreview selected;
            private readonly Tuple<string, string> selectedKey;
            private readonly CancellationToken token;
            private readonly List<OutlookConversationNode> nodes = new List<OutlookConversationNode>();
            private readonly HashSet<Tuple<string, string>> visited = new HashSet<Tuple<string, string>>();
            private readonly Dictionary<Tuple<string, string>, ConversationMetadata> metadata =
                new Dictionary<Tuple<string, string>, ConversationMetadata>();
            private OutlookConversationNode selectedNode;
            private bool partial;

            internal ConversationRead(object conversation, MailPreview selected, CancellationToken token)
            {
                this.conversation = conversation;
                this.selected = selected;
                selectedKey = OutlookReadResult.Key(selected.StoreId, selected.EntryId);
                this.token = token;
            }

            internal OutlookConversationSnapshot Read()
            {
                ReadMetadata();
                ReadForest();
                token.ThrowIfCancellationRequested();
                if (nodes.Count == 0 && !partial)
                    return null;
                if (selectedNode == null)
                {
                    // Outlook can lose a node between loading the collection and walking it.
                    partial = true;
                    selectedNode = new OutlookConversationNode(nodes.Count, null, selected, true);
                    nodes.Add(selectedNode);
                }

                int? replyToId;
                OutlookReplyToStatus replyStatus = FindReplyTo(out replyToId);
                return new OutlookConversationSnapshot(nodes.ToArray(), selectedNode.Id, replyToId, replyStatus, partial);
            }

            private void ReadMetadata()
            {
                // Use the conversation table for sender and transport headers. Reading
                // MailItem.SenderName or MailItem.PropertyAccessor can prompt in Outlook.
                token.ThrowIfCancellationRequested();
                object table = null;
                object columns = null;
                try
                {
                    table = ((dynamic)conversation).GetTable();
                    if (table == null)
                        return;
                    columns = ((dynamic)table).Columns;
                    if (!TryAddColumn(columns, ConversationStoreColumn))
                        return;
                    string messageId = AddTextColumn(columns, InternetMessageIdColumn, InternetMessageIdAnsiColumn);
                    string replyTo = AddTextColumn(columns, ReplyToColumn, ReplyToAnsiColumn);
                    string sender = AddTextColumn(columns, SenderNameColumn, SenderNameAnsiColumn);
                    string from = AddTextColumn(columns, FromNameColumn, FromNameAnsiColumn);
                    while (!((dynamic)table).EndOfTable)
                    {
                        token.ThrowIfCancellationRequested();
                        object row = ((dynamic)table).GetNextRow();
                        if (row == null)
                            break;
                        try
                        {
                            string storeId = ReadConversationValue<string>(() => ((dynamic)row).BinaryToString(ConversationStoreColumn));
                            string entryId = ReadConversationText(row, "EntryID");
                            if (string.IsNullOrEmpty(storeId) || string.IsNullOrEmpty(entryId))
                                continue;
                            metadata[OutlookReadResult.Key(storeId, entryId)] = new ConversationMetadata(
                                NormalizeInternetMessageId(ReadConversationText(row, messageId)),
                                ReadConversationText(row, replyTo),
                                NormalizeDisplayName(ReadConversationText(row, sender)) ??
                                    NormalizeDisplayName(ReadConversationText(row, from)));
                        }
                        finally
                        {
                            Release(row);
                        }
                    }
                }
                catch (COMException)
                {
                    // The native hierarchy and direct item properties remain usable.
                }
                finally
                {
                    Release(columns);
                    Release(table);
                }
            }

            private void ReadForest()
            {
                // An explicit stack keeps the walk bounded by the Outlook tree rather
                // than the process call stack, even for long reply chains.
                var pending = new Stack<ConversationFrame>();
                try
                {
                    AddFrame(pending, null, () => ((dynamic)conversation).GetRootItems());
                    while (pending.Count != 0)
                    {
                        token.ThrowIfCancellationRequested();
                        ConversationFrame frame = pending.Peek();
                        if (frame.NextIndex >= frame.Count)
                        {
                            Release(pending.Pop().Items);
                            continue;
                        }
                        ReadNext(pending, frame);
                    }
                }
                finally
                {
                    while (pending.Count != 0)
                        Release(pending.Pop().Items);
                }
            }

            private void ReadNext(Stack<ConversationFrame> pending, ConversationFrame frame)
            {
                object item = null;
                try
                {
                    // Outlook.SimpleItems uses zero-based indexes.
                    item = ((dynamic)frame.Items)[frame.NextIndex++];
                    MailPreview message = ReadNodeMessage(item);
                    if (message == null)
                    {
                        partial = true;
                        return;
                    }
                    Tuple<string, string> key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                    if (!visited.Add(key))
                        return;
                    bool isSelected = key.Equals(selectedKey);
                    bool unread = ReadConversationValue<bool?>(() => ((dynamic)item).UnRead) ?? isSelected;
                    var node = new OutlookConversationNode(nodes.Count, frame.ParentId, message, unread);
                    nodes.Add(node);
                    if (isSelected)
                        selectedNode = node;
                    AddFrame(pending, node.Id, () => ((dynamic)conversation).GetChildren(item));
                }
                catch (COMException)
                {
                    partial = true;
                }
                finally
                {
                    Release(item);
                }
            }

            private void AddFrame(Stack<ConversationFrame> pending, int? parentId, Func<object> read)
            {
                token.ThrowIfCancellationRequested();
                object items = null;
                try
                {
                    items = read();
                    if (items == null)
                    {
                        partial = true;
                        return;
                    }
                    int count = ((dynamic)items).Count;
                    if (count > 0)
                    {
                        pending.Push(new ConversationFrame(items, count, parentId));
                        items = null;
                    }
                }
                catch (COMException)
                {
                    partial = true;
                }
                finally
                {
                    Release(items);
                }
            }

            private MailPreview ReadNodeMessage(object item)
            {
                if (item == null)
                    return null;
                object folder = null;
                try
                {
                    string entryId = ((dynamic)item).EntryID;
                    folder = ((dynamic)item).Parent;
                    string storeId = folder == null ? null : ((dynamic)folder).StoreID;
                    if (string.IsNullOrEmpty(entryId) || string.IsNullOrEmpty(storeId))
                        return null;

                    Tuple<string, string> key = OutlookReadResult.Key(storeId, entryId);
                    ConversationMetadata details;
                    metadata.TryGetValue(key, out details);
                    MailPreview fallback = key.Equals(selectedKey) ? selected : null;
                    DateTime? date = ReadConversationDate(() => ((dynamic)item).SentOn) ??
                        ReadConversationDate(() => ((dynamic)item).ReceivedTime) ??
                        ReadConversationDate(() => ((dynamic)item).CreationTime);
                    return new MailPreview
                    {
                        EntryId = entryId,
                        StoreId = storeId,
                        Subject = ReadConversationValue<string>(() => ((dynamic)item).Subject) ??
                            (fallback == null ? "" : fallback.Subject),
                        Sender = details != null && details.Sender != null ? details.Sender :
                            (fallback == null ? "" : fallback.Sender),
                        InternetMessageId = details != null && details.MessageId != null ? details.MessageId :
                            (fallback == null ? null : fallback.InternetMessageId),
                        FolderName = ReadFolderName(folder),
                        Received = date ?? (fallback == null ? DateTime.MinValue : fallback.Received),
                        Importance = ReadImportance(ReadConversationValue<object>(() => ((dynamic)item).Importance),
                            fallback == null ? TickerImportance.Normal : fallback.Importance)
                    };
                }
                finally
                {
                    Release(folder);
                }
            }

            private OutlookReplyToStatus FindReplyTo(out int? replyToId)
            {
                replyToId = null;
                ConversationMetadata details;
                if (metadata.TryGetValue(selectedKey, out details) && !string.IsNullOrWhiteSpace(details.ReplyTo))
                {
                    string replyTo = NormalizeInternetMessageId(details.ReplyTo.Trim());
                    if (replyTo == null)
                        return OutlookReplyToStatus.Unavailable;

                    OutlookConversationNode match = null;
                    bool ambiguous = false;
                    foreach (OutlookConversationNode node in nodes)
                    {
                        if (node.Id == selectedNode.Id || node.Message.InternetMessageId != replyTo)
                            continue;
                        if (node.Id == selectedNode.ParentId)
                        {
                            replyToId = node.Id;
                            return OutlookReplyToStatus.Confirmed;
                        }
                        if (match != null)
                            ambiguous = true;
                        match = node;
                    }
                    if (match != null && !ambiguous)
                    {
                        replyToId = match.Id;
                        return OutlookReplyToStatus.Confirmed;
                    }
                    return OutlookReplyToStatus.Unavailable;
                }
                replyToId = selectedNode.ParentId;
                if (replyToId.HasValue)
                    return OutlookReplyToStatus.Outlook;
                return partial ? OutlookReplyToStatus.Unavailable : OutlookReplyToStatus.None;
            }

            private static string ReadConversationText(object row, string column)
            {
                return column == null ? null : ReadOptionalValue(row, column) as string;
            }

            private static DateTime? ReadConversationDate(Func<object> read)
            {
                DateTime? value = ReadConversationValue<DateTime?>(read);
                // Outlook returns a date in 4501 for missing mail timestamps.
                return value.HasValue && value.Value.Year < 4501 && value.Value != DateTime.MinValue ? value : null;
            }

            private static T ReadConversationValue<T>(Func<object> read)
            {
                try
                {
                    object value = read();
                    return value is T ? (T)value : default(T);
                }
                catch (COMException)
                {
                    return default(T);
                }
                catch (RuntimeBinderException)
                {
                    // Conversation nodes can also be meeting requests and posts.
                    return default(T);
                }
            }
        }

        private sealed class ConversationFrame
        {
            internal readonly object Items;
            internal readonly int Count;
            internal readonly int? ParentId;
            internal int NextIndex;

            internal ConversationFrame(object items, int count, int? parentId)
            {
                Items = items;
                Count = count;
                ParentId = parentId;
            }
        }

        private sealed class ConversationMetadata
        {
            internal readonly string MessageId;
            internal readonly string ReplyTo;
            internal readonly string Sender;

            internal ConversationMetadata(string messageId, string replyTo, string sender)
            {
                MessageId = messageId;
                ReplyTo = replyTo;
                Sender = sender;
            }
        }
    }
}
