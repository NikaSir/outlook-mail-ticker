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
        internal readonly bool ParentFromHeader;

        internal OutlookConversationNode(int id, int? parentId, MailPreview message, bool isUnread,
            bool parentFromHeader = false)
        {
            Id = id;
            ParentId = parentId;
            Message = message;
            IsUnread = isUnread;
            ParentFromHeader = parentFromHeader;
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

    internal sealed class OutlookConversationLoadException : Exception
    {
        internal OutlookConversationLoadException(string message, Exception innerException)
            : base(message, innerException)
        {
        }
    }

    internal sealed partial class OutlookReader
    {
        private const int NoConversationSupport = unchecked((int)0x80040102);
        private const int MethodNotImplemented = unchecked((int)0x80004001);
        private const int OutlookInvalidArgument = unchecked((int)0x80070057);
        private const int OutlookItemNotFound = unchecked((int)0x8004010F);
        private const string ConversationStoreColumn = "https://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
        private const string ReplyToColumn = "http://schemas.microsoft.com/mapi/proptag/0x1042001F";
        private const string ReplyToAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x1042001E";

        internal OutlookConversationSnapshot ReadConversation(MailPreview selected, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            object application = RequireRunningApplication();
            object session = null;
            try
            {
                session = ((dynamic)application).GetNamespace("MAPI");
                return ReadConversationFromSession(session, selected, token);
            }
            finally
            {
                Release(session);
                Release(application);
            }
        }

        internal static OutlookConversationSnapshot ReadConversationFromSession(object session, MailPreview selected,
            CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            object item = null;
            try
            {
                try
                {
                    item = ResolveOutlookItem(session, selected.EntryId, selected.StoreId);
                }
                catch (Exception error)
                {
                    if (!(error is COMException) && !(error is UnauthorizedAccessException) &&
                        !IsRejectedOutlookArgument(error))
                        throw;
                    throw new OutlookConversationLoadException("Outlook не открыл выбранное письмо", error);
                }
                if (item == null)
                    throw new OutlookConversationLoadException("Outlook не нашёл выбранное письмо",
                        new COMException("Outlook item not found.", OutlookItemNotFound));

                var canonical = selected.WithIdentity(ReadItemEntryId(item) ?? selected.EntryId,
                    ReadItemStoreId(item) ?? selected.StoreId);
                return ReadItemConversation(item, canonical, token,
                    (entryId, storeId) => ResolveOutlookItem(session, entryId, storeId));
            }
            finally
            {
                Release(item);
            }
        }

        internal static OutlookConversationSnapshot ReadItemConversation(object item, MailPreview selected,
            CancellationToken token, Func<string, string, object> openItem = null)
        {
            token.ThrowIfCancellationRequested();
            object conversation = null;
            try
            {
                try
                {
                    conversation = ((dynamic)item).GetConversation();
                }
                catch (Exception error)
                {
                    if ((error is COMException && error.HResult == NoConversationSupport) ||
                        ((error is COMException || error is NotImplementedException) && error.HResult == MethodNotImplemented))
                        return null;
                    if (!(error is COMException) && !(error is UnauthorizedAccessException) &&
                        !IsRejectedOutlookArgument(error))
                        throw;
                    throw new OutlookConversationLoadException("Outlook не предоставил переписку для выбранного письма", error);
                }
                if (conversation == null)
                    return null;
                return new ConversationRead(conversation, selected, token, openItem).Read();
            }
            finally
            {
                Release(conversation);
            }
        }

        private static bool IsRejectedOutlookArgument(Exception error)
        {
            // CLR COM interop maps E_INVALIDARG to ArgumentException on some calls.
            return (error is COMException || error is ArgumentException) && error.HResult == OutlookInvalidArgument;
        }

        private static bool CanRetryOutlookLookup(Exception error)
        {
            return IsRejectedOutlookArgument(error) || (error is COMException && error.HResult == OutlookItemNotFound);
        }

        private static object ResolveOutlookItem(object session, string entryId, string storeId)
        {
            if (string.IsNullOrEmpty(storeId))
                return ((dynamic)session).GetItemFromID(entryId, Type.Missing);

            Exception firstFailure = null;
            try
            {
                object direct = ((dynamic)session).GetItemFromID(entryId, storeId);
                if (direct != null)
                    return direct;
            }
            catch (Exception error)
            {
                if (!CanRetryOutlookLookup(error))
                    throw;
                firstFailure = error;
            }

            // Some Exchange stores reject the StoreID argument. The alternate lookup can
            // use the default store, so accept only the same item in the requested store.
            object alternate = null;
            try
            {
                alternate = ((dynamic)session).GetItemFromID(entryId, Type.Missing);
                if (alternate != null && CompareOutlookIds(session, storeId, ReadItemStoreId(alternate)) &&
                    CompareOutlookIds(session, entryId, ReadItemEntryId(alternate)))
                {
                    object item = alternate;
                    alternate = null;
                    return item;
                }
            }
            catch (Exception error)
            {
                if (!CanRetryOutlookLookup(error) || firstFailure == null)
                    throw;
            }
            finally
            {
                Release(alternate);
            }

            if (firstFailure != null)
                throw firstFailure;
            return null;
        }

        private static string ReadItemEntryId(object item)
        {
            return ConversationRead.ReadConversationValue<string>(() => ((dynamic)item).EntryID);
        }

        private static string ReadItemStoreId(object item)
        {
            object folder = null;
            try
            {
                folder = ConversationRead.ReadConversationValue<object>(() => ((dynamic)item).Parent);
                return folder == null ? null : ConversationRead.ReadConversationValue<string>(() => ((dynamic)folder).StoreID);
            }
            finally
            {
                Release(folder);
            }
        }

        private static bool CompareOutlookIds(object session, string first, string second)
        {
            return !string.IsNullOrEmpty(first) && !string.IsNullOrEmpty(second) &&
                (string.Equals(first, second, StringComparison.OrdinalIgnoreCase) ||
                    ConversationRead.ReadConversationValue<bool>(() => ((dynamic)session).CompareEntryIDs(first, second)));
        }

        private sealed class ConversationRead
        {
            private readonly object conversation;
            private readonly MailPreview selected;
            private readonly Tuple<string, string> selectedKey;
            private readonly CancellationToken token;
            private readonly Func<string, string, object> openItem;
            private readonly List<OutlookConversationNode> nodes = new List<OutlookConversationNode>();
            private readonly Dictionary<Tuple<string, string>, int> nodeIds =
                new Dictionary<Tuple<string, string>, int>();
            private readonly Dictionary<Tuple<string, string>, ConversationMetadata> metadata =
                new Dictionary<Tuple<string, string>, ConversationMetadata>();
            private readonly List<ConversationMetadata> tableEntries = new List<ConversationMetadata>();
            private OutlookConversationNode selectedNode;
            private bool partial;

            internal ConversationRead(object conversation, MailPreview selected, CancellationToken token,
                Func<string, string, object> openItem = null)
            {
                this.conversation = conversation;
                this.selected = selected;
                selectedKey = OutlookReadResult.Key(selected.StoreId, selected.EntryId);
                this.token = token;
                this.openItem = openItem;
            }

            internal OutlookConversationSnapshot Read()
            {
                ReadMetadata();
                ReadForest();
                token.ThrowIfCancellationRequested();
                if (nodes.Count == 0 && tableEntries.Count == 0 && !partial)
                    return null;
                // Outlook can omit a known item when a collection is refreshed during the read.
                partial |= selectedNode == null;
                int firstRecovered = nodes.Count;
                if (partial || tableEntries.Count > nodes.Count)
                {
                    if (openItem == null)
                        partial = true;
                    else
                        ReadMissingTableEntries();
                }
                if (selectedNode == null)
                {
                    selectedNode = new OutlookConversationNode(nodes.Count, null, selected, true);
                    nodes.Add(selectedNode);
                }
                LinkRecoveredNodes(firstRecovered);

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
                    string storeColumn = ConversationStoreColumn;
                    if (!TryAddColumn(columns, storeColumn))
                    {
                        storeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
                        if (!TryAddColumn(columns, storeColumn))
                            return;
                    }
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
                            string storeId = ReadConversationValue<string>(() => ((dynamic)row).BinaryToString(storeColumn));
                            string entryId = ReadConversationText(row, "EntryID");
                            if (string.IsNullOrEmpty(storeId) || string.IsNullOrEmpty(entryId))
                                continue;
                            var key = OutlookReadResult.Key(storeId, entryId);
                            var details = new ConversationMetadata(entryId, storeId,
                                NormalizeInternetMessageId(ReadConversationText(row, messageId)),
                                ReadConversationText(row, replyTo),
                                NormalizeDisplayName(ReadConversationText(row, sender)) ??
                                    NormalizeDisplayName(ReadConversationText(row, from)));
                            if (!metadata.ContainsKey(key))
                                tableEntries.Add(details);
                            metadata[key] = details;
                        }
                        finally
                        {
                            Release(row);
                        }
                    }
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error))
                        throw;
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
                    OutlookConversationNode node = AddNode(item, message, frame.ParentId);
                    if (node != null)
                        AddFrame(pending, node.Id, () => ((dynamic)conversation).GetChildren(item));
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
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
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    partial = true;
                }
                finally
                {
                    Release(items);
                }
            }

            private OutlookConversationNode AddNode(object item, MailPreview message, int? parentId)
            {
                var key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                if (nodeIds.ContainsKey(key))
                    return null;
                bool isSelected = key.Equals(selectedKey);
                bool unread = ReadConversationValue<bool?>(() => ((dynamic)item).UnRead) ?? isSelected;
                var node = new OutlookConversationNode(nodes.Count, parentId, message, unread);
                nodeIds.Add(key, node.Id);
                nodes.Add(node);
                if (isSelected)
                    selectedNode = node;
                return node;
            }

            private void ReadMissingTableEntries()
            {
                foreach (ConversationMetadata details in tableEntries)
                {
                    token.ThrowIfCancellationRequested();
                    if (nodeIds.ContainsKey(OutlookReadResult.Key(details.StoreId, details.EntryId)))
                        continue;

                    object item = null;
                    try
                    {
                        item = openItem(details.EntryId, details.StoreId);
                        MailPreview message = ReadNodeMessage(item, details);
                        if (message == null)
                        {
                            partial = true;
                            continue;
                        }

                        // The resolver can return a long-term ID for the same row identity.
                        var key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                        if (!metadata.ContainsKey(key))
                            metadata.Add(key, details);
                        if (!nodeIds.ContainsKey(key))
                        {
                            AddNode(item, message, ReadKnownParent(item));
                            partial = true;
                        }
                    }
                    catch (Exception error)
                    {
                        if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                            throw;
                        // An individual unavailable row does not discard other conversation members.
                        partial = true;
                    }
                    finally
                    {
                        Release(item);
                    }
                }
            }

            private int? ReadKnownParent(object item)
            {
                object parent = ReadConversationValue<object>(() => ((dynamic)conversation).GetParent(item));
                try
                {
                    int parentId;
                    return parent != null && nodeIds.TryGetValue(
                        OutlookReadResult.Key(ReadItemStoreId(parent), ReadItemEntryId(parent)), out parentId)
                        ? (int?)parentId : null;
                }
                finally
                {
                    Release(parent);
                }
            }

            private void LinkRecoveredNodes(int firstRecovered)
            {
                if (firstRecovered == nodes.Count)
                    return;

                var parentsByMessageId = new Dictionary<string, OutlookConversationNode>(StringComparer.Ordinal);
                foreach (OutlookConversationNode node in nodes)
                {
                    string messageId = node.Message.InternetMessageId;
                    if (messageId != null)
                        parentsByMessageId[messageId] = parentsByMessageId.ContainsKey(messageId) ? null : node;
                }

                // The table is in Outlook conversation-index order. Use only a unique
                // explicit reply to an already available node, keeping parents before children.
                for (int index = firstRecovered; index < nodes.Count; index++)
                {
                    token.ThrowIfCancellationRequested();
                    var node = nodes[index];
                    ConversationMetadata details;
                    if (node.ParentId.HasValue || !metadata.TryGetValue(
                        OutlookReadResult.Key(node.Message.StoreId, node.Message.EntryId), out details))
                        continue;
                    string replyTo = NormalizeInternetMessageId(details.ReplyTo == null ? null : details.ReplyTo.Trim());
                    OutlookConversationNode parent;
                    if (replyTo == null || !parentsByMessageId.TryGetValue(replyTo, out parent) ||
                        parent == null || parent.Id >= node.Id)
                        continue;
                    nodes[index] = new OutlookConversationNode(node.Id, parent.Id, node.Message, node.IsUnread,
                        parentFromHeader: true);
                    if (node == selectedNode)
                        selectedNode = nodes[index];
                }
            }

            private MailPreview ReadNodeMessage(object item, ConversationMetadata knownDetails = null)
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
                    if (!metadata.TryGetValue(key, out details))
                        details = knownDetails;
                    MailPreview fallback = key.Equals(selectedKey) ? selected : null;
                    DateTime? date = ReadConversationDate(() => ((dynamic)item).SentOn) ??
                        ReadConversationDate(() => ((dynamic)item).ReceivedTime) ??
                        ReadConversationDate(() => ((dynamic)item).CreationTime);
                    string folderName = ReadConversationValue<string>(() => ((dynamic)folder).FolderPath);
                    if (string.IsNullOrEmpty(folderName))
                        folderName = ReadConversationValue<string>(() => ((dynamic)folder).Name);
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
                        FolderName = folderName ?? (fallback == null ? "" : fallback.FolderName),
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

            internal static T ReadConversationValue<T>(Func<object> read)
            {
                try
                {
                    object value = read();
                    return value is T ? (T)value : default(T);
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    // Conversation nodes can also be meeting requests and posts.
                    return default(T);
                }
            }

            private static bool IsConversationProviderFailure(Exception error)
            {
                return error is COMException || IsRejectedOutlookArgument(error) ||
                    error is UnauthorizedAccessException || error is NotImplementedException;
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
            internal readonly string EntryId;
            internal readonly string StoreId;
            internal readonly string MessageId;
            internal readonly string ReplyTo;
            internal readonly string Sender;

            internal ConversationMetadata(string entryId, string storeId, string messageId, string replyTo, string sender)
            {
                EntryId = entryId;
                StoreId = storeId;
                MessageId = messageId;
                ReplyTo = replyTo;
                Sender = sender;
            }
        }
    }
}
