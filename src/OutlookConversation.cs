using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.CSharp.RuntimeBinder;

namespace OutlookMailTicker
{
    internal enum OutlookReplyToStatus { None, Confirmed, Outlook, Unavailable }
    internal enum OutlookMessageDirection { Unknown, Incoming, Outgoing }

    internal sealed class OutlookConversationNode
    {
        internal readonly int Id;
        internal readonly int? ParentId;
        internal readonly MailPreview Message;
        internal readonly bool IsUnread;
        internal readonly bool ParentFromHeader;
        internal readonly OutlookMessageDirection Direction;
        internal readonly bool IsReadConfirmed;

        internal OutlookConversationNode(int id, int? parentId, MailPreview message, bool isUnread,
            bool parentFromHeader = false, OutlookMessageDirection direction = OutlookMessageDirection.Unknown,
            bool isReadConfirmed = false)
        {
            Id = id;
            ParentId = parentId;
            Message = message;
            IsUnread = isUnread;
            ParentFromHeader = parentFromHeader;
            Direction = direction;
            IsReadConfirmed = isReadConfirmed;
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
        private const string OriginalMessageIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x1046001F";
        private const string OriginalMessageIdAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x1046001E";
        private const string ParentSearchKeyColumn = "http://schemas.microsoft.com/mapi/proptag/0x00250102";
        private const string ReportTagColumn = "http://schemas.microsoft.com/mapi/proptag/0x00310102";
        private const string ReceivedByEntryIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x003F0102";
        private const string ReceivedByNameColumn = "http://schemas.microsoft.com/mapi/proptag/0x0040001F";
        private const string ReceivedByNameAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0040001E";
        private const string ReceivedRepresentingEntryIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x00430102";
        private const string ReceivedBySmtpColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D07001F";
        private const string ReceivedBySmtpAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D07001E";
        private const string SentMailEntryIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E0A0102";
        private const int InboxFolder = 6;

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
                if (string.IsNullOrWhiteSpace(canonical.Subject))
                    canonical.Subject = ConversationRead.ReadConversationValue<string>(() => ((dynamic)item).Subject);
                return ReadItemConversation(item, canonical, token,
                    (entryId, storeId) => ResolveOutlookItem(session, entryId, storeId), session);
            }
            finally
            {
                Release(item);
            }
        }

        internal static OutlookConversationSnapshot ReadItemConversation(object item, MailPreview selected,
            CancellationToken token, Func<string, string, object> openItem = null, object session = null)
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
                return new ConversationRead(conversation, selected, token, openItem, session).Read();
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
                    (session != null && ConversationRead.ReadConversationValue<bool>(
                        () => ((dynamic)session).CompareEntryIDs(first, second))));
        }

        private sealed class ConversationRead
        {
            private readonly object conversation;
            private readonly MailPreview selected;
            private readonly Tuple<string, string> selectedKey;
            private readonly CancellationToken token;
            private readonly Func<string, string, object> openItem;
            private readonly object session;
            private readonly List<OutlookConversationNode> nodes = new List<OutlookConversationNode>();
            private readonly Dictionary<Tuple<string, string>, int> nodeIds =
                new Dictionary<Tuple<string, string>, int>();
            private readonly Dictionary<Tuple<string, string>, ConversationMetadata> metadata =
                new Dictionary<Tuple<string, string>, ConversationMetadata>();
            private readonly List<ConversationMetadata> tableEntries = new List<ConversationMetadata>();
            private readonly Dictionary<Tuple<string, string>, int> resolvedTableAliases =
                new Dictionary<Tuple<string, string>, int>();
            private readonly Dictionary<string, ConversationFolders> foldersByStore =
                new Dictionary<string, ConversationFolders>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<Tuple<string, string>, OutlookMessageDirection> folderDirections =
                new Dictionary<Tuple<string, string>, OutlookMessageDirection>();
            private readonly Dictionary<string, HashSet<string>> accountAddressesByStore =
                new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            private OutlookConversationNode selectedNode;
            private bool partial;
            private bool tableReadComplete;

            internal ConversationRead(object conversation, MailPreview selected, CancellationToken token,
                Func<string, string, object> openItem, object session)
            {
                this.conversation = conversation;
                this.selected = selected;
                selectedKey = OutlookReadResult.Key(selected.StoreId, selected.EntryId);
                this.token = token;
                this.openItem = openItem;
                this.session = session;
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
                if (partial || HasUnresolvedTableEntries())
                    ReadMissingTableEntries();
                bool hasMissingMessages = selectedNode == null || HasUnresolvedTableEntries() ||
                    (partial && !HasVerifiedTableMembership());
                if (selectedNode == null)
                {
                    selectedNode = new OutlookConversationNode(nodes.Count, null, selected, true);
                    nodes.Add(selectedNode);
                }
                LinkRecoveredNodes(firstRecovered);

                int? replyToId;
                OutlookReplyToStatus replyStatus = FindReplyTo(out replyToId);
                var snapshot = new OutlookConversationSnapshot(nodes.ToArray(), selectedNode.Id, replyToId, replyStatus,
                    hasMissingMessages);
                return OutlookReadReceipts.Fold(snapshot, ReadReceiptEvidence);
            }

            private bool HasUnresolvedTableEntries()
            {
                foreach (ConversationMetadata details in tableEntries)
                {
                    int nodeId;
                    if (!TryResolveTableEntry(details, out nodeId))
                        return true;
                }
                return false;
            }

            private bool HasVerifiedTableMembership()
            {
                // A failed native traversal can be repaired from the complete Outlook table.
                // The table must account for the actual selected item and all materialized nodes.
                if (!tableReadComplete || selectedNode == null)
                    return false;

                var memberIds = new HashSet<int>();
                foreach (ConversationMetadata details in tableEntries)
                {
                    int nodeId;
                    if (!TryResolveTableEntry(details, out nodeId))
                        return false;
                    memberIds.Add(nodeId);
                }
                return memberIds.Count == nodeIds.Count && memberIds.Contains(selectedNode.Id);
            }

            private bool TryResolveTableEntry(ConversationMetadata details, out int nodeId)
            {
                var key = OutlookReadResult.Key(details.StoreId, details.EntryId);
                return nodeIds.TryGetValue(key, out nodeId) || resolvedTableAliases.TryGetValue(key, out nodeId);
            }

            private OutlookReceiptEvidence ReadReceiptEvidence(OutlookConversationNode node)
            {
                ConversationMetadata details;
                if (!metadata.TryGetValue(OutlookReadResult.Key(node.Message.StoreId, node.Message.EntryId), out details))
                    return default(OutlookReceiptEvidence);
                return details.ReceiptEvidence;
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
                    string originalId = AddTextColumn(columns, OriginalMessageIdColumn, OriginalMessageIdAnsiColumn);
                    string searchKey = AddOptionalColumn(columns, SearchKeyColumn);
                    string parentKey = AddOptionalColumn(columns, ParentSearchKeyColumn);
                    string reportTag = AddOptionalColumn(columns, ReportTagColumn);
                    var mailColumns = new ConversationMailColumns(columns);
                    bool allRowsIdentified = true;
                    while (!((dynamic)table).EndOfTable)
                    {
                        token.ThrowIfCancellationRequested();
                        object row = ((dynamic)table).GetNextRow();
                        if (row == null)
                            return;
                        try
                        {
                            string storeId = ReadConversationValue<string>(() => ((dynamic)row).BinaryToString(storeColumn));
                            string entryId = ReadConversationText(row, "EntryID");
                            if (string.IsNullOrWhiteSpace(storeId) || string.IsNullOrWhiteSpace(entryId))
                            {
                                allRowsIdentified = false;
                                continue;
                            }
                            var key = OutlookReadResult.Key(storeId, entryId);
                            string replyToValue = ReadConversationText(row, replyTo);
                            var details = new ConversationMetadata(entryId, storeId,
                                NormalizeInternetMessageId(ReadConversationText(row, messageId)),
                                replyToValue,
                                ReadConversationText(row, "MessageClass"), ReadConversationBinaryKey(row, searchKey),
                                new OutlookReceiptEvidence(
                                    NormalizeInternetMessageId(ReadConversationText(row, originalId)),
                                    NormalizeInternetMessageId(replyToValue), ReadConversationBinaryKey(row, parentKey),
                                    ReadConversationBinaryKey(row, reportTag)),
                                mailColumns.Read(row));
                            if (!metadata.ContainsKey(key))
                                tableEntries.Add(details);
                            metadata[key] = details;
                        }
                        finally
                        {
                            Release(row);
                        }
                    }
                    tableReadComplete = allRowsIdentified;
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
                    OutlookMessageDirection direction;
                    MailPreview message = ReadNodeMessage(item, out direction);
                    if (message == null)
                    {
                        partial = true;
                        return;
                    }
                    OutlookConversationNode node = AddNode(item, message, frame.ParentId, direction);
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

            private OutlookConversationNode AddNode(object item, MailPreview message, int? parentId,
                OutlookMessageDirection direction)
            {
                var key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                if (nodeIds.ContainsKey(key))
                    return null;
                bool isSelected = key.Equals(selectedKey);
                bool unread = (item == null ? null : ReadConversationValue<bool?>(() => ((dynamic)item).UnRead)) ??
                    isSelected;
                var node = new OutlookConversationNode(nodes.Count, parentId, message, unread, direction: direction);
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
                    int nodeId;
                    if (TryResolveTableEntry(details, out nodeId))
                        continue;
                    if (OutlookReadReceipts.IsReadReceiptClass(details.MessageClass))
                    {
                        // Fold only needs the message class and correlation fields for hidden receipts.
                        AddNode(null, new MailPreview
                        {
                            EntryId = details.EntryId,
                            StoreId = details.StoreId,
                            MessageClass = details.MessageClass,
                            InternetMessageId = details.MessageId,
                            SearchKey = details.SearchKey
                        }, null, OutlookMessageDirection.Unknown);
                        continue;
                    }
                    if (openItem == null)
                    {
                        partial = true;
                        continue;
                    }

                    object item = null;
                    try
                    {
                        item = openItem(details.EntryId, details.StoreId);
                        OutlookMessageDirection direction;
                        MailPreview message = ReadNodeMessage(item, out direction, details);
                        if (message == null)
                        {
                            partial = true;
                            continue;
                        }

                        // The resolver can return a long-term ID for the same row identity.
                        var tableKey = OutlookReadResult.Key(details.StoreId, details.EntryId);
                        var key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                        if (!metadata.ContainsKey(key))
                            metadata.Add(key, details);
                        if (!nodeIds.TryGetValue(key, out nodeId))
                        {
                            nodeId = AddNode(item, message, ReadKnownParent(item), direction).Id;
                            partial = true;
                        }
                        else
                        {
                            OutlookConversationNode node = nodes[nodeId];
                            if (string.IsNullOrWhiteSpace(node.Message.Sender))
                                node.Message.Sender = message.Sender;
                            if (node.Direction != direction)
                            {
                                nodes[nodeId] = new OutlookConversationNode(node.Id, node.ParentId, node.Message,
                                    node.IsUnread, node.ParentFromHeader, direction);
                                if (node == selectedNode)
                                    selectedNode = nodes[nodeId];
                            }
                        }
                        if (!tableKey.Equals(key))
                            resolvedTableAliases.Add(tableKey, nodeId);
                        if (selectedNode == null && tableKey.Equals(selectedKey))
                            selectedNode = nodes[nodeId];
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
                        parentFromHeader: true, direction: node.Direction);
                    if (node == selectedNode)
                        selectedNode = nodes[index];
                }
            }

            private MailPreview ReadNodeMessage(object item, out OutlookMessageDirection direction,
                ConversationMetadata knownDetails = null)
            {
                direction = OutlookMessageDirection.Unknown;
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
                    ConversationMailFields fields = details == null ? default(ConversationMailFields) : details.Mail;
                    if (knownDetails != null && knownDetails != details)
                        fields = fields.WithFallback(knownDetails.Mail);
                    MailPreview fallback = key.Equals(selectedKey) ? selected : null;
                    string messageClass = (details == null ? null : details.MessageClass) ??
                        ReadConversationValue<string>(() => ((dynamic)item).MessageClass) ??
                        (fallback == null ? null : fallback.MessageClass);
                    string folderId = ReadConversationValue<string>(() => ((dynamic)folder).EntryID);
                    DateTime? receivedTime = ReadConversationDate(() => ((dynamic)item).ReceivedTime);
                    DateTime? sentTime = ReadConversationDate(() => ((dynamic)item).SentOn);
                    DateTime? date = sentTime ?? receivedTime ?? ReadConversationDate(() => ((dynamic)item).CreationTime);
                    string folderName = ReadConversationValue<string>(() => ((dynamic)folder).FolderPath);
                    if (string.IsNullOrEmpty(folderName))
                        folderName = ReadConversationValue<string>(() => ((dynamic)folder).Name);
                    string subject = ReadConversationValue<string>(() => ((dynamic)item).Subject) ??
                        (fallback == null ? null : fallback.Subject);
                    string fallbackSender = NormalizeDisplayName(fallback == null ? null : fallback.Sender);
                    if (IsMailClass(messageClass))
                    {
                        OutlookMessageDirection folderDirection = ReadFolderDirection(folder, storeId, folderId);
                        direction = ReadStampedDirection(folderDirection, fields);
                        if (!string.IsNullOrWhiteSpace(subject) &&
                            ((fields.Sender == null && fallbackSender == null) ||
                                (direction == OutlookMessageDirection.Unknown && !fields.IsUnsent)))
                        {
                            fields = fields.WithFallback(ReadFolderMailFields(folder, entryId, subject));
                            direction = ReadStampedDirection(folderDirection, fields);
                        }
                        if (direction == OutlookMessageDirection.Unknown && !fields.IsUnsent &&
                            sentTime.HasValue && IsOwnSender(storeId, fields))
                            direction = OutlookMessageDirection.Outgoing;
                    }
                    return new MailPreview
                    {
                        EntryId = entryId,
                        StoreId = storeId,
                        MessageClass = messageClass,
                        FolderEntryId = folderId,
                        SearchKey = (details == null ? null : details.SearchKey) ??
                            (fallback == null ? null : fallback.SearchKey),
                        Subject = subject ?? "",
                        Sender = fields.Sender ?? fallbackSender ?? "",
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

            private ConversationMailFields ReadFolderMailFields(object folder, string entryId, string subject)
            {
                // A subject filter limits the rows to inspect. Only an Outlook item ID match
                // in the item's own folder can supply its sender or delivery properties.
                token.ThrowIfCancellationRequested();
                object table = null;
                object columns = null;
                try
                {
                    string filter = "[Subject] = '" + subject.Replace("'", "''") + "'";
                    table = ((dynamic)folder).GetTable(filter, UserItems);
                    if (table == null)
                        return default(ConversationMailFields);
                    columns = ((dynamic)table).Columns;
                    var mailColumns = new ConversationMailColumns(columns);
                    while (!((dynamic)table).EndOfTable)
                    {
                        token.ThrowIfCancellationRequested();
                        object row = ((dynamic)table).GetNextRow();
                        if (row == null)
                            return default(ConversationMailFields);
                        try
                        {
                            if (CompareOutlookIds(session, entryId, ReadConversationText(row, "EntryID")))
                                return mailColumns.Read(row);
                        }
                        finally
                        {
                            Release(row);
                        }
                    }
                    return default(ConversationMailFields);
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    return default(ConversationMailFields);
                }
                finally
                {
                    Release(columns);
                    Release(table);
                }
            }

            private OutlookMessageDirection ReadFolderDirection(object folder, string storeId, string folderId)
            {
                if (string.IsNullOrEmpty(folderId))
                    return OutlookMessageDirection.Unknown;
                var key = OutlookReadResult.Key(storeId, folderId);
                OutlookMessageDirection direction;
                if (folderDirections.TryGetValue(key, out direction))
                    return direction;

                ConversationFolders defaults;
                if (!foldersByStore.TryGetValue(storeId, out defaults))
                {
                    object store = ReadConversationValue<object>(() => ((dynamic)folder).Store);
                    try
                    {
                        defaults = new ConversationFolders(ReadDefaultFolderId(store, SentMailFolder),
                            ReadDefaultFolderId(store, InboxFolder));
                        foldersByStore.Add(storeId, defaults);
                    }
                    finally
                    {
                        Release(store);
                    }
                }

                if (CompareOutlookIds(session, folderId, defaults.Sent))
                    direction = OutlookMessageDirection.Outgoing;
                else if (CompareOutlookIds(session, folderId, defaults.Inbox))
                    direction = OutlookMessageDirection.Incoming;
                else
                    direction = OutlookMessageDirection.Unknown;
                folderDirections.Add(key, direction);
                return direction;
            }

            private static OutlookMessageDirection ReadStampedDirection(OutlookMessageDirection folderDirection,
                ConversationMailFields fields)
            {
                if (fields.IsUnsent)
                    return OutlookMessageDirection.Unknown;
                if (folderDirection != OutlookMessageDirection.Unknown)
                    return folderDirection;
                if (fields.HasIncomingStamp)
                    return OutlookMessageDirection.Incoming;
                if (fields.HasSentFolderStamp)
                    return OutlookMessageDirection.Outgoing;
                return OutlookMessageDirection.Unknown;
            }

            private bool IsOwnSender(string storeId, ConversationMailFields fields)
            {
                if (session == null || (fields.SenderAddress == null && fields.FromAddress == null))
                    return false;
                HashSet<string> addresses;
                if (!accountAddressesByStore.TryGetValue(storeId, out addresses))
                {
                    addresses = ReadAccountAddresses(storeId);
                    accountAddressesByStore.Add(storeId, addresses);
                }
                return addresses.Contains(fields.SenderAddress) || addresses.Contains(fields.FromAddress);
            }

            private HashSet<string> ReadAccountAddresses(string storeId)
            {
                var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                object accounts = ReadConversationValue<object>(() => ((dynamic)session).Accounts);
                try
                {
                    int count = accounts == null ? 0 : ReadConversationValue<int>(() => ((dynamic)accounts).Count);
                    for (int index = 1; index <= count; index++)
                    {
                        token.ThrowIfCancellationRequested();
                        object account = ReadConversationValue<object>(() => ((dynamic)accounts)[index]);
                        object deliveryStore = null;
                        try
                        {
                            if (account == null)
                                continue;
                            deliveryStore = ReadConversationValue<object>(() => ((dynamic)account).DeliveryStore);
                            if (deliveryStore == null || !CompareOutlookIds(session, storeId,
                                ReadConversationValue<string>(() => ((dynamic)deliveryStore).StoreID)))
                                continue;

                            // Use only address-shaped account identifiers from this configured delivery store.
                            // Account.SmtpAddress is protected by the Outlook Object Model Guard.
                            string username = TickerOptions.NormalizeSenderAddress(
                                ReadConversationValue<string>(() => ((dynamic)account).UserName), true);
                            string mailbox = TickerOptions.NormalizeSenderAddress(
                                ReadConversationValue<string>(() => ((dynamic)deliveryStore).DisplayName), true);
                            if (username != null)
                                addresses.Add(username);
                            if (mailbox != null)
                                addresses.Add(mailbox);
                        }
                        finally
                        {
                            Release(deliveryStore);
                            Release(account);
                        }
                    }
                }
                finally
                {
                    Release(accounts);
                }
                return addresses;
            }

            private static string ReadDefaultFolderId(object store, int type)
            {
                if (store == null)
                    return null;
                object folder = ReadConversationValue<object>(() => ((dynamic)store).GetDefaultFolder(type));
                try
                {
                    return folder == null ? null : ReadConversationValue<string>(() => ((dynamic)folder).EntryID);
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
                string replyTo = metadata.TryGetValue(selectedKey, out details) && details.ReplyTo != null
                    ? NormalizeInternetMessageId(details.ReplyTo.Trim())
                    : null;
                if (replyTo != null && replyTo != selectedNode.Message.InternetMessageId)
                {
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
                return OutlookReplyToStatus.None;
            }

            private static string ReadConversationText(object row, string column)
            {
                return column == null ? null : ReadOptionalValue(row, column) as string;
            }

            private static string ReadConversationBinaryKey(object row, string column)
            {
                return column == null ? null : ReadSearchKey(ReadConversationValue<byte[]>(() => ReadOptionalValue(row, column)));
            }

            private sealed class ConversationMailColumns
            {
                private readonly string senderName;
                private readonly string fromName;
                private readonly string senderSmtp;
                private readonly string senderEmail;
                private readonly string fromSmtp;
                private readonly string fromEmail;
                private readonly string receivedBy;
                private readonly string receivedByName;
                private readonly string receivedRepresenting;
                private readonly string receivedBySmtp;
                private readonly string sentMailFolder;
                private readonly string flags;

                internal ConversationMailColumns(object columns)
                {
                    senderName = AddTextColumn(columns, SenderNameColumn, SenderNameAnsiColumn);
                    fromName = AddTextColumn(columns, FromNameColumn, FromNameAnsiColumn);
                    senderSmtp = AddTextColumn(columns, SenderSmtpColumn, SenderSmtpAnsiColumn);
                    senderEmail = AddTextColumn(columns, SenderEmailColumn, SenderEmailAnsiColumn);
                    fromSmtp = AddTextColumn(columns, FromSmtpColumn, FromSmtpAnsiColumn);
                    fromEmail = AddTextColumn(columns, FromEmailColumn, FromEmailAnsiColumn);
                    receivedBy = AddOptionalColumn(columns, ReceivedByEntryIdColumn);
                    receivedByName = AddTextColumn(columns, ReceivedByNameColumn, ReceivedByNameAnsiColumn);
                    receivedRepresenting = AddOptionalColumn(columns, ReceivedRepresentingEntryIdColumn);
                    receivedBySmtp = AddTextColumn(columns, ReceivedBySmtpColumn, ReceivedBySmtpAnsiColumn);
                    sentMailFolder = AddOptionalColumn(columns, SentMailEntryIdColumn);
                    flags = AddOptionalColumn(columns, MessageFlagsColumn);
                }

                internal ConversationMailFields Read(object row)
                {
                    return new ConversationMailFields(
                        NormalizeDisplayName(ReadConversationText(row, senderName)) ??
                            NormalizeDisplayName(ReadConversationText(row, fromName)),
                        ReadAddress(row, senderSmtp) ?? ReadAddress(row, senderEmail),
                        ReadAddress(row, fromSmtp) ?? ReadAddress(row, fromEmail),
                        ReadConversationBinaryKey(row, receivedBy) != null ||
                            ReadConversationBinaryKey(row, receivedRepresenting) != null ||
                            NormalizeDisplayName(ReadConversationText(row, receivedByName)) != null ||
                            ReadAddress(row, receivedBySmtp) != null,
                        ReadConversationBinaryKey(row, sentMailFolder) != null,
                        flags != null && (ReadConversationValue<int>(() => ReadOptionalValue(row, flags)) &
                            UnsentMessageFlag) != 0);
                }

                private static string ReadAddress(object row, string column)
                {
                    return TickerOptions.NormalizeSenderAddress(ReadConversationText(row, column), true);
                }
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
            internal readonly string MessageClass;
            internal readonly string SearchKey;
            internal readonly OutlookReceiptEvidence ReceiptEvidence;
            internal readonly ConversationMailFields Mail;

            internal ConversationMetadata(string entryId, string storeId, string messageId, string replyTo,
                string messageClass, string searchKey, OutlookReceiptEvidence receiptEvidence,
                ConversationMailFields mail)
            {
                EntryId = entryId;
                StoreId = storeId;
                MessageId = messageId;
                ReplyTo = replyTo;
                MessageClass = messageClass;
                SearchKey = searchKey;
                ReceiptEvidence = receiptEvidence;
                Mail = mail;
            }
        }

        private struct ConversationMailFields
        {
            internal readonly string Sender;
            internal readonly string SenderAddress;
            internal readonly string FromAddress;
            internal readonly bool HasIncomingStamp;
            internal readonly bool HasSentFolderStamp;
            internal readonly bool IsUnsent;

            internal ConversationMailFields(string sender, string senderAddress, string fromAddress,
                bool hasIncomingStamp, bool hasSentFolderStamp, bool isUnsent)
            {
                Sender = sender;
                SenderAddress = senderAddress;
                FromAddress = fromAddress;
                HasIncomingStamp = hasIncomingStamp;
                HasSentFolderStamp = hasSentFolderStamp;
                IsUnsent = isUnsent;
            }

            internal ConversationMailFields WithFallback(ConversationMailFields fallback)
            {
                return new ConversationMailFields(Sender ?? fallback.Sender,
                    SenderAddress ?? fallback.SenderAddress, FromAddress ?? fallback.FromAddress,
                    HasIncomingStamp || fallback.HasIncomingStamp, HasSentFolderStamp || fallback.HasSentFolderStamp,
                    IsUnsent || fallback.IsUnsent);
            }
        }

        private sealed class ConversationFolders
        {
            internal readonly string Sent;
            internal readonly string Inbox;

            internal ConversationFolders(string sent, string inbox)
            {
                Sent = sent;
                Inbox = inbox;
            }
        }
    }
}
