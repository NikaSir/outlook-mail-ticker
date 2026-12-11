using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OutlookMailTicker
{
    internal enum PaneDirection { Unknown, Incoming, Outgoing }
    internal enum PaneReplyStatus { None, Confirmed, Outlook, Unavailable, Inferred }

    internal sealed class PaneConversation
    {
        internal readonly string Status;
        internal readonly PaneMessage[] Nodes;
        internal readonly int? SelectedId;
        internal readonly int? ReplyToId;
        internal readonly PaneReplyStatus ReplyToStatus;
        internal readonly bool IsPartial;

        internal PaneConversation(string status, PaneMessage[] nodes, int? selectedId, int? replyToId,
            PaneReplyStatus replyToStatus, bool isPartial)
        {
            Status = status;
            Nodes = nodes;
            SelectedId = selectedId;
            ReplyToId = replyToId;
            ReplyToStatus = replyToStatus;
            IsPartial = isPartial;
        }

        internal static PaneConversation Message(string status)
        {
            return new PaneConversation(status, new PaneMessage[0], null, null, PaneReplyStatus.None, false);
        }
    }

    internal sealed class PaneMessage
    {
        internal readonly int Id;
        internal readonly int? ParentId;
        internal readonly string EntryId;
        internal readonly string StoreId;
        internal readonly string Sender;
        internal readonly string Subject;
        internal readonly string Folder;
        internal readonly DateTime Date;
        internal readonly PaneDirection Direction;
        internal readonly bool IsUnread;
        internal readonly bool IsReadConfirmed;
        internal readonly bool ParentFromHeader;
        internal readonly bool ParentInferred;

        internal PaneMessage(int id, int? parentId, string entryId, string storeId, string sender,
            string subject, string folder, DateTime date, PaneDirection direction, bool isUnread,
            bool isReadConfirmed, bool parentFromHeader, bool parentInferred)
        {
            Id = id;
            ParentId = parentId;
            EntryId = entryId;
            StoreId = storeId;
            Sender = sender;
            Subject = subject;
            Folder = folder;
            Date = date;
            Direction = direction;
            IsUnread = isUnread;
            IsReadConfirmed = isReadConfirmed;
            ParentFromHeader = parentFromHeader;
            ParentInferred = parentInferred;
        }
    }

    internal static class OutlookPaneProtocol
    {
        internal const string WorkerSwitch = "--outlook-tree-pane";
        internal const int MaximumNodes = 4096;
        private const byte Version = 1;
        private const byte Request = (byte)'Q';
        private const byte Response = (byte)'R';
        private const int MaximumIdLength = 4096;
        private const int MaximumRequestLength = 2 * (sizeof(int) + MaximumIdLength);
        private const int MaximumResponseLength = 16 * 1024 * 1024;
        private const int MaximumTextLength = 64 * 1024;
        private static readonly Encoding ReadEncoding = new UTF8Encoding(false, true);
        private static readonly Encoding WriteEncoding = new UTF8Encoding(false);

        internal static void WriteRequest(Stream output, string entryId, string storeId)
        {
            if (!IsValidId(entryId) || !IsValidId(storeId))
                throw new ArgumentException("The selected Outlook item must have valid identifiers.");
            using (var payload = new MemoryStream())
            using (var writer = NewWriter(payload))
            {
                WriteString(writer, entryId);
                WriteString(writer, storeId);
                WriteFrame(output, Request, payload);
            }
        }

        internal static Tuple<string, string> ReadRequest(Stream input, bool firstRequest = false)
        {
            using (MemoryStream payload = ReadFrame(input, Request, MaximumRequestLength, firstRequest))
            {
                if (payload == null)
                    return null;
                using (var reader = NewReader(payload))
                {
                    string entryId = ReadString(reader, MaximumIdLength);
                    string storeId = ReadString(reader, MaximumIdLength);
                    if (!IsValidId(entryId) || !IsValidId(storeId) || payload.Position != payload.Length)
                        throw InvalidFrame();
                    return Tuple.Create(entryId, storeId);
                }
            }
        }

        internal static void WriteConversation(Stream output, PaneConversation conversation)
        {
            if (conversation.Nodes.Length > MaximumNodes)
                throw InvalidFrame();
            using (var payload = new MemoryStream())
            using (var writer = NewWriter(payload))
            {
                WriteString(writer, conversation.Status);
                writer.Write(conversation.Nodes.Length);
                WriteId(writer, conversation.SelectedId);
                WriteId(writer, conversation.ReplyToId);
                writer.Write((byte)conversation.ReplyToStatus);
                writer.Write(conversation.IsPartial);
                foreach (PaneMessage node in conversation.Nodes)
                {
                    WriteNode(writer, node);
                    if (payload.Length > MaximumResponseLength)
                        throw InvalidFrame();
                }
                WriteFrame(output, Response, payload);
            }
        }

        internal static PaneConversation ReadConversation(Stream input)
        {
            using (MemoryStream payload = ReadFrame(input, Response, MaximumResponseLength))
            {
                if (payload == null)
                    return null;
                using (var reader = NewReader(payload))
                {
                    string status = ReadString(reader, MaximumTextLength);
                    int count = reader.ReadInt32();
                    int? selectedId = ReadId(reader);
                    int? replyToId = ReadId(reader);
                    byte replyStatus = reader.ReadByte();
                    bool isPartial = ReadBoolean(reader);
                    if (count < 0 || count > MaximumNodes || replyStatus > (byte)PaneReplyStatus.Inferred)
                        throw InvalidFrame();

                    var nodes = new PaneMessage[count];
                    for (int index = 0; index < count; index++)
                        nodes[index] = ReadNode(reader);
                    if (payload.Position != payload.Length)
                        throw InvalidFrame();
                    ValidateTree(nodes, selectedId, replyToId);
                    return new PaneConversation(status, nodes, selectedId, replyToId,
                        (PaneReplyStatus)replyStatus, isPartial);
                }
            }
        }

        internal static bool IsValidId(string id)
        {
            if (string.IsNullOrEmpty(id) || id.Length > MaximumIdLength || id.Length % 2 != 0)
                return false;
            foreach (char character in id)
                if (!Uri.IsHexDigit(character))
                    return false;
            return true;
        }

        private static void WriteNode(BinaryWriter writer, PaneMessage node)
        {
            writer.Write(node.Id);
            WriteId(writer, node.ParentId);
            bool canOpen = IsValidId(node.EntryId) && IsValidId(node.StoreId);
            WriteString(writer, canOpen ? node.EntryId : "");
            WriteString(writer, canOpen ? node.StoreId : "");
            WriteString(writer, node.Sender);
            WriteString(writer, node.Subject);
            WriteString(writer, node.Folder);
            writer.Write(node.Date.ToBinary());
            writer.Write((byte)node.Direction);
            writer.Write(node.IsUnread);
            writer.Write(node.IsReadConfirmed);
            writer.Write(node.ParentFromHeader);
            writer.Write(node.ParentInferred);
        }

        private static PaneMessage ReadNode(BinaryReader reader)
        {
            int id = reader.ReadInt32();
            int? parentId = ReadId(reader);
            string entryId = ReadString(reader, MaximumIdLength);
            string storeId = ReadString(reader, MaximumIdLength);
            string sender = ReadString(reader, MaximumTextLength);
            string subject = ReadString(reader, MaximumTextLength);
            string folder = ReadString(reader, MaximumTextLength);
            DateTime date = DateTime.FromBinary(reader.ReadInt64());
            byte direction = reader.ReadByte();
            if (id < 0 || direction > (byte)PaneDirection.Outgoing ||
                ((entryId.Length != 0 || storeId.Length != 0) && (!IsValidId(entryId) || !IsValidId(storeId))))
                throw InvalidFrame();
            return new PaneMessage(id, parentId, entryId, storeId, sender, subject, folder, date,
                (PaneDirection)direction, ReadBoolean(reader), ReadBoolean(reader), ReadBoolean(reader),
                ReadBoolean(reader));
        }

        private static void ValidateTree(PaneMessage[] nodes, int? selectedId, int? replyToId)
        {
            var parents = new Dictionary<int, int?>();
            foreach (PaneMessage node in nodes)
            {
                if (parents.ContainsKey(node.Id))
                    throw InvalidFrame();
                parents.Add(node.Id, node.ParentId);
            }
            if ((selectedId.HasValue && !parents.ContainsKey(selectedId.Value)) ||
                (replyToId.HasValue && !parents.ContainsKey(replyToId.Value)))
                throw InvalidFrame();

            var visited = new HashSet<int>();
            foreach (PaneMessage node in nodes)
            {
                int? current = node.Id;
                var path = new HashSet<int>();
                while (current.HasValue && !visited.Contains(current.Value))
                {
                    if (!path.Add(current.Value) || !parents.TryGetValue(current.Value, out current))
                        throw InvalidFrame();
                }
                visited.UnionWith(path);
            }
        }

        private static void WriteFrame(Stream output, byte type, MemoryStream payload)
        {
            using (var writer = NewWriter(output))
            {
                writer.Write(type);
                writer.Write(Version);
                writer.Write((int)payload.Length);
                payload.WriteTo(output);
                writer.Flush();
            }
        }

        private static MemoryStream ReadFrame(Stream input, byte type, int limit, bool firstRequest = false)
        {
            int first = input.ReadByte();
            // .NET Framework's redirected StandardInput writer can emit a UTF-8 preamble at launch.
            if (firstRequest && first == 0xEF)
            {
                if (input.ReadByte() != 0xBB || input.ReadByte() != 0xBF)
                    throw InvalidFrame();
                first = input.ReadByte();
            }
            if (first < 0)
                return null;
            using (var reader = NewReader(input))
            {
                if (first != type || reader.ReadByte() != Version)
                    throw InvalidFrame();
                int count = reader.ReadInt32();
                if (count <= 0 || count > limit)
                    throw InvalidFrame();
                return new MemoryStream(ReadBytes(reader, count), false);
            }
        }

        private static void WriteString(BinaryWriter writer, string value)
        {
            byte[] data = WriteEncoding.GetBytes(value ?? "");
            if (data.Length > MaximumTextLength)
                throw InvalidFrame();
            writer.Write(data.Length);
            writer.Write(data);
        }

        private static string ReadString(BinaryReader reader, int limit)
        {
            int count = reader.ReadInt32();
            if (count < 0 || count > limit || count > reader.BaseStream.Length - reader.BaseStream.Position)
                throw InvalidFrame();
            return ReadEncoding.GetString(ReadBytes(reader, count));
        }

        private static byte[] ReadBytes(BinaryReader reader, int count)
        {
            byte[] data = reader.ReadBytes(count);
            if (data.Length != count)
                throw new EndOfStreamException();
            return data;
        }

        private static void WriteId(BinaryWriter writer, int? id)
        {
            writer.Write(id ?? -1);
        }

        private static int? ReadId(BinaryReader reader)
        {
            int value = reader.ReadInt32();
            if (value < -1)
                throw InvalidFrame();
            return value == -1 ? null : (int?)value;
        }

        private static bool ReadBoolean(BinaryReader reader)
        {
            byte value = reader.ReadByte();
            if (value > 1)
                throw InvalidFrame();
            return value != 0;
        }

        private static BinaryWriter NewWriter(Stream stream)
        {
            return new BinaryWriter(stream, WriteEncoding, true);
        }

        private static BinaryReader NewReader(Stream stream)
        {
            return new BinaryReader(stream, ReadEncoding, true);
        }

        private static InvalidDataException InvalidFrame()
        {
            return new InvalidDataException("Invalid Outlook pane message.");
        }
    }
}
