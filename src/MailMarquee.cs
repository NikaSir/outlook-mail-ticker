using System;
using System.Collections.Generic;

namespace OutlookMailTicker
{
    internal sealed class MailMarquee
    {
        internal enum Role { Sender, Subject, Received, Size, Recipient, Priority }

        internal static readonly Role[] Roles = (Role[])Enum.GetValues(typeof(Role));

        private readonly int gap;
        private readonly int metadataGap;
        private readonly int cardLeftPadding;
        private readonly int cardRightPadding;
        private Entry[] entries = new Entry[0];
        private int viewportWidth;
        private int widestEntry;
        private double offset;
        private TickerView measuredView;
        private DateTime measuredDate;

        internal MailMarquee(int gapPixels, int metadataGapPixels, int cardLeftPaddingPixels, int cardRightPaddingPixels)
        {
            gap = Math.Max(1, gapPixels);
            metadataGap = Math.Max(1, metadataGapPixels);
            cardLeftPadding = cardLeftPaddingPixels;
            cardRightPadding = cardRightPaddingPixels;
        }

        internal bool HasMessages
        {
            get { return entries.Length != 0; }
        }

        internal MailPreview Leading
        {
            get { return HasMessages ? entries[LeadingIndex()].Message : null; }
        }

        private int CycleWidth
        {
            get
            {
                if (!HasMessages)
                    return 0;
                Entry last = entries[entries.Length - 1];
                // A card must clear the viewport before its next copy can enter.
                return Math.Max(last.End + gap, viewportWidth + widestEntry);
            }
        }

        internal void SetViewportWidth(int width)
        {
            if (viewportWidth == width)
                return;
            viewportWidth = Math.Max(0, width);
            offset = Wrap(offset);
        }

        internal void SetMessages(MailPreview[] messages, TickerView view, Func<string, Role, int> measure,
            bool prioritizeNew, bool forceLayout = false)
        {
            if (messages == null || messages.Length == 0)
            {
                entries = new Entry[0];
                widestEntry = 0;
                offset = 0;
                return;
            }

            DateTime today = DateTime.Today;
            bool canReuse = !forceLayout && view == measuredView && today == measuredDate;
            if (canReuse && UpdateUnchangedMessages(messages))
                return;

            Entry oldLeading = HasMessages ? entries[LeadingIndex()] : null;
            double relativeOffset = 0;
            if (oldLeading != null)
            {
                relativeOffset = offset - oldLeading.Start;
                if (oldLeading.Start == 0 && offset >= oldLeading.End)
                    relativeOffset -= CycleWidth;
            }
            bool newLatest = prioritizeNew && HasMessages &&
                Array.FindIndex(entries, entry => SameMessage(entry.Message, messages[0])) < 0;
            var previousEntries = new Dictionary<Tuple<string, string>, Entry>();
            if (canReuse)
            {
                foreach (Entry entry in entries)
                    previousEntries[MessageKey(entry.Message)] = entry;
            }

            measuredView = view;
            measuredDate = today;
            entries = new Entry[messages.Length];
            widestEntry = 0;
            int start = 0;
            for (int i = 0; i < messages.Length; i++)
            {
                MailPreview message = messages[i];
                Entry cached;
                if (previousEntries.Count != 0 && previousEntries.TryGetValue(MessageKey(message), out cached) &&
                    SameDisplay(cached.Message, message))
                {
                    entries[i] = new Entry(message, cached.Rows, start, cached.Width);
                }
                else
                {
                    Row[] rows = Format(message, view, today, measure);
                    int width = 1;
                    foreach (Row row in rows)
                        width = Math.Max(width, row.Width(metadataGap));
                    entries[i] = new Entry(message, rows, start, width + cardLeftPadding + cardRightPadding);
                }
                int entryWidth = entries[i].Width;
                widestEntry = Math.Max(widestEntry, entryWidth);
                start += entryWidth + gap;
            }

            int previousIndex = oldLeading == null || newLatest
                ? -1
                : Array.FindIndex(entries, entry => SameMessage(entry.Message, oldLeading.Message));
            if (previousIndex < 0)
            {
                offset = 0;
                return;
            }

            Entry previous = entries[previousIndex];
            int previousGap = previousIndex == 0 ? CycleWidth - entries[entries.Length - 1].End : gap;
            double retainedOffset = Math.Max(-previousGap, Math.Min(relativeOffset, previous.Width - 1));
            offset = Wrap(previous.Start + retainedOffset);
        }

        private bool UpdateUnchangedMessages(MailPreview[] messages)
        {
            if (messages.Length != entries.Length)
                return false;
            for (int i = 0; i < messages.Length; i++)
            {
                MailPreview previous = entries[i].Message;
                if (!SameMessage(previous, messages[i]) || !SameDisplay(previous, messages[i]))
                    return false;
            }
            for (int i = 0; i < messages.Length; i++)
                entries[i].Message = messages[i];
            return true;
        }

        internal bool Advance(double pixels)
        {
            int previousPixel = (int)Math.Floor(offset);
            if (pixels > 0 && !double.IsInfinity(pixels))
                offset = Wrap(offset + pixels);
            return (int)Math.Floor(offset) != previousPixel;
        }

        internal MailPreview At(int x)
        {
            if (!HasMessages || x < 0 || x >= viewportWidth)
                return null;

            int position = (int)Wrap(x + Math.Floor(offset));
            int index = FirstEndingAfter(position);
            return index < entries.Length && entries[index].Start <= position ? entries[index].Message : null;
        }

        internal void Draw(int width, int textPadding, Action<TickerImportance, int, int> drawCard,
            Action<string, int, int, Role, int> drawText)
        {
            SetViewportWidth(width);
            if (!HasMessages || width <= 0)
                return;

            int cycle = CycleWidth;
            for (int cycleStart = -(int)Math.Floor(offset); cycleStart < width; cycleStart += cycle)
            {
                for (int index = FirstEndingAfter(-cycleStart); index < entries.Length; index++)
                {
                    Entry entry = entries[index];
                    int left = cycleStart + entry.Start;
                    if (left >= width)
                        break;

                    drawCard(entry.Message.Importance, left, entry.Width);
                    for (int line = 0; line < entry.Rows.Length; line++)
                    {
                        Row row = entry.Rows[line];
                        int x = left + cardLeftPadding;
                        foreach (TextRun run in row.Runs)
                        {
                            if (run.Width > 0 && x < width + textPadding && x + run.Width > -textPadding)
                                drawText(run.Text, x, line, run.Style, run.Width);
                            x += run.Width;
                        }
                        if (row.Suffix != null)
                        {
                            int suffixX = left + entry.Width - cardRightPadding - row.Suffix.Width;
                            if (suffixX < width + textPadding && suffixX + row.Suffix.Width > -textPadding)
                                drawText(row.Suffix.Text, suffixX, line, row.Suffix.Style, row.Suffix.Width);
                        }
                    }
                }
            }
        }

        private int LeadingIndex()
        {
            int index = FirstEndingAfter((int)Math.Floor(offset));
            return index < entries.Length ? index : 0;
        }

        private int FirstEndingAfter(int x)
        {
            int left = 0;
            int right = entries.Length;
            while (left < right)
            {
                int middle = left + (right - left) / 2;
                if (entries[middle].End <= x)
                    left = middle + 1;
                else
                    right = middle;
            }
            return left;
        }

        private double Wrap(double value)
        {
            int width = CycleWidth;
            if (width == 0)
                return 0;
            double remainder = value % width;
            return remainder < 0 ? remainder + width : remainder;
        }

        private static bool SameMessage(MailPreview first, MailPreview second)
        {
            return first.EntryId == second.EntryId && first.StoreId == second.StoreId;
        }

        private static Tuple<string, string> MessageKey(MailPreview message)
        {
            return Tuple.Create(message.EntryId, message.StoreId);
        }

        private static bool SameDisplay(MailPreview first, MailPreview second)
        {
            return first.Sender == second.Sender && first.Subject == second.Subject &&
                first.Recipient == second.Recipient && first.Received == second.Received &&
                first.SizeBytes == second.SizeBytes && first.Importance == second.Importance;
        }

        private static Row[] Format(MailPreview message, TickerView view, DateTime today, Func<string, Role, int> measure)
        {
            string sender = ToSingleLine(message.Sender, "Отправитель не указан", 200);
            string subject = ToSingleLine(message.Subject, "(Без темы)", 500);
            string received = message.Received == DateTime.MinValue ? null :
                message.Received.ToString(message.Received.Date == today ? "HH:mm" : "dd.MM  HH:mm");
            bool important = message.Importance == TickerImportance.High;
            Role senderStyle = important ? Role.Priority : Role.Sender;
            if (important)
                sender = "!  " + sender;

            if (view == TickerView.SingleLine)
            {
                string details = received == null ? "" : "  ·  " + received;
                return new[] { new Row(null, new TextRun(sender, senderStyle, measure),
                    new TextRun("  ·  " + subject, Role.Subject, measure),
                    new TextRun(details, Role.Received, measure)) };
            }

            var from = new Row(OptionalRun(received, Role.Received, measure), new TextRun(sender, senderStyle, measure));
            var topic = new Row(OptionalRun(FormatSize(message.SizeBytes), Role.Size, measure),
                new TextRun(subject, Role.Subject, measure));
            if (view == TickerView.Compact)
                return new[] { from, topic };

            string recipient = FormatRecipients(message.Recipient);
            return new[] { from, topic, new Row(null, new TextRun("Кому: " + recipient, Role.Recipient, measure)) };
        }

        private static string FormatRecipients(string value)
        {
            var recipients = new List<string>(2);
            foreach (string name in (value ?? "").Split(';'))
            {
                string displayName = ToSingleLine(name, "", 200);
                if (displayName.Length == 0)
                    continue;
                recipients.Add(displayName);
                if (recipients.Count == 2)
                    break;
            }
            return recipients.Count == 0 ? "Получатель не указан" : string.Join("; ", recipients);
        }

        private static TextRun OptionalRun(string value, Role role, Func<string, Role, int> measure)
        {
            return string.IsNullOrEmpty(value) ? null : new TextRun(value, role, measure);
        }

        private static string FormatSize(int bytes)
        {
            if (bytes <= 0)
                return null;
            if (bytes >= 1024 * 1024)
                return (bytes / (1024d * 1024d)).ToString("0.#") + " МБ";
            if (bytes >= 1024)
                return (bytes / 1024d).ToString("0.#") + " КБ";
            return bytes + " Б";
        }

        private static string ToSingleLine(string value, string fallback, int limit)
        {
            if (string.IsNullOrWhiteSpace(value))
                return fallback;
            string text = value.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ')
                .Replace('\u2028', ' ').Replace('\u2029', ' ').Replace('\0', ' ').Trim();
            if (text.Length <= limit)
                return text;
            int trimAt = char.IsHighSurrogate(text[limit - 1]) ? limit - 1 : limit;
            return text.Substring(0, trimAt) + "…";
        }

        private sealed class Entry
        {
            internal MailPreview Message;
            internal readonly Row[] Rows;
            internal readonly int Start;
            internal readonly int Width;

            internal Entry(MailPreview message, Row[] rows, int start, int width)
            {
                Message = message;
                Rows = rows;
                Start = start;
                Width = width;
            }

            internal int End { get { return Start + Width; } }
        }

        private sealed class Row
        {
            internal readonly TextRun[] Runs;
            internal readonly TextRun Suffix;

            internal Row(TextRun suffix, params TextRun[] runs)
            {
                Runs = runs;
                Suffix = suffix;
            }

            internal int Width(int metadataGap)
            {
                int width = Suffix == null ? 0 : Suffix.Width + metadataGap;
                foreach (TextRun run in Runs)
                    width += run.Width;
                return width;
            }
        }

        private sealed class TextRun
        {
            internal readonly string Text;
            internal readonly Role Style;
            internal readonly int Width;

            internal TextRun(string text, Role style, Func<string, Role, int> measure)
            {
                Text = text;
                Style = style;
                Width = text.Length == 0 ? 0 : measure(text, style);
            }
        }
    }
}
