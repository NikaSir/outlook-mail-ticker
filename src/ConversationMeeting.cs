using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace OutlookMailTicker
{
    internal enum ConversationMeetingStatus { None, Meeting, Accepted, Declined, Tentative, Canceled, CounterProposal }

    internal static class ConversationMeeting
    {
        private const int GlyphWidth = 28;
        private const int CalendarImage = 4;
        private const int AcceptedImage = 5;
        private const int DeclinedImage = 6;
        internal const int ImageCount = 7;

        internal static ConversationMeetingStatus Classify(string messageClass)
        {
            if (IsClass(messageClass, "IPM.Schedule.Meeting.Resp.Pos"))
                return ConversationMeetingStatus.Accepted;
            if (IsClass(messageClass, "IPM.Schedule.Meeting.Resp.Neg"))
                return ConversationMeetingStatus.Declined;
            if (IsClass(messageClass, "IPM.Schedule.Meeting.Resp.Tent"))
                return ConversationMeetingStatus.Tentative;
            if (IsClass(messageClass, "IPM.Schedule.Meeting.Canceled"))
                return ConversationMeetingStatus.Canceled;
            if (IsClass(messageClass, "IPM.Appointment") || IsClass(messageClass, "IPM.Schedule.Meeting"))
                return ConversationMeetingStatus.Meeting;
            return ConversationMeetingStatus.None;
        }

        private static bool IsClass(string messageClass, string prefix)
        {
            return messageClass != null && messageClass.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                (messageClass.Length == prefix.Length || messageClass[prefix.Length] == '.');
        }

        internal static int ImageIndex(ConversationMeetingStatus status)
        {
            switch (status)
            {
                case ConversationMeetingStatus.None: return 0;
                case ConversationMeetingStatus.Accepted: return AcceptedImage;
                case ConversationMeetingStatus.Declined: return DeclinedImage;
                default: return CalendarImage;
            }
        }

        internal static string Describe(ConversationMeetingStatus status)
        {
            switch (status)
            {
                case ConversationMeetingStatus.Meeting: return "Встреча";
                case ConversationMeetingStatus.Accepted: return "Встреча принята";
                case ConversationMeetingStatus.Declined: return "Встреча отклонена";
                case ConversationMeetingStatus.Tentative: return "Встреча предварительно принята";
                case ConversationMeetingStatus.Canceled: return "Встреча отменена";
                case ConversationMeetingStatus.CounterProposal: return "Предложено другое время встречи";
                default: return "";
            }
        }

        internal static void DrawNeutralEnvelope(Graphics graphics, Color glyph)
        {
            using (var pen = new Pen(glyph, 1.6f) { LineJoin = LineJoin.Round })
            {
                graphics.DrawRectangle(pen, 3, 5, 14, 10);
                graphics.DrawLines(pen, new[] { new Point(3, 6), new Point(10, 11), new Point(17, 6) });
            }
        }

        internal static void DrawGlyphs(Graphics graphics, Color glyph, Color accepted, Color declined)
        {
            using (var calendar = new Pen(glyph, 1.6f))
            using (var check = new Pen(accepted, 2.4f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            using (var cross = new Pen(declined, 2.4f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                for (int index = CalendarImage; index <= DeclinedImage; index++)
                {
                    int x = index * GlyphWidth;
                    graphics.DrawRectangle(calendar, x + 3, 5, 12, 10);
                    graphics.DrawLine(calendar, x + 3, 8, x + 15, 8);
                    graphics.DrawLine(calendar, x + 6, 3, x + 6, 6);
                    graphics.DrawLine(calendar, x + 12, 3, x + 12, 6);
                }
                int acceptedX = AcceptedImage * GlyphWidth;
                graphics.DrawLines(check, new[] { new Point(acceptedX + 18, 10),
                    new Point(acceptedX + 21, 13), new Point(acceptedX + 26, 6) });
                int declinedX = DeclinedImage * GlyphWidth;
                graphics.DrawLine(cross, declinedX + 19, 7, declinedX + 25, 13);
                graphics.DrawLine(cross, declinedX + 25, 7, declinedX + 19, 13);
            }
        }
    }
}
