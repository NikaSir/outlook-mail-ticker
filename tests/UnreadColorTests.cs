using System;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class UnreadColorTests
{
    internal static void Run()
    {
        bool highContrast = SystemInformation.HighContrast;
        using (var window = new UnreadWindow(false, TickerTheme.NikaS, null, true))
        {
            var grid = (DataGridView)typeof(UnreadWindow).GetField("grid", BindingFlags.Instance | BindingFlags.NonPublic)
                .GetValue(window);
            IntPtr handle = window.Handle;
            window.SetMessages(new[]
            {
                new MailPreview { EntryId = "first", Sender = "Первое письмо" },
                new MailPreview { EntryId = "second", Sender = "Второе письмо" }
            }, "Данные Outlook обновляются");
            grid.CurrentCell = grid.Rows[1].Cells[0];

            AssertColor(highContrast ? SystemColors.Control : DarkColors.Canvas, window.BackColor, "Dark window");
            AssertColor(highContrast ? SystemColors.Window : DarkColors.Surface, grid.DefaultCellStyle.BackColor, "Dark rows");
            AssertColor(highContrast ? SystemColors.Highlight : DarkColors.Selected,
                grid.DefaultCellStyle.SelectionBackColor, "Dark selection");

            window.ApplyTheme(TickerTheme.Classic, true);
            AssertColor(highContrast ? SystemColors.Control : DarkColors.Canvas, window.BackColor, "Dark Classic window");

            window.ApplyTheme(TickerTheme.NikaS, false);
            AssertColor(highContrast ? SystemColors.Control : NikaSColors.Canvas, window.BackColor, "Light window");
            AssertColor(highContrast ? SystemColors.Window : NikaSColors.Surface, grid.DefaultCellStyle.BackColor, "Light rows");

            if (window.Handle != handle || grid.CurrentRow.Index != 1 || grid.RowCount != 2)
                throw new InvalidOperationException("Switching colors should preserve the open unread window and its selection.");
        }
    }

    private static void AssertColor(Color expected, Color actual, string label)
    {
        if (expected.ToArgb() != actual.ToArgb())
            throw new InvalidOperationException(label + " uses an unexpected color.");
    }
}
