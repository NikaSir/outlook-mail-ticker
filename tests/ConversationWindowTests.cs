using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class ConversationWindowTests
{
    internal static void Run()
    {
        MailPreview first = Preview("first", "Ольга", "Запрос уточнений", 9);
        MailPreview parent = Preview("parent", "Алексей", "Уточнение по срокам", 10);
        MailPreview selected = Preview("selected", "Анна", "Подтверждение сроков", 11);
        MailPreview sibling = Preview("sibling", "Мария", "Другая ветка", 12);
        var snapshot = new OutlookConversationSnapshot(new[]
        {
            new OutlookConversationNode(1, null, first, false),
            new OutlookConversationNode(2, 1, parent, false),
            new OutlookConversationNode(3, 2, selected, true),
            new OutlookConversationNode(4, 1, sibling, false)
        }, 3, 2, OutlookReplyToStatus.Confirmed, false);

        CheckTree(snapshot, first, parent, selected);
        CheckDemo(snapshot);
        CheckRequestFromList(selected, sibling);

        string screenshots = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(screenshots) && !SystemInformation.HighContrast)
            CaptureScreenshots(screenshots, snapshot);
    }

    private static void CheckTree(OutlookConversationSnapshot snapshot, MailPreview first, MailPreview parent,
        MailPreview selected)
    {
        var opened = new List<MailPreview>();
        using (var window = new ConversationWindow(false, TickerTheme.NikaS, opened.Add))
        {
            window.Show();
            window.SetLoading(selected);
            Application.DoEvents();
            var tree = Controls<TreeView>(window).Single();
            var status = window.Controls.Find("conversationStatus", true).OfType<Label>().Single();
            var reply = window.Controls.Find("replyLink", true).OfType<LinkLabel>().Single();
            Button open = FindButton(window, "Открыть в Outlook");
            Require(status.Visible && status.Text.Contains("Загрузка переписки Outlook") && !open.Enabled,
                "A pending Outlook request should be identified and should not open a stale mail.");

            window.SetConversation(snapshot);
            Application.DoEvents();
            TreeNode root = FindNode(tree, 1);
            TreeNode expectedParent = FindNode(tree, 2);
            TreeNode expectedSelection = FindNode(tree, 3);
            TreeNode sibling = FindNode(tree, 4);
            Require(root.Parent == null && expectedParent.Parent == root && expectedSelection.Parent == expectedParent &&
                sibling.Parent == root, "The tree should preserve the explicit reply hierarchy and its separate branch.");
            Require(tree.SelectedNode == expectedSelection && root.IsExpanded && expectedParent.IsExpanded &&
                expectedSelection.IsVisible, "Opening the conversation from a selected mail should expand its ancestors and reveal it.");
            Require(reply.Visible && reply.Enabled && reply.Text.Contains(parent.Subject) && !reply.Text.Contains(first.Subject) &&
                Controls<Label>(window).Any(label => label.Visible && label.Text == "Ответ на"),
                "Reply to should point to the selected mail's direct ancestor.");
            Require(open.Enabled, "A selected message should enable Open.");
            open.PerformClick();

            var replyArgs = new LinkLabelLinkClickedEventArgs(reply.Links[0]);
            typeof(LinkLabel).GetMethod("OnLinkClicked", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(reply, new object[] { replyArgs });
            Require(tree.SelectedNode == expectedParent && expectedParent.IsVisible &&
                Controls<Label>(window).Any(label => label.Visible && label.Text == "Родитель в Outlook"),
                "Activating Reply to should select and reveal that exact parent in the tree.");
            open.PerformClick();
            Require(opened.SequenceEqual(new[] { selected, parent }), "Open should receive the selected mail at each step.");

            root.Collapse();
            Require(!root.IsExpanded && !expectedSelection.IsVisible, "A collapsed tree branch should hide its descendants.");
            root.Expand();
            expectedParent.Expand();
            Require(root.IsExpanded && expectedParent.IsExpanded && expectedSelection.IsVisible,
                "Expanding the branch should reveal its descendants again.");

            window.SetConversation(new OutlookConversationSnapshot(new[]
            {
                new OutlookConversationNode(3, null, selected, true)
            }, 3, null, OutlookReplyToStatus.Unavailable, true));
            Application.DoEvents();
            Require(status.Visible && status.Text.Contains("неполные данные"),
                "An incompletely read Outlook conversation should be identified as partial.");
            Require(Controls<Label>(window).Any(label => label.Visible && label.Text.Contains("Исходное письмо недоступно")) &&
                (!reply.Visible || !reply.Enabled), "A missing parent should be explained without a working link.");

            const string error = "Не удалось загрузить переписку Outlook.";
            window.SetError(error);
            Application.DoEvents();
            Require(status.Visible && status.Text.Contains(error) && tree.Nodes.Count == 0 && !open.Enabled,
                "An unavailable conversation should clear stale rows and leave Open disabled.");
        }
    }

    private static void CheckDemo(OutlookConversationSnapshot snapshot)
    {
        bool opened = false;
        using (var window = new ConversationWindow(true, TickerTheme.NikaS, delegate { opened = true; }))
        {
            window.SetConversation(snapshot);
            window.Show();
            Application.DoEvents();
            var tree = Controls<TreeView>(window).Single();
            Button open = FindButton(window, "Открыть в Outlook");
            Require(tree.SelectedNode == FindNode(tree, 3) && (!open.Visible || !open.Enabled),
                "The demo tree should select its fixture letter and keep Outlook actions unavailable.");
            open.PerformClick();
            Require(!opened, "The demo action should never call Outlook.");
        }
    }

    private static void CheckRequestFromList(MailPreview selected, MailPreview newer)
    {
        using (var window = new UnreadWindow(false, TickerTheme.NikaS, null))
        {
            MailPreview requested = null;
            window.ConversationRequested += mail => requested = mail;
            window.Show();
            var grid = Controls<DataGridView>(window).Single();
            Button conversation = FindButton(window, "Показать в дереве переписки");
            Require(!conversation.Enabled, "The list should not request a conversation before receiving mail.");
            window.SetMessages(new[] { selected, newer }, null);
            grid.CurrentCell = grid.Rows[1].Cells[0];
            Require((string)grid.CurrentRow.Cells[1].Value == selected.Subject && conversation.Enabled,
                "The context action should refer to the current letter in the newest-first list.");
            conversation.PerformClick();
            Require(ReferenceEquals(requested, selected), "The list should pass the selected mail, including its identity.");
        }
    }

    private static void CaptureScreenshots(string directory, OutlookConversationSnapshot snapshot)
    {
        Directory.CreateDirectory(directory);
        foreach (bool dark in new[] { false, true })
        {
            using (var window = new ConversationWindow(true, TickerTheme.NikaS, null, dark))
            {
                window.SetConversation(snapshot);
                window.Show();
                Application.DoEvents();
                window.Refresh();

                Color header = dark ? Color.FromArgb(0x49, 0x3A, 0x18) : Color.FromArgb(0xFF, 0xE9, 0xA8);
                Color surface = Controls<TreeView>(window).Single().BackColor;
                using (var bitmap = new Bitmap(window.Width, window.Height, PixelFormat.Format24bppRgb))
                {
                    const uint renderFullContent = 2;
                    bool printed;
                    using (Graphics graphics = Graphics.FromImage(bitmap))
                    {
                        IntPtr device = graphics.GetHdc();
                        try { printed = PrintWindow(window.Handle, device, renderFullContent); }
                        finally { graphics.ReleaseHdc(device); }
                    }
                    if (!printed || !HasPaintedSurfaces(bitmap, header, surface))
                        window.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
                    Require(HasPaintedSurfaces(bitmap, header, surface),
                        "The conversation screenshot should include its painted header and content.");
                    bitmap.Save(Path.Combine(directory, dark ? "Conversation-Dark.png" : "Conversation-Light.png"), ImageFormat.Png);
                }
            }
        }
    }

    private static bool HasPaintedSurfaces(Bitmap bitmap, Color header, Color surface)
    {
        int headerPixels = 0;
        int surfacePixels = 0;
        int headerArgb = header.ToArgb();
        int surfaceArgb = surface.ToArgb();
        for (int y = 10; y < bitmap.Height - 10; y += 6)
            for (int x = 10; x < bitmap.Width - 10; x += 6)
            {
                int pixel = bitmap.GetPixel(x, y).ToArgb();
                if (y < 80 && pixel == headerArgb)
                    headerPixels++;
                if (y >= 80 && pixel == surfaceArgb)
                    surfacePixels++;
            }
        return headerPixels > 40 && surfacePixels > 100;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PrintWindow(IntPtr window, IntPtr device, uint flags);

    private static MailPreview Preview(string id, string sender, string subject, int hour)
    {
        return new MailPreview
        {
            EntryId = id,
            StoreId = "fixture",
            Sender = sender,
            Subject = subject,
            Received = new DateTime(2026, 12, 11, hour, 0, 0)
        };
    }

    private static TreeNode FindNode(TreeView tree, int id)
    {
        return tree.Nodes.Find(id.ToString(CultureInfo.InvariantCulture), true).Single();
    }

    private static Button FindButton(Control root, string text)
    {
        return Controls<Button>(root).Single(button => button.Text == text);
    }

    private static IEnumerable<T> Controls<T>(Control root) where T : Control
    {
        foreach (Control child in root.Controls)
        {
            T match = child as T;
            if (match != null)
                yield return match;
            foreach (T nested in Controls<T>(child))
                yield return nested;
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
