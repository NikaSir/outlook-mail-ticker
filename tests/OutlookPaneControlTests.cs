using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal static class OutlookPaneControlTests
{
    private const BindingFlags Internal = BindingFlags.Instance | BindingFlags.NonPublic;

    internal static void Run()
    {
        var assembly = Assembly.LoadFrom(Path.GetFullPath("NikaS.OutlookMailTicker.Addin.dll"));
        var controlType = assembly.GetType("NikaS.OutlookMailTicker.Addin.OutlookPaneControl", true);
        using (var pane = (UserControl)Activator.CreateInstance(controlType))
        using (var frame = new Form { ClientSize = new Size(420, 400) })
        {
            CheckComInterface(pane, "00020400-0000-0000-C000-000000000046", "IDispatch");
            CheckComInterface(pane, "00000112-0000-0000-C000-000000000046", "IOleObject");

            pane.Dock = DockStyle.Fill;
            frame.Controls.Add(pane);
            frame.Show();
            Application.DoEvents();

            var content = pane.Controls.Find("conversationContent", false).OfType<Panel>().Single();
            var tree = pane.Controls.Find("conversationTree", true).OfType<TreeView>().Single();
            var status = pane.Controls.Find("conversationStatus", true).OfType<Label>().Single();
            var source = pane.Controls.Find("conversationSource", true).OfType<LinkLabel>().Single();
            Require(pane.Padding.Left > 0 && pane.Padding.Top > 0 && content.Bounds == pane.DisplayRectangle &&
                pane.BackColor == SystemColors.Control && content.BackColor == SystemColors.Window,
                "A system-colored inset should separate the content from the Office frame on each side.");
            Require(status.Visible && status.Text.Contains("Выделите одно письмо") && !tree.Visible,
                "The empty pane should explain how to select a message.");

            object conversation = ConversationFor(assembly);
            controlType.GetMethod("SetConversation", Internal).Invoke(pane, new[] { conversation });
            Application.DoEvents();
            Require(tree.Visible && tree.Nodes.Count == 1, "The original should appear as the root of the conversation.");
            TreeNode original = tree.Nodes[0];
            TreeNode selected = original.Nodes[0];
            Require(original.IsExpanded && selected.IsVisible && selected == tree.SelectedNode,
                "The pane should show the selected Outlook message under its original.");
            Require(original.ImageIndex != selected.ImageIndex && original.ToolTipText.Contains("прочтение подтверждено"),
                "The direction and read confirmation should have native icons and readable tooltips.");
            Require(source.Visible && source.Bottom == tree.Top && source.Text.Contains("Вероятный источник") &&
                source.Text.Contains("Первое письмо"), "The pane should identify an inferred source above the tree.");

            Tuple<string, string> opened = null;
            Action<string, string> open = (entryId, storeId) => opened = Tuple.Create(entryId, storeId);
            controlType.GetEvent("OpenMail", Internal).GetAddMethod(true).Invoke(pane, new object[] { open });
            var enter = new KeyEventArgs(Keys.Enter);
            typeof(TreeView).GetMethod("OnKeyDown", Internal).Invoke(tree, new object[] { enter });
            Require(enter.Handled && opened != null && opened.Item1 == "BB" && opened.Item2 == "CC",
                "Enter should open the selected message in its actual store.");

            controlType.GetMethod("SetStatus", Internal).Invoke(pane, new object[] { "Загрузка…" });
            Require(!tree.Visible && !source.Visible && status.Visible && status.Text == "Загрузка…",
                "Loading another conversation should clear stale links and selections.");
        }
        Console.WriteLine("PASS Outlook conversation pane UI and COM control interfaces");
    }

    private static object ConversationFor(Assembly assembly)
    {
        var nodeType = assembly.GetType("OutlookMailTicker.PaneMessage", true);
        var direction = assembly.GetType("OutlookMailTicker.PaneDirection", true);
        var nodes = Array.CreateInstance(nodeType, 2);
        var date = new DateTime(2026, 12, 11, 12, 30, 0);
        nodes.SetValue(Create(nodeType, 2, 1, "BB", "CC", "Анна", "Второе письмо", "Входящие",
            date.AddMinutes(10), Enum.Parse(direction, "Incoming"), true, false, false, true), 0);
        nodes.SetValue(Create(nodeType, 1, null, "AA", "CC", "Олег", "Первое письмо", "Отправленные",
            date, Enum.Parse(direction, "Outgoing"), false, true, false, false), 1);
        var type = assembly.GetType("OutlookMailTicker.PaneConversation", true);
        var replyStatus = assembly.GetType("OutlookMailTicker.PaneReplyStatus", true);
        return Create(type, "", nodes, 2, 1, Enum.Parse(replyStatus, "Inferred"), false);
    }

    private static object Create(Type type, params object[] arguments)
    {
        return type.GetConstructors(Internal).Single().Invoke(arguments);
    }

    private static void CheckComInterface(UserControl pane, string iid, string name)
    {
        IntPtr unknown = Marshal.GetIUnknownForObject(pane);
        IntPtr handle = IntPtr.Zero;
        try
        {
            Guid id = new Guid(iid);
            int result = Marshal.QueryInterface(unknown, ref id, out handle);
            Require(result == 0 && handle != IntPtr.Zero, "Office task panes require " + name + ".");
        }
        finally
        {
            if (handle != IntPtr.Zero)
                Marshal.Release(handle);
            Marshal.Release(unknown);
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
