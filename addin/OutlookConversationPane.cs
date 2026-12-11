using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OutlookMailTicker;

namespace NikaS.OutlookMailTicker.Addin
{
    [ComVisible(true), Guid("7A3AB40E-9844-4D0A-AB88-EEC48ECB3685"),
        ProgId(OutlookPaneControl.ProgId), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class OutlookPaneControl : UserControl
    {
        internal const string ProgId = "NikaS.OutlookMailTicker.TreePane";
        private const int NoDirection = 0;
        private const int Incoming = 1;
        private const int Outgoing = 2;
        private const int ReadConfirmed = 3;
        private const int IconWidth = 28;
        private const int IconHeight = 18;
        private const int PaneInset = 6;
        private const int WmHorizontalScroll = 0x0114;
        private const int ScrollLeft = 6;

        private readonly Panel content = new Panel
        {
            Name = "conversationContent", Dock = DockStyle.Fill, Margin = Padding.Empty
        };
        private readonly TreeView tree = new TreeView
        {
            Name = "conversationTree", AccessibleName = "Дерево переписки",
            AccessibleDescription = "Enter открывает выбранное письмо в Outlook.",
            Dock = DockStyle.Fill, HideSelection = false, ShowNodeToolTips = true,
            Margin = Padding.Empty, BorderStyle = BorderStyle.None, RightToLeft = RightToLeft.No
        };
        private readonly Label status = new Label
        {
            Name = "conversationStatus", Dock = DockStyle.Top, AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft, Height = 27, Padding = new Padding(6, 0, 6, 0)
        };
        private readonly LinkLabel source = new LinkLabel
        {
            Name = "conversationSource", Dock = DockStyle.Top, AutoEllipsis = true, Height = 27,
            Padding = new Padding(6, 0, 6, 0), TextAlign = ContentAlignment.MiddleLeft,
            LinkBehavior = LinkBehavior.HoverUnderline
        };
        private readonly ToolTip tips = new ToolTip();
        private readonly Dictionary<int, TreeNode> nodes = new Dictionary<int, TreeNode>();
        private readonly Font unreadFont;
        private ImageList icons;
        private PaneConversation conversation;
        private TreeNode sourceNode;
        private string statusText = "";
        private bool updating;

        internal event Action<string, string> OpenMail;

        public OutlookPaneControl()
        {
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            AccessibleName = "Дерево переписки Outlook";
            Padding = new Padding(PaneInset);
            Font = SystemFonts.MessageBoxFont;
            unreadFont = new Font(Font, FontStyle.Bold);

            content.Controls.Add(tree);
            content.Controls.Add(source);
            content.Controls.Add(status);
            Controls.Add(content);

            tree.AfterSelect += delegate { if (!updating) UpdateSource(); };
            tree.NodeMouseDoubleClick += delegate(object sender, TreeNodeMouseClickEventArgs args)
            {
                var location = tree.HitTest(args.Location).Location;
                if (args.Button == MouseButtons.Left &&
                    (location & (TreeViewHitTestLocations.Label | TreeViewHitTestLocations.Image)) != 0)
                    Open(args.Node);
            };
            tree.PreviewKeyDown += delegate(object sender, PreviewKeyDownEventArgs args)
            {
                if (args.KeyData == Keys.Enter)
                    args.IsInputKey = true;
            };
            tree.KeyDown += delegate(object sender, KeyEventArgs args)
            {
                if (args.KeyData == Keys.Enter)
                {
                    args.Handled = true;
                    args.SuppressKeyPress = true;
                    Open(tree.SelectedNode);
                }
            };
            source.LinkClicked += delegate
            {
                if (sourceNode == null)
                    return;
                SelectNode(sourceNode);
                tree.Focus();
            };

            ApplySystemColors();
            SetStatus("Выделите одно письмо в списке Outlook.");
        }

        internal void SetStatus(string text)
        {
            conversation = null;
            statusText = text ?? "";
            Populate(null);
        }

        internal void SetConversation(PaneConversation value)
        {
            conversation = value;
            statusText = value == null ? "" : value.Status ?? "";
            if (statusText.Length == 0)
            {
                if (value == null || value.Nodes.Length == 0)
                    statusText = "Переписка не найдена.";
                else if (value.IsPartial)
                    statusText = "Отображается часть переписки.";
            }
            Populate(value);
        }

        private void Populate(PaneConversation value)
        {
            updating = true;
            tree.BeginUpdate();
            try
            {
                tree.Nodes.Clear();
                nodes.Clear();
                if (value != null)
                {
                    var ordered = new List<TreeNode>(value.Nodes.Length);
                    foreach (PaneMessage message in value.Nodes)
                    {
                        if (nodes.ContainsKey(message.Id))
                            continue;
                        int icon = ImageFor(message);
                        var node = new TreeNode(DescribeMessage(message))
                        {
                            Name = message.Id.ToString(CultureInfo.InvariantCulture), Tag = message,
                            ImageIndex = icon, SelectedImageIndex = icon,
                            NodeFont = message.IsUnread ? unreadFont : null,
                            ToolTipText = MessageTip(message)
                        };
                        nodes.Add(message.Id, node);
                        ordered.Add(node);
                    }
                    // The provider can return an original after its reply.
                    foreach (TreeNode node in ordered)
                    {
                        var message = (PaneMessage)node.Tag;
                        TreeNode parent;
                        if (message.ParentId.HasValue && nodes.TryGetValue(message.ParentId.Value, out parent) &&
                            !WouldCreateCycle(node, parent))
                            parent.Nodes.Add(node);
                        else
                            tree.Nodes.Add(node);
                    }
                    tree.Visible = nodes.Count > 0;
                    TreeNode selected;
                    if (value.SelectedId.HasValue && nodes.TryGetValue(value.SelectedId.Value, out selected))
                        SelectNode(selected);
                }
            }
            finally
            {
                tree.EndUpdate();
                updating = false;
            }
            tree.Visible = nodes.Count > 0;
            UpdateSource();
            if (tree.IsHandleCreated)
                SendMessage(tree.Handle, WmHorizontalScroll, new IntPtr(ScrollLeft), IntPtr.Zero);
        }

        private static bool WouldCreateCycle(TreeNode node, TreeNode parent)
        {
            for (TreeNode ancestor = parent; ancestor != null; ancestor = ancestor.Parent)
                if (ReferenceEquals(node, ancestor))
                    return true;
            return false;
        }

        private void SelectNode(TreeNode node)
        {
            for (TreeNode ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
                ancestor.Expand();
            tree.SelectedNode = node;
            node.EnsureVisible();
        }

        private void UpdateSource()
        {
            TreeNode node = tree.SelectedNode;
            var message = node == null ? null : node.Tag as PaneMessage;
            PaneReplyStatus relation = PaneReplyStatus.None;
            sourceNode = node == null ? null : node.Parent;
            if (message != null)
            {
                if (conversation != null && conversation.SelectedId == message.Id)
                {
                    sourceNode = null;
                    if (conversation.ReplyToId.HasValue)
                        nodes.TryGetValue(conversation.ReplyToId.Value, out sourceNode);
                    relation = conversation.ReplyToStatus;
                }
                else if (sourceNode != null)
                {
                    relation = message.ParentInferred ? PaneReplyStatus.Inferred :
                        message.ParentFromHeader ? PaneReplyStatus.Confirmed : PaneReplyStatus.Outlook;
                }
            }

            source.Visible = sourceNode != null;
            if (sourceNode != null)
            {
                string label = relation == PaneReplyStatus.Inferred ? "Вероятный источник" :
                    relation == PaneReplyStatus.Confirmed ? "Ответ на" : "Исходное письмо";
                var original = (PaneMessage)sourceNode.Tag;
                source.Text = label + " · " + SingleLine(original.Subject, "(Без темы)");
                source.AccessibleName = source.Text;
                tips.SetToolTip(source, label + " · " + MessageTip(original));
            }
            string text = statusText;
            if (sourceNode == null && relation == PaneReplyStatus.Unavailable)
                text = text.Length == 0 ? "Исходное письмо недоступно." : text + " Исходное письмо недоступно.";
            status.Text = text;
            status.Visible = text.Length > 0;
            tips.SetToolTip(status, text);
        }

        private void Open(TreeNode node)
        {
            var message = node == null ? null : node.Tag as PaneMessage;
            var handler = OpenMail;
            if (handler != null && message != null &&
                !string.IsNullOrEmpty(message.EntryId) && !string.IsNullOrEmpty(message.StoreId))
                handler(message.EntryId, message.StoreId);
        }

        private static int ImageFor(PaneMessage message)
        {
            if (message.Direction == PaneDirection.Incoming)
                return Incoming;
            if (message.Direction == PaneDirection.Outgoing)
                return message.IsReadConfirmed ? ReadConfirmed : Outgoing;
            return NoDirection;
        }

        private static string DescribeMessage(PaneMessage message)
        {
            var parts = new List<string> { SingleLine(message.Subject, "(Без темы)") };
            if (!string.IsNullOrWhiteSpace(message.Sender))
                parts.Add(SingleLine(message.Sender, ""));
            if (message.Date != DateTime.MinValue)
                parts.Add(message.Date.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture));
            string folder = (message.Folder ?? "").TrimEnd('\\');
            if (folder.Length > 0)
                parts.Add(SingleLine(folder.Substring(folder.LastIndexOf('\\') + 1), ""));
            return string.Join(" · ", parts);
        }

        private static string MessageTip(PaneMessage message)
        {
            var parts = new List<string>();
            if (message.Direction == PaneDirection.Incoming)
                parts.Add("Входящее");
            else if (message.Direction == PaneDirection.Outgoing)
                parts.Add(message.IsReadConfirmed ? "Исходящее, прочтение подтверждено" : "Исходящее");
            if (message.IsUnread)
                parts.Add("Непрочитанное");
            if (message.ParentInferred)
                parts.Add("Вероятная связь с исходным письмом");
            parts.Add(DescribeMessage(message));
            return string.Join(" · ", parts);
        }

        private static string SingleLine(string text, string fallback)
        {
            return string.IsNullOrWhiteSpace(text) ? fallback :
                text.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ').Trim();
        }

        protected override void OnDpiChangedAfterParent(EventArgs args)
        {
            base.OnDpiChangedAfterParent(args);
            if (tree != null)
                UpdateIcons();
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (tree != null)
                ApplySystemColors();
        }

        private void ApplySystemColors()
        {
            BackColor = SystemColors.Control;
            content.BackColor = tree.BackColor = SystemColors.Window;
            ForeColor = tree.ForeColor = SystemColors.WindowText;
            source.LinkColor = source.ActiveLinkColor = source.VisitedLinkColor = SystemColors.HotTrack;
            UpdateIcons();
        }

        private void UpdateIcons()
        {
            float scale = DeviceDpi / 96f;
            var size = new Size((int)Math.Round(IconWidth * scale), (int)Math.Round(IconHeight * scale));
            tree.Indent = (int)Math.Round(18 * scale);
            tree.ItemHeight = Math.Max(tree.Font.Height + 4, (int)Math.Round(24 * scale));
            bool highContrast = SystemInformation.HighContrast;
            bool dark = tree.BackColor.GetBrightness() < 0.4f;
            Color incoming = highContrast ? tree.ForeColor : dark ? Color.FromArgb(104, 239, 254) : Color.FromArgb(0, 141, 174);
            Color outgoing = highContrast ? tree.ForeColor : dark ? Color.FromArgb(111, 131, 255) : Color.FromArgb(46, 45, 165);
            Color confirmed = highContrast ? tree.ForeColor : dark ? Color.FromArgb(93, 219, 145) : Color.FromArgb(17, 129, 63);
            var next = new ImageList { ColorDepth = ColorDepth.Depth32Bit, ImageSize = size };
            try
            {
                using (var strip = new Bitmap(4 * size.Width, size.Height, PixelFormat.Format32bppArgb))
                using (var graphics = Graphics.FromImage(strip))
                using (var incomingPen = GlyphPen(incoming))
                using (var incomingHead = new SolidBrush(incoming))
                using (var outgoingPen = GlyphPen(outgoing))
                using (var confirmation = GlyphPen(confirmed))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.ScaleTransform(size.Width / (float)IconWidth, size.Height / (float)IconHeight);
                    graphics.TranslateTransform(IconWidth, 0);
                    graphics.DrawLine(incomingPen, 6, 12, 14, 4);
                    graphics.FillPolygon(incomingHead, new[] { new Point(3, 5), new Point(3, 15), new Point(13, 15) });
                    for (int i = Outgoing; i <= ReadConfirmed; i++)
                    {
                        graphics.TranslateTransform(IconWidth, 0);
                        graphics.DrawLine(outgoingPen, 4, 14, 14, 4);
                        graphics.DrawLines(outgoingPen, new[] { new Point(7, 4), new Point(14, 4), new Point(14, 11) });
                    }
                    graphics.DrawLines(confirmation, new[] { new Point(18, 10), new Point(21, 13), new Point(26, 6) });
                    // Force creation of the native list so it copies pixels before the bitmap is disposed.
                    if (next.Handle != IntPtr.Zero)
                        next.Images.AddStrip(strip);
                }
                tree.ImageList = next;
            }
            catch
            {
                next.Dispose();
                throw;
            }
            if (icons != null)
                icons.Dispose();
            icons = next;
        }

        private static Pen GlyphPen(Color color)
        {
            return new Pen(color, 2.6f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                if (icons != null)
                    icons.Dispose();
                tips.Dispose();
                if (unreadFont != null)
                    unreadFont.Dispose();
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);
    }
}
