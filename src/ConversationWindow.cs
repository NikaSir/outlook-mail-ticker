using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class ConversationWindow : NikaSWindow
    {
        private readonly bool demo;
        private readonly Action<MailPreview> openMessage;
        private readonly Font interfaceFont = new Font("Segoe UI", 10.5f);
        private readonly Font emphasisFont = new Font("Segoe UI Semibold", 10.5f);
        private readonly ToolTip tips = new ToolTip();
        private readonly Dictionary<int, TreeNode> nodes = new Dictionary<int, TreeNode>();
        private readonly Label status = new Label
        {
            Name = "conversationStatus", Dock = DockStyle.Fill, AutoEllipsis = true,
            MinimumSize = new Size(0, 29), TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly Label requestedMessage = new Label
        {
            Dock = DockStyle.Top, AutoEllipsis = true, Height = 34, TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly TreeView tree = new TreeView
        {
            Dock = DockStyle.Fill, HideSelection = false, ShowNodeToolTips = true,
            DrawMode = TreeViewDrawMode.OwnerDrawText, AccessibleName = "Дерево переписки"
        };
        private readonly Label replyCaption = new Label
        {
            Text = "Ответ на", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 3, 10, 3)
        };
        private readonly LinkLabel replyLink = new LinkLabel
        {
            Name = "replyLink", Dock = DockStyle.Fill, AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft, LinkBehavior = LinkBehavior.HoverUnderline
        };
        private readonly Label replyUnavailable = new Label
        {
            Text = "Исходное письмо недоступно.", Dock = DockStyle.Fill,
            AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly TableLayoutPanel replyRow;
        private readonly NikaSSettingsButton openButton = new NikaSSettingsButton
        {
            Text = "Открыть в Outlook", AutoSize = true, MinimumSize = new Size(156, 36),
            Kind = NikaSSettingsButtonKind.Primary, Margin = Padding.Empty
        };
        private readonly NikaSSettingsButton closeButton = new NikaSSettingsButton
        {
            Text = "Закрыть", AutoSize = true, MinimumSize = new Size(100, 36), Margin = new Padding(0, 0, 8, 0)
        };
        private TickerTheme theme;
        private bool dark;
        private Color selectedFill;
        private Color selectedInk;
        private int? requestedId;
        private int? replyToId;
        private OutlookReplyToStatus replyToStatus;
        private TreeNode replyTarget;

        internal ConversationWindow(bool demo, TickerTheme theme, Action<MailPreview> openMessage, bool dark = false)
        {
            this.demo = demo;
            this.openMessage = openMessage;
            Text = demo ? "Переписка Outlook — демо" : "Переписка Outlook";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(790, 445);
            MinimumSize = new Size(488, 300);
            Font = interfaceFont;
            replyCaption.Font = openButton.Font = emphasisFont;

            var layout = new TableLayoutPanel
            {
                ColumnCount = 1, RowCount = 4, Dock = DockStyle.Fill, Padding = new Padding(16, 5, 16, 0)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(status, 0, 0);

            replyRow = new TableLayoutPanel
            {
                ColumnCount = 2, RowCount = 1, Dock = DockStyle.Fill, AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = Padding.Empty
            };
            replyRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            replyRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var replyContent = new Panel { Dock = DockStyle.Fill, MinimumSize = new Size(0, 32) };
            replyContent.Controls.Add(replyUnavailable);
            replyContent.Controls.Add(replyLink);
            replyRow.Controls.Add(replyCaption, 0, 0);
            replyRow.Controls.Add(replyContent, 1, 0);
            layout.Controls.Add(replyRow, 0, 1);

            var content = new Panel { Dock = DockStyle.Fill, Margin = Padding.Empty };
            content.Controls.Add(tree);
            content.Controls.Add(requestedMessage);
            layout.Controls.Add(content, 0, 2);

            var actions = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Dock = DockStyle.Fill,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = new Padding(0, 9, 0, 0), Padding = new Padding(0, 7, 0, 5)
            };
            actions.Controls.Add(openButton);
            actions.Controls.Add(closeButton);
            layout.Controls.Add(actions, 0, 3);
            Controls.Add(layout);

            tree.DrawNode += DrawNode;
            tree.AfterSelect += delegate { UpdateSelection(); };
            tree.NodeMouseDoubleClick += delegate(object sender, TreeNodeMouseClickEventArgs args)
            {
                if (args.Button == MouseButtons.Left &&
                    (tree.HitTest(args.Location).Location & TreeViewHitTestLocations.Label) != 0)
                    Open(args.Node);
            };
            tree.PreviewKeyDown += delegate(object sender, PreviewKeyDownEventArgs args)
            {
                if (args.KeyCode == Keys.Enter)
                    args.IsInputKey = true;
            };
            tree.KeyDown += delegate(object sender, KeyEventArgs args)
            {
                if (args.KeyData == Keys.Enter)
                {
                    args.SuppressKeyPress = true;
                    Open(tree.SelectedNode);
                }
            };
            replyLink.LinkClicked += delegate
            {
                if (replyTarget == null)
                    return;
                SelectNode(replyTarget);
                tree.Focus();
            };
            openButton.Click += delegate { Open(tree.SelectedNode); };
            closeButton.Click += delegate { Close(); };
            CancelButton = closeButton;

            InitializeNikaSChrome();
            ApplyTheme(theme, dark);
            SetTreeMetrics(DeviceDpi);
            SetState("Переписка для этого письма недоступна.");
            Populate(null);
        }

        internal void SetLoading(MailPreview selected)
        {
            requestedMessage.Text = selected == null ? "" : FormatMessage(selected);
            tips.SetToolTip(requestedMessage, requestedMessage.Text);
            SetState("Загрузка переписки Outlook…");
            Populate(null);
        }

        internal void SetConversation(OutlookConversationSnapshot snapshot)
        {
            Populate(snapshot);
            SetState(nodes.Count == 0 ? "Переписка для этого письма недоступна." :
                snapshot.IsPartial ? "Outlook вернул неполные данные." : "");
            if (nodes.Count > 0 && ContainsFocus)
                tree.Focus();
        }

        internal void SetError(string status)
        {
            SetState(string.IsNullOrWhiteSpace(status) ? "Не удалось загрузить переписку Outlook." : status);
            Populate(null);
        }

        private void SetState(string message)
        {
            status.Text = message;
            status.Visible = message.Length > 0;
            tips.SetToolTip(status, message);
        }

        private void Populate(OutlookConversationSnapshot snapshot)
        {
            requestedId = snapshot == null ? null : snapshot.SelectedId;
            replyToId = snapshot == null ? null : snapshot.ReplyToId;
            replyToStatus = snapshot == null ? OutlookReplyToStatus.None : snapshot.ReplyToStatus;
            tree.BeginUpdate();
            try
            {
                tree.Nodes.Clear();
                nodes.Clear();
                if (snapshot != null)
                {
                    foreach (OutlookConversationNode item in snapshot.Nodes)
                    {
                        if (item.Message == null || nodes.ContainsKey(item.Id))
                            continue;
                        string caption = FormatMessage(item.Message);
                        var node = new TreeNode(item.IsUnread ? "Непрочитано · " + caption : caption)
                        {
                            Name = item.Id.ToString(CultureInfo.InvariantCulture), Tag = item,
                            ToolTipText = caption, NodeFont = item.IsUnread ? emphasisFont : interfaceFont
                        };
                        TreeNode parent;
                        if (item.ParentId.HasValue && nodes.TryGetValue(item.ParentId.Value, out parent))
                            parent.Nodes.Add(node);
                        else
                            tree.Nodes.Add(node);
                        nodes.Add(item.Id, node);
                    }
                }

                tree.Visible = nodes.Count > 0;
                requestedMessage.Visible = nodes.Count == 0 && requestedMessage.Text.Length > 0;
                TreeNode selected;
                if (requestedId.HasValue && nodes.TryGetValue(requestedId.Value, out selected))
                    SelectNode(selected);
            }
            finally
            {
                tree.EndUpdate();
            }
            UpdateSelection();
        }

        private void SelectNode(TreeNode node)
        {
            for (TreeNode ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
                ancestor.Expand();
            tree.SelectedNode = node;
            node.EnsureVisible();
        }

        private void UpdateSelection()
        {
            TreeNode node = tree.SelectedNode;
            var item = node == null ? null : node.Tag as OutlookConversationNode;
            openButton.Enabled = !demo && openMessage != null && item != null &&
                !string.IsNullOrEmpty(item.Message.EntryId);
            replyTarget = node == null ? null : node.Parent;
            bool original = item != null && requestedId == item.Id;
            if (original)
            {
                replyTarget = null;
                if (replyToId.HasValue)
                    nodes.TryGetValue(replyToId.Value, out replyTarget);
            }

            bool canJump = replyTarget != null;
            bool unavailable = !canJump && original &&
                (replyToStatus == OutlookReplyToStatus.Unavailable || replyToId.HasValue);
            replyRow.Visible = canJump || unavailable;
            replyUnavailable.Visible = unavailable;
            replyLink.Visible = canJump;
            bool nativeRelation = canJump && (original ? replyToStatus == OutlookReplyToStatus.Outlook : !item.ParentFromHeader);
            replyCaption.Text = nativeRelation ? "Родитель в Outlook" : "Ответ на";
            if (canJump)
            {
                var parent = (OutlookConversationNode)replyTarget.Tag;
                replyLink.Text = FormatMessage(parent.Message);
                replyLink.AccessibleName = replyCaption.Text + " " + replyLink.Text;
                tips.SetToolTip(replyLink, replyLink.Text);
            }
        }

        private void Open(TreeNode node)
        {
            var item = node == null ? null : node.Tag as OutlookConversationNode;
            if (!demo && openMessage != null && item != null && !string.IsNullOrEmpty(item.Message.EntryId))
                openMessage(item.Message);
        }

        private static string FormatMessage(MailPreview mail)
        {
            string sender = OneLine(mail.Sender, "Отправитель не указан");
            string date = mail.Received == DateTime.MinValue ? "" : " · " + mail.Received.ToString("dd.MM.yyyy HH:mm");
            return sender + date + " · " + OneLine(mail.Subject, "(Без темы)");
        }

        private static string OneLine(string text, string fallback)
        {
            return string.IsNullOrWhiteSpace(text) ? fallback :
                text.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ').Trim();
        }

        internal void ApplyTheme(TickerTheme theme, bool dark)
        {
            this.theme = theme;
            this.dark = dark;
            bool highContrast = SystemInformation.HighContrast;
            bool styled = theme == TickerTheme.NikaS && !highContrast;
            bool useDark = dark && !highContrast;
            Color surface = highContrast ? SystemColors.Window : useDark ? DarkColors.Surface : NikaSColors.Surface;
            Color ink = highContrast ? SystemColors.WindowText : useDark ? DarkColors.Ink : NikaSColors.Ink;
            Color line = highContrast ? SystemColors.WindowText : useDark ? DarkColors.Border : NikaSColors.Border;
            BackColor = highContrast ? SystemColors.Control : useDark ? DarkColors.Canvas :
                styled ? NikaSColors.Surface : Color.FromArgb(245, 248, 251);
            ForeColor = ink;
            tree.BackColor = surface;
            tree.ForeColor = ink;
            tree.LineColor = highContrast ? ink : useDark ? DarkColors.Secondary : NikaSColors.Secondary;
            status.ForeColor = replyUnavailable.ForeColor = highContrast ? SystemColors.ControlText :
                useDark ? DarkColors.Secondary : NikaSColors.Secondary;
            replyLink.LinkColor = replyLink.VisitedLinkColor = replyLink.ActiveLinkColor = highContrast ? SystemColors.HotTrack :
                useDark ? Color.FromArgb(174, 207, 255) : Color.FromArgb(37, 99, 166);
            selectedFill = useDark ? DarkColors.Selected : styled ? NikaSColors.Selected : Color.FromArgb(219, 236, 250);
            selectedInk = ink;
            openButton.Styled = closeButton.Styled = styled || useDark;
            openButton.Dark = closeButton.Dark = useDark;
            ApplyNikaSChrome(styled, useDark, line);
            Invalidate(true);
        }

        private void DrawNode(object sender, DrawTreeNodeEventArgs args)
        {
            if (SystemInformation.HighContrast || args.Node != tree.SelectedNode || args.Bounds.Width <= 0)
            {
                args.DrawDefault = true;
                return;
            }

            using (var fill = new SolidBrush(selectedFill))
                args.Graphics.FillRectangle(fill, args.Bounds);
            TextRenderer.DrawText(args.Graphics, args.Node.Text, args.Node.NodeFont ?? tree.Font, args.Bounds,
                selectedInk, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix |
                TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter);
            if (tree.Focused)
                ControlPaint.DrawFocusRectangle(args.Graphics, args.Bounds, selectedInk, selectedFill);
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (replyRow != null)
                ApplyTheme(theme, dark);
        }

        protected override void OnDpiChanged(DpiChangedEventArgs args)
        {
            base.OnDpiChanged(args);
            if (tree != null)
                SetTreeMetrics(args.DeviceDpiNew);
        }

        private void SetTreeMetrics(int dpi)
        {
            tree.Indent = (int)Math.Round(22 * dpi / 96.0);
            tree.ItemHeight = (int)Math.Round(28 * dpi / 96.0);
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                tips.Dispose();
                interfaceFont.Dispose();
                emphasisFont.Dispose();
            }
        }
    }
}
