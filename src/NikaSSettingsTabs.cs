using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class NikaSSettingsPages : TabControl
    {
        private bool styled;

        internal bool Styled
        {
            get { return styled; }
            set
            {
                if (styled == value)
                    return;

                styled = value;
                TabStop = !value;
                if (SelectedTab != null)
                    SelectedTab.Bounds = DisplayRectangle;
                PerformLayout();
                Invalidate(true);
            }
        }

        public override Rectangle DisplayRectangle
        {
            get { return styled ? ClientRectangle : base.DisplayRectangle; }
        }
    }

    internal sealed class NikaSSettingsTabStrip : FlowLayoutPanel
    {
        private readonly TabControl pages;
        private readonly TabButton[] buttons;
        private bool dark;

        internal NikaSSettingsTabStrip(TabControl pages)
        {
            this.pages = pages;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Dock = DockStyle.Top;
            BackColor = NikaSColors.Surface;
            Font = pages.Font;
            AccessibleRole = AccessibleRole.PageTabList;
            AccessibleName = "Разделы настроек";
            Padding = new Padding(12, 0, 12, 1);

            SuspendLayout();
            buttons = new TabButton[pages.TabCount];
            for (int index = 0; index < buttons.Length; index++)
            {
                TabPage page = pages.TabPages[index];
                var button = new TabButton { Text = page.Text };
                button.Click += delegate { pages.SelectedTab = page; };
                buttons[index] = button;
                Controls.Add(button);
            }
            pages.SelectedIndexChanged += OnSelectionChanged;
            OnSelectionChanged(pages, EventArgs.Empty);
            ResumeLayout();
        }

        internal bool Dark
        {
            get { return dark; }
            set
            {
                if (dark == value)
                    return;
                dark = value;
                BackColor = dark ? DarkColors.Surface : NikaSColors.Surface;
                foreach (TabButton button in buttons)
                    button.Dark = dark;
                Invalidate(true);
            }
        }

        protected override void OnPaintBackground(PaintEventArgs args)
        {
            base.OnPaintBackground(args);
            using (var rule = new Pen(dark ? DarkColors.Border : NikaSColors.Border))
                args.Graphics.DrawLine(rule, Padding.Left, ClientSize.Height - 1,
                    ClientSize.Width - Padding.Right, ClientSize.Height - 1);
        }

        protected override bool ProcessCmdKey(ref Message message, Keys keyData)
        {
            int current = Array.FindIndex(buttons, button => button.Focused);
            if (current < 0)
                return base.ProcessCmdKey(ref message, keyData);

            int next;
            switch (keyData)
            {
                case Keys.Left:
                case Keys.Up:
                case Keys.Control | Keys.Shift | Keys.Tab:
                    next = (current + buttons.Length - 1) % buttons.Length;
                    break;
                case Keys.Right:
                case Keys.Down:
                case Keys.Control | Keys.Tab:
                    next = (current + 1) % buttons.Length;
                    break;
                case Keys.Home:
                    next = 0;
                    break;
                case Keys.End:
                    next = buttons.Length - 1;
                    break;
                default:
                    return base.ProcessCmdKey(ref message, keyData);
            }

            pages.SelectedIndex = next;
            buttons[next].Focus();
            return true;
        }

        private void OnSelectionChanged(object sender, EventArgs args)
        {
            for (int index = 0; index < buttons.Length; index++)
                buttons[index].Selected = pages.SelectedIndex == index;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                pages.SelectedIndexChanged -= OnSelectionChanged;
            base.Dispose(disposing);
        }

        private sealed class TabButton : Button
        {
            private static readonly Color SelectedFill = Color.FromArgb(0xFF, 0xF2, 0xC8);
            private bool selected;

            internal bool Dark { get; set; }

            internal TabButton()
            {
                AutoSize = true;
                AutoSizeMode = AutoSizeMode.GrowAndShrink;
                Margin = Padding.Empty;
                TabStop = false;
                FlatStyle = FlatStyle.Flat;
                UseMnemonic = false;
                SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
            }

            internal bool Selected
            {
                get { return selected; }
                set
                {
                    if (selected == value)
                        return;
                    selected = value;
                    TabStop = value;
                    Invalidate();
                    AccessibilityNotifyClients(AccessibleEvents.StateChange, -1);
                }
            }

            public override Size GetPreferredSize(Size proposedSize)
            {
                Size text = TextRenderer.MeasureText(Text, Font, Size.Empty,
                    TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
                return new Size(text.Width + ScalePixels(20), Math.Max(text.Height + ScalePixels(12), ScalePixels(38)));
            }

            protected override void OnPaint(PaintEventArgs args)
            {
                Rectangle bounds = ClientRectangle;
                Graphics graphics = args.Graphics;
                Color surface = Dark ? DarkColors.Surface : NikaSColors.Surface;
                Color ink = Dark ? DarkColors.Ink : NikaSColors.Ink;
                graphics.Clear(surface);
                if (selected)
                {
                    int arc = ScalePixels(14);
                    if (bounds.Width >= arc && bounds.Height >= arc)
                    {
                        graphics.SmoothingMode = SmoothingMode.AntiAlias;
                        using (var shape = new GraphicsPath())
                        using (var fill = new SolidBrush(Dark ? DarkColors.Selected : SelectedFill))
                        {
                            shape.AddArc(0, 0, arc, arc, 180, 90);
                            shape.AddArc(bounds.Right - arc, 0, arc, arc, 270, 90);
                            shape.AddLine(bounds.Right, bounds.Bottom, 0, bounds.Bottom);
                            shape.CloseFigure();
                            graphics.FillPath(fill, shape);
                        }
                    }
                    int underline = ScalePixels(3);
                    using (var accent = new SolidBrush(NikaSColors.Action))
                        graphics.FillRectangle(accent, 0, bounds.Bottom - underline, bounds.Width, underline);
                }

                TextRenderer.DrawText(graphics, Text, Font, bounds, ink,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
                if (Focused && ShowFocusCues)
                {
                    Rectangle focus = Rectangle.Inflate(bounds, -ScalePixels(4), -ScalePixels(4));
                    if (Dark)
                        ControlPaint.DrawFocusRectangle(graphics, focus, ink, selected ? DarkColors.Selected : surface);
                    else
                        ControlPaint.DrawFocusRectangle(graphics, focus);
                }
            }

            private int ScalePixels(int pixels)
            {
                return (int)Math.Round(pixels * DeviceDpi / 96f);
            }

            protected override AccessibleObject CreateAccessibilityInstance()
            {
                return new TabAccessibility(this);
            }

            private sealed class TabAccessibility : ControlAccessibleObject
            {
                private readonly TabButton button;

                internal TabAccessibility(TabButton button) : base(button)
                {
                    this.button = button;
                }

                public override AccessibleRole Role { get { return AccessibleRole.PageTab; } }
                public override AccessibleStates State
                {
                    get
                    {
                        return base.State | AccessibleStates.Selectable |
                            (button.Selected ? AccessibleStates.Selected : AccessibleStates.None);
                    }
                }
                public override string Name { get { return button.AccessibleName ?? button.Text; } set { button.AccessibleName = value; } }
                public override string DefaultAction { get { return "Открыть"; } }
                public override void DoDefaultAction() { button.PerformClick(); }
            }
        }
    }
}
