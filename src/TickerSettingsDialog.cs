using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed partial class TickerSettingsDialog : Form
    {
        internal enum PlacementAction { Current, Stretch, Reset }

        private const float PointsPerPixel = 0.75f;
        private readonly Action<Action<TickerFolder>> pickFolder;
        private TickerOptions draft;
        private readonly NikaSSettingsPages tabs = new NikaSSettingsPages { Dock = DockStyle.Fill };
        private readonly NikaSSettingsTabStrip tabStrip;
        private readonly TabPage displayTab;
        private readonly TabPage mailTab;
        private readonly TabPage foldersTab;
        private readonly TabPage addressesTab;
        private readonly TabPage cardAppearanceTab;
        private readonly TabPage outlookTab;
        private readonly Font tabFont;
        private readonly TableLayoutPanel footer;
        private Label fontHeading;
        private Label colorHeading;
        private readonly NikaSSettingsButton cancel = new NikaSSettingsButton
        {
            Text = "Отмена", AutoSize = true, DialogResult = DialogResult.Cancel
        };

        private readonly NikaSSettingsChoice theme = Choice("NikaS", "Классическое");
        private readonly NikaSSettingsChoice visibility = Choice("При непрочитанных", "Всегда", "Скрыта");
        private readonly NikaSSettingsChoice view = Choice("Компактный", "Подробный", "Одна строка");
        private readonly NikaSSettingsChoice doubleClick = Choice("Список непрочитанных", "Перейти к письму в Outlook");
        private readonly NikaSSettingsChoice placement = Choice("Текущие размер и положение", "На всю ширину экрана",
            "Сбросить размер и положение");
        private readonly NikaSSettingsChoice importance = Choice("Любой", "Низкий", "Обычный", "Высокий");
        private readonly NumericUpDown speed = Number(TickerOptions.MinimumSpeed, TickerOptions.MaximumSpeed);
        private readonly NumericUpDown transparency = Number(0, TickerLayout.MaximumTransparency);
        private readonly NumericUpDown minimumAge = Number(0, TickerOptions.MaximumAge);
        private readonly NumericUpDown maximumAge = Number(0, TickerOptions.MaximumAge);
        private readonly NikaSSettingsCheckBox alwaysOnTop = new NikaSSettingsCheckBox { Text = "Поверх окон", AutoSize = true };
        private readonly NikaSSettingsCheckBox autoDock = new NikaSSettingsCheckBox
        {
            Text = "Растягивать у верхнего и нижнего края экрана",
            AutoSize = true
        };
        private readonly CheckBox launchOutlook = new CheckBox { Text = "Загрузка", AutoSize = true };
        private readonly CheckBox keepOutlookRunning = new CheckBox { Text = "Удержание", AutoSize = true };
        private readonly CheckBox closeOutlookOnExit = new CheckBox { Text = "Выгрузка", AutoSize = true };
        private readonly ListBox folders = new ListBox
        {
            AccessibleName = "Исключённые папки",
            Dock = DockStyle.Fill,
            HorizontalScrollbar = true,
            IntegralHeight = false,
            FormattingEnabled = true
        };
        private readonly Button addFolder = new Button { Text = "Исключить папку", AutoSize = true };
        private readonly Button removeFolder = new Button { Text = "Убрать из списка", AutoSize = true };
        private readonly Button clearFolders = new Button { Text = "Очистить список", AutoSize = true };
        private readonly ListBox excludedSenders = new ListBox
        {
            AccessibleName = "Исключённые адреса отправителей",
            HorizontalScrollbar = true,
            IntegralHeight = false,
            Dock = DockStyle.Fill
        };
        private readonly ContextMenuStrip senderMenu = new ContextMenuStrip();
        private readonly TextBox senderAddress = new TextBox
        {
            AccessibleName = "Адрес отправителя",
            Anchor = AnchorStyles.Left | AnchorStyles.Right
        };
        private readonly Label senderAddressError = new Label { AutoSize = true, Visible = false };
        private readonly NikaSSettingsButton saveAddress = new NikaSSettingsButton
        {
            Text = "Сохранить",
            AutoSize = true,
            Padding = new Padding(9, 2, 9, 2)
        };
        private readonly Button addAddress = new Button
        {
            Text = "Добавить адрес…",
            AutoSize = true,
            Anchor = AnchorStyles.Left
        };
        private readonly Button removeAddress = new Button
        {
            Text = "Удалить адрес",
            AutoSize = true,
            Anchor = AnchorStyles.Right,
            Enabled = false
        };
        private readonly TableLayoutPanel addressEditor = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            Margin = new Padding(0, 5, 0, 7)
        };
        private readonly NikaSSettingsButton apply = new NikaSSettingsButton { Text = "ОК", AutoSize = true };
        private readonly NikaSSettingsButton restoreTab = new NikaSSettingsButton
        {
            Text = "По умолчанию",
            Kind = NikaSSettingsButtonKind.Text,
            AccessibleDescription = "Восстанавливает настройки открытой вкладки.",
            AutoSize = true
        };
        private readonly NikaSSettingsButton restoreAll = new NikaSSettingsButton
        {
            Text = "Всё по умолчанию", Kind = NikaSSettingsButtonKind.Text, AutoSize = true
        };
        private readonly NikaSSettingsButton[] cardFonts = new NikaSSettingsButton[MailMarquee.Roles.Length];
        private readonly NikaSSettingsButton[] cardColors = new NikaSSettingsButton[MailMarquee.Roles.Length];
        private readonly NikaSSettingsButton panelColor = MakeSwatch("Цвет — фон плашки");
        private readonly NikaSSettingsButton priorityColor = MakeSwatch("Цвет — полоса важного письма");
        private readonly NikaSSettingsCheckBox sampleImportant = new NikaSSettingsCheckBox
        {
            Text = "Важное письмо в примере", AutoSize = true, Checked = true
        };
        private readonly Panel sample = new Panel
        {
            AccessibleName = "Пример плашки письма",
            Dock = DockStyle.Top,
            Height = 95,
            Margin = new Padding(3, 4, 3, 3)
        };

        internal TickerOptions Result { get; private set; }
        internal int ResultTransparency { get; private set; }
        internal PlacementAction ResultPlacement { get; private set; }

        internal TickerSettingsDialog(TickerOptions current, int currentTransparency, bool demo,
            Action<Action<TickerFolder>> pickFolder, Font interfaceFont)
        {
            this.pickFolder = pickFolder;
            draft = current.Copy();
            Font = interfaceFont;
            tabFont = new Font(interfaceFont.FontFamily, 11f, FontStyle.Bold, GraphicsUnit.Point);
            Text = demo ? "Настройки почтовой строки — демо" : "Настройки почтовой строки";
            ClientSize = draft.Theme == TickerTheme.NikaS ? new Size(870, 642) : new Size(690, 545);
            MinimumSize = new Size(470, 370);
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = false;
            MinimizeBox = false;
            MaximizeBox = false;

            displayTab = BuildDisplayTab();
            mailTab = BuildMailTab();
            foldersTab = BuildFoldersTab();
            addressesTab = BuildAddressesTab();
            cardAppearanceTab = BuildCardAppearanceTab();
            outlookTab = BuildOutlookTab();
            tabs.TabPages.AddRange(new[] { displayTab, mailTab, foldersTab, addressesTab, cardAppearanceTab, outlookTab });
            tabs.Font = tabFont;
            tabs.Multiline = true;
            tabs.Padding = new Point(9, 7);
            tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
            tabs.DrawItem += DrawTab;
            tabs.SelectedIndexChanged += delegate
            {
                tabs.Invalidate();
                StyleApplyButton();
            };
            tabStrip = new NikaSSettingsTabStrip(tabs) { Dock = DockStyle.Top };
            settingsHeader = BuildSettingsHeader();

            restoreTab.Click += RestoreActiveTab;
            restoreAll.Click += RestoreAll;
            apply.Click += Apply;
            footer = BuildFooter();
            Controls.Add(tabs);
            Controls.Add(footer);
            Controls.Add(tabStrip);
            Controls.Add(settingsHeader);
            AcceptButton = apply;
            CancelButton = cancel;

            theme.SelectedIndexChanged += delegate
            {
                draft.Theme = theme.SelectedIndex == 1 ? TickerTheme.Classic : TickerTheme.NikaS;
                ApplyDialogTheme();
                RefreshCardAppearance();
            };
            LoadDraft(currentTransparency);
        }

        private TableLayoutPanel BuildFooter()
        {
            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Padding = new Padding(15, 8, 15, 8)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var resets = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, Margin = Padding.Empty };
            resets.Controls.Add(restoreTab);
            resets.Controls.Add(restoreAll);
            var commit = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Right,
                Margin = Padding.Empty, WrapContents = false };
            cancel.MinimumSize = new Size(94, 36);
            apply.MinimumSize = new Size(108, 36);
            apply.Font = tabFont;
            restoreTab.MinimumSize = restoreAll.MinimumSize = new Size(0, 34);
            commit.Controls.Add(cancel);
            commit.Controls.Add(apply);
            bar.Controls.Add(resets, 0, 0);
            bar.Controls.Add(commit, 1, 0);
            bar.Paint += (sender, args) =>
            {
                if (UsesNikaSPalette)
                    using (var rule = new Pen(NikaSColors.Border))
                        args.Graphics.DrawLine(rule, 0, 0, bar.ClientSize.Width, 0);
            };
            return bar;
        }

        private bool UsesNikaSPalette
        {
            get { return draft.Theme == TickerTheme.NikaS && !SystemInformation.HighContrast; }
        }

        private void ApplyDialogTheme()
        {
            bool useNikaS = draft.Theme == TickerTheme.NikaS;
            bool palette = UsesNikaSPalette;
            BackColor = palette ? NikaSColors.Surface : SystemColors.Control;
            ForeColor = palette ? NikaSColors.Ink : SystemColors.ControlText;
            ApplySettingsChrome(palette);
            tabs.Styled = palette;
            tabStrip.Visible = palette;
            footer.BackColor = palette ? NikaSColors.Surface : Color.Empty;
            foreach (TabPage page in tabs.TabPages)
            {
                page.BackColor = palette ? NikaSColors.Surface : Color.Empty;
                page.UseVisualStyleBackColor = !palette;
            }
            foreach (NikaSSettingsChoice choice in new[] { theme, visibility, view, doubleClick, placement, importance })
                choice.Styled = palette;
            fontHeading.BackColor = colorHeading.BackColor = palette ? NikaSColors.Canvas : Color.Transparent;
            alwaysOnTop.Styled = palette;
            autoDock.Styled = palette;

            addressEditor.Visible = useNikaS;
            removeAddress.Visible = useNikaS;
            addAddress.Visible = !useNikaS;
            senderAddressError.ForeColor = palette ? Color.FromArgb(151, 34, 31) : SystemColors.ControlText;
            saveAddress.Kind = NikaSSettingsButtonKind.Primary;
            saveAddress.Styled = palette;
            cancel.Styled = palette;
            restoreTab.Styled = palette;
            restoreAll.Styled = palette;
            foreach (NikaSSettingsButton font in cardFonts)
                font.Styled = palette;
            foreach (NikaSSettingsButton color in cardColors)
                color.Styled = palette;
            panelColor.Styled = palette;
            priorityColor.Styled = palette;
            sampleImportant.Styled = palette;
            StyleApplyButton();
            cardAppearanceTab.Invalidate(true);
            footer.Invalidate();
            tabs.Invalidate();
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (footer != null)
                ApplyDialogTheme();
        }

        private void StyleApplyButton()
        {
            bool useNikaS = draft.Theme == TickerTheme.NikaS;
            bool inlineEditor = useNikaS && tabs.SelectedTab == addressesTab;
            apply.Text = useNikaS && !inlineEditor ? "Сохранить" : "ОК";
            apply.Kind = inlineEditor ? NikaSSettingsButtonKind.Neutral : NikaSSettingsButtonKind.Primary;
            apply.Styled = UsesNikaSPalette;
        }

        private void DrawTab(object sender, DrawItemEventArgs args)
        {
            if (args.Index < 0 || args.Index >= tabs.TabCount)
                return;

            bool selected = args.Index == tabs.SelectedIndex;
            bool highContrast = SystemInformation.HighContrast;
            Color background = selected
                ? (highContrast ? SystemColors.Highlight : Color.FromArgb(30, 86, 155))
                : (highContrast ? SystemColors.Control : Color.FromArgb(240, 244, 249));
            Color foreground = selected
                ? (highContrast ? SystemColors.HighlightText : Color.White)
                : (highContrast ? SystemColors.ControlText : Color.FromArgb(30, 44, 60));
            using (var fill = new SolidBrush(background))
                args.Graphics.FillRectangle(fill, args.Bounds);
            TextRenderer.DrawText(args.Graphics, tabs.TabPages[args.Index].Text, tabFont, args.Bounds, foreground,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);

            if ((args.State & DrawItemState.Focus) != 0)
                ControlPaint.DrawFocusRectangle(args.Graphics, Rectangle.Inflate(args.Bounds, -4, -4),
                    foreground, background);
        }

        private TabPage BuildDisplayTab()
        {
            TableLayoutPanel table = MakeTable();
            table.Padding = new Padding(18, 12, 18, 12);
            theme.AccessibleName = "Оформление";
            AddWideRow(table, AppearanceHeading("Вид и поведение"));
            AddRow(table, theme.AccessibleName, theme);
            AddRow(table, "Показывать строку", visibility);
            AddRow(table, "Вид строки", view);
            AddRow(table, "Действие по двойному щелчку", doubleClick);
            AddWideRow(table, AppearanceHeading("Скорость и прозрачность"));
            AddRow(table, "Скорость, пикселей в секунду", speed);
            AddRow(table, "Прозрачность фона, %", transparency);
            AddWideRow(table, AppearanceHeading("Размер и положение"));
            AddWideRow(table, alwaysOnTop);
            AddWideRow(table, autoDock);
            placement.AccessibleName = "Размер и положение";
            AddWideRow(table, placement);
            return MakePage("Плашка", table);
        }

        private TabPage BuildMailTab()
        {
            TableLayoutPanel table = MakeTable();
            AddRow(table, "Приоритет", importance);
            AddRow(table, "Не моложе, минут", minimumAge);
            AddRow(table, "Не старше, минут", maximumAge);
            AddWideRow(table, new Label
            {
                Text = "0 в поле «Не старше» снимает ограничение по возрасту.",
                AutoSize = true,
                Margin = new Padding(3, 3, 3, 13)
            });
            return MakePage("Письма", table);
        }

        private TabPage BuildFoldersTab()
        {
            TableLayoutPanel table = MakeTable(fill: true);
            folders.Format += delegate(object sender, ListControlConvertEventArgs item)
            {
                var folder = item.ListItem as TickerFolder;
                if (folder != null)
                    item.Value = string.IsNullOrWhiteSpace(folder.Name) ? "Папка Outlook" : folder.Name;
            };
            folders.SelectedIndexChanged += delegate { RefreshFolderButtons(); };
            AddWideRow(table, new Label
            {
                Text = "Письма из этих папок и их подпапок скрываются.",
                AutoSize = true
            });
            AddWideRow(table, folders, expand: true);

            var folderButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = true };
            folderButtons.Controls.Add(addFolder);
            folderButtons.Controls.Add(removeFolder);
            folderButtons.Controls.Add(clearFolders);
            AddWideRow(table, folderButtons);
            addFolder.Enabled = pickFolder != null;
            addFolder.Click += AddOutlookFolder;
            removeFolder.Click += delegate
            {
                if (folders.SelectedIndex >= 0)
                    folders.Items.RemoveAt(folders.SelectedIndex);
                RefreshFolderButtons();
            };
            clearFolders.Click += delegate
            {
                folders.Items.Clear();
                RefreshFolderButtons();
            };
            return MakePage("Исключения папок", table);
        }

        private TabPage BuildAddressesTab()
        {
            TableLayoutPanel table = MakeTable(fill: true);
            AddWideRow(table, new Label
            {
                Text = "Письма от этих отправителей скрываются.",
                AutoSize = true
            });

            addressEditor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            addressEditor.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddWideRow(addressEditor, new Label { Text = senderAddress.AccessibleName, AutoSize = true });
            int entryRow = addressEditor.RowCount++;
            addressEditor.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            addressEditor.Controls.Add(senderAddress, 0, entryRow);
            addressEditor.Controls.Add(saveAddress, 1, entryRow);
            AddWideRow(addressEditor, senderAddressError);
            saveAddress.Click += delegate { SaveInlineAddress(); };
            senderAddress.TextChanged += delegate { senderAddressError.Visible = false; };
            AddWideRow(table, addressEditor);
            AddWideRow(table, excludedSenders, expand: true);

            addAddress.Click += AddExcludedAddress;
            AddWideRow(table, addAddress);
            removeAddress.Click += RemoveSelectedAddress;
            AddWideRow(table, removeAddress);

            senderMenu.Font = Font;
            senderMenu.Items.Add("Удалить", null, RemoveSelectedAddress);
            senderMenu.Opening += (sender, args) => args.Cancel = excludedSenders.SelectedIndex < 0;
            excludedSenders.ContextMenuStrip = senderMenu;
            excludedSenders.MouseDown += SelectAddressUnderPointer;
            excludedSenders.SelectedIndexChanged += delegate
            {
                removeAddress.Enabled = excludedSenders.SelectedIndex >= 0;
            };
            return MakePage("Исключения адресов", table);
        }

        protected override bool ProcessDialogKey(Keys keyData)
        {
            if (keyData == Keys.Enter && senderAddress.Focused)
            {
                SaveInlineAddress();
                return true;
            }
            return base.ProcessDialogKey(keyData);
        }

        private bool SaveInlineAddress()
        {
            string address = TickerOptions.NormalizeSenderAddress(senderAddress.Text, validateStructure: true);
            if (address == null)
            {
                tabs.SelectedTab = addressesTab;
                senderAddressError.Text = "Введите полный адрес, например name@example.com.";
                senderAddressError.Visible = true;
                senderAddress.Focus();
                senderAddress.SelectAll();
                return false;
            }

            SelectOrAddExcludedAddress(address);
            senderAddress.Clear();
            return true;
        }

        private void RemoveSelectedAddress(object sender, EventArgs args)
        {
            if (excludedSenders.SelectedIndex >= 0)
                excludedSenders.Items.RemoveAt(excludedSenders.SelectedIndex);
            removeAddress.Enabled = excludedSenders.SelectedIndex >= 0;
        }

        private void SelectAddressUnderPointer(object sender, MouseEventArgs args)
        {
            if (args.Button != MouseButtons.Right)
                return;

            int index = excludedSenders.IndexFromPoint(args.Location);
            excludedSenders.SelectedIndex = index >= 0 && excludedSenders.GetItemRectangle(index).Contains(args.Location)
                ? index : -1;
        }

        private void AddExcludedAddress(object sender, EventArgs args)
        {
            using (var dialog = new Form
            {
                Text = "Добавить адрес",
                Font = Font,
                ClientSize = new Size(420, 116),
                AutoScaleDimensions = new SizeF(96, 96),
                AutoScaleMode = AutoScaleMode.Dpi,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                ShowInTaskbar = false,
                MinimizeBox = false,
                MaximizeBox = false
            })
            {
                var input = new TextBox { AccessibleName = "Адрес отправителя", Dock = DockStyle.Fill };
                var save = new Button { Text = "Сохранить", AutoSize = true };
                var cancel = new Button { Text = "Отмена", AutoSize = true, DialogResult = DialogResult.Cancel };
                var actions = new FlowLayoutPanel
                {
                    Dock = DockStyle.Top, AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.RightToLeft
                };
                actions.Controls.Add(cancel);
                actions.Controls.Add(save);

                TableLayoutPanel table = MakeTable();
                AddWideRow(table, new Label { Text = input.AccessibleName, AutoSize = true });
                AddWideRow(table, input);
                AddWideRow(table, actions);
                dialog.Controls.Add(table);
                dialog.AcceptButton = save;
                dialog.CancelButton = cancel;
                dialog.ActiveControl = input;

                string address = null;
                save.Click += delegate
                {
                    address = TickerOptions.NormalizeSenderAddress(input.Text, validateStructure: true);
                    if (address == null)
                    {
                        MessageBox.Show(dialog, "Введите полный почтовый адрес. Например, name@example.com.",
                            dialog.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        input.Focus();
                        input.SelectAll();
                        return;
                    }

                    dialog.DialogResult = DialogResult.OK;
                };

                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    SelectOrAddExcludedAddress(address);
                    excludedSenders.Focus();
                }
            }
        }

        private void SelectOrAddExcludedAddress(string address)
        {
            for (int index = 0; index < excludedSenders.Items.Count; index++)
            {
                if (StringComparer.OrdinalIgnoreCase.Equals((string)excludedSenders.Items[index], address))
                {
                    excludedSenders.SelectedIndex = index;
                    return;
                }
            }

            excludedSenders.SelectedIndex = excludedSenders.Items.Add(address);
        }

        private TabPage BuildCardAppearanceTab()
        {
            var table = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Top,
                ColumnCount = 3,
                RowCount = 1,
                Margin = Padding.Empty
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            fontHeading = AppearanceHeading("Шрифт");
            colorHeading = AppearanceHeading("Цвет");
            table.Controls.Add(fontHeading, 1, 0);
            table.Controls.Add(colorHeading, 2, 0);
            table.CellPaint += DrawAppearanceCell;

            AddCardTextRow(table, MailMarquee.Role.Sender, "Отправитель");
            AddCardTextRow(table, MailMarquee.Role.Subject, "Тема");
            AddCardTextRow(table, MailMarquee.Role.Received, "Время получения");
            AddCardTextRow(table, MailMarquee.Role.Size, "Размер письма");
            AddCardTextRow(table, MailMarquee.Role.Recipient, "Кому");
            AddCardTextRow(table, MailMarquee.Role.Priority, "Отправитель важного письма");

            panelColor.Click += delegate { ChooseColor(draft.PanelColor, color => draft.PanelColor = color); };
            priorityColor.Click += delegate { ChooseColor(draft.PriorityColor, color => draft.PriorityColor = color); };
            AddAppearanceRow(table, "Фон плашки", null, panelColor);
            AddAppearanceRow(table, "Полоса важного письма", null, priorityColor);

            sampleImportant.CheckedChanged += delegate { sample.Invalidate(); };
            sample.VisibleChanged += delegate { if (sample.Visible) RefreshSample(); };
            sample.Paint += DrawSample;
            var previewHeader = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Top,
                Margin = new Padding(0, 10, 0, 2)
            };
            previewHeader.Controls.Add(AppearanceHeading("Предпросмотр"));
            sampleImportant.Margin = new Padding(12, 8, 3, 5);
            previewHeader.Controls.Add(sampleImportant);

            TableLayoutPanel content = MakeTable();
            content.Padding = new Padding(16, 14, 16, 8);
            sample.Margin = Padding.Empty;
            AddWideRow(content, table);
            AddWideRow(content, previewHeader);
            AddWideRow(content, sample);
            return MakePage("Шрифт и цвет", content);
        }

        private Label AppearanceHeading(string text)
        {
            return new Label { Text = text, AutoSize = true, Font = tabFont, Margin = new Padding(8, 6, 8, 6) };
        }

        private void DrawAppearanceCell(object sender, TableLayoutCellPaintEventArgs args)
        {
            if (!UsesNikaSPalette)
                return;

            Rectangle bounds = args.CellBounds;
            if (args.Row == 0)
                using (var fill = new SolidBrush(NikaSColors.Canvas))
                    args.Graphics.FillRectangle(fill, bounds);
            using (var rule = new Pen(NikaSColors.Border))
                args.Graphics.DrawLine(rule, bounds.Left, bounds.Bottom - 1, bounds.Right, bounds.Bottom - 1);
        }

        private void AddCardTextRow(TableLayoutPanel table, MailMarquee.Role role, string caption)
        {
            var font = new NikaSSettingsButton
            {
                Kind = NikaSSettingsButtonKind.Font,
                AccessibleName = "Шрифт — " + caption,
                AutoEllipsis = true,
                Dock = DockStyle.Fill,
                Height = 32,
                TextAlign = ContentAlignment.MiddleLeft,
                UseMnemonic = false
            };
            NikaSSettingsButton color = MakeSwatch("Цвет — " + caption);
            font.Click += delegate { ChooseFont(role); };
            color.Click += delegate { ChooseColor(draft.GetCardTextColor(role), picked => draft.SetCardTextColor(role, picked)); };
            cardFonts[(int)role] = font;
            cardColors[(int)role] = color;
            AddAppearanceRow(table, caption, font, color);
        }

        private static void AddAppearanceRow(TableLayoutPanel table, string caption, Button font, Button color)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(new Label
            {
                Text = caption, AutoSize = true, Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(8, 4, 8, 4)
            }, 0, row);
            if (font != null)
                table.Controls.Add(font, 1, row);
            table.Controls.Add(color, 2, row);
        }

        private static NikaSSettingsButton MakeSwatch(string accessibleName)
        {
            return new NikaSSettingsButton
            {
                Kind = NikaSSettingsButtonKind.Color, AccessibleName = accessibleName,
                Width = 88, Height = 32, UseVisualStyleBackColor = false
            };
        }

        private void ChooseFont(MailMarquee.Role role)
        {
            using (Font initial = draft.GetCardFont(role).Create(PointsPerPixel, GraphicsUnit.Point))
            using (var picker = new FontDialog
            {
                Font = initial,
                FontMustExist = true,
                MinSize = (int)Math.Floor(TickerOptions.MinimumCardFontSize * PointsPerPixel),
                MaxSize = (int)Math.Ceiling(TickerOptions.MaximumFontSize * PointsPerPixel)
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;

                Font selected = picker.Font;
                try
                {
                    float size = Math.Max(TickerOptions.MinimumCardFontSize, Math.Min(TickerOptions.MaximumFontSize,
                        selected.SizeInPoints / PointsPerPixel));
                    draft.SetCardFont(role, new MailCardFont(selected.Name, size, selected.Style));
                }
                finally
                {
                    if (!ReferenceEquals(selected, initial))
                        selected.Dispose();
                }
                RefreshCardAppearance();
            }
        }

        private void ChooseColor(Color current, Action<Color> setColor)
        {
            using (var picker = new ColorDialog { Color = current, FullOpen = true })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;
                setColor(picker.Color);
                RefreshCardAppearance();
            }
        }

        private TabPage BuildOutlookTab()
        {
            TableLayoutPanel table = MakeTable();
            AddOutlookOption(table, launchOutlook, "Открывать Outlook при следующем запуске тикера.");
            AddOutlookOption(table, keepOutlookRunning, "Открывать Outlook снова, если он работал и затем закрылся.");
            AddOutlookOption(table, closeOutlookOnExit, "При выходе из тикера попросить Outlook завершить работу.");
            return MakePage("Outlook", table);
        }

        private static void AddOutlookOption(TableLayoutPanel table, CheckBox checkbox, string description)
        {
            AddWideRow(table, checkbox);
            AddWideRow(table, new Label
            {
                Text = description,
                AutoSize = true,
                MaximumSize = new Size(390, 0),
                Margin = new Padding(23, 0, 3, 14)
            });
        }

        private void AddOutlookFolder(object sender, EventArgs args)
        {
            addFolder.Enabled = false;
            apply.Enabled = false;
            restoreTab.Enabled = false;
            restoreAll.Enabled = false;
            pickFolder(delegate(TickerFolder folder)
            {
                if (IsDisposed || Disposing)
                    return;
                addFolder.Enabled = true;
                apply.Enabled = true;
                restoreTab.Enabled = true;
                restoreAll.Enabled = true;
                if (folder == null)
                    return;

                for (int index = 0; index < folders.Items.Count; index++)
                {
                    if (TickerOptions.SameFolder(folder, (TickerFolder)folders.Items[index]))
                    {
                        folders.SelectedIndex = index;
                        return;
                    }
                }

                folders.SelectedIndex = folders.Items.Add(folder);
                RefreshFolderButtons();
            });
        }

        private void LoadDraft(int backgroundTransparency)
        {
            LoadDisplay(draft, backgroundTransparency);
            LoadMail(draft);
            LoadExcludedFolders(draft);
            LoadExcludedAddresses(draft);
            RefreshCardAppearance();
            LoadOutlook(draft);
        }

        private void LoadDisplay(TickerOptions values, int backgroundTransparency)
        {
            theme.SelectedIndex = values.Theme == TickerTheme.Classic ? 1 : 0;
            visibility.SelectedIndex = (int)values.Visibility;
            view.SelectedIndex = (int)values.View;
            doubleClick.SelectedIndex = (int)values.DoubleClick;
            speed.Value = values.Speed;
            transparency.Value = Math.Max(0, Math.Min(TickerLayout.MaximumTransparency, backgroundTransparency));
            alwaysOnTop.Checked = values.AlwaysOnTop;
            autoDock.Checked = values.AutoDock;
            placement.SelectedIndex = (int)PlacementAction.Current;
        }

        private void LoadMail(TickerOptions values)
        {
            importance.SelectedIndex = (int)values.Importance;
            minimumAge.Value = values.MinAgeMinutes;
            maximumAge.Value = values.MaxAgeMinutes;
        }

        private void LoadExcludedAddresses(TickerOptions values)
        {
            senderAddress.Clear();
            senderAddressError.Visible = false;
            excludedSenders.Items.Clear();
            if (values.ExcludedSenderAddresses != null)
                excludedSenders.Items.AddRange(values.ExcludedSenderAddresses);
        }

        private void LoadExcludedFolders(TickerOptions values)
        {
            folders.Items.Clear();
            if (values.ExcludedFolders != null)
                folders.Items.AddRange(values.ExcludedFolders);
            RefreshFolderButtons();
        }

        private void LoadOutlook(TickerOptions values)
        {
            launchOutlook.Checked = values.LaunchOutlook;
            keepOutlookRunning.Checked = values.KeepOutlookRunning;
            closeOutlookOnExit.Checked = values.CloseOutlookOnExit;
        }

        private void RestoreActiveTab(object sender, EventArgs args)
        {
            var defaults = new TickerOptions();
            TabPage active = tabs.SelectedTab;
            if (active == displayTab)
                LoadDisplay(defaults, new TickerLayout().Transparency);
            else if (active == mailTab)
                LoadMail(defaults);
            else if (active == foldersTab)
                LoadExcludedFolders(defaults);
            else if (active == addressesTab)
                LoadExcludedAddresses(defaults);
            else if (active == cardAppearanceTab)
            {
                draft.ResetCardAppearance();
                RefreshCardAppearance();
            }
            else if (active == outlookTab)
                LoadOutlook(defaults);
        }

        private void RestoreAll(object sender, EventArgs args)
        {
            DialogResult confirmation = MessageBox.Show(this,
                "Сбросить настройки всех вкладок, включая исключения папок и адресов?\n\n" +
                "Восстановленные настройки вступят в силу после сохранения.",
                "Сброс всех настроек", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (confirmation != DialogResult.OK)
                return;

            draft = new TickerOptions();
            LoadDraft(new TickerLayout().Transparency);
        }

        private void Apply(object sender, EventArgs args)
        {
            if (maximumAge.Value != 0 && minimumAge.Value > maximumAge.Value)
            {
                tabs.SelectedTab = mailTab;
                MessageBox.Show(this, "Минимальный возраст письма должен быть меньше максимального или равен ему.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                minimumAge.Focus();
                return;
            }
            if (draft.Theme == TickerTheme.NikaS && !string.IsNullOrWhiteSpace(senderAddress.Text) &&
                !SaveInlineAddress())
                return;
            draft.Visibility = (TickerVisibility)visibility.SelectedIndex;
            draft.View = (TickerView)view.SelectedIndex;
            draft.DoubleClick = (TickerDoubleClick)doubleClick.SelectedIndex;
            draft.Importance = (TickerImportance)importance.SelectedIndex;
            draft.Speed = (int)speed.Value;
            draft.MinAgeMinutes = (int)minimumAge.Value;
            draft.MaxAgeMinutes = (int)maximumAge.Value;
            draft.AlwaysOnTop = alwaysOnTop.Checked;
            draft.AutoDock = autoDock.Checked;
            draft.LaunchOutlook = launchOutlook.Checked;
            draft.KeepOutlookRunning = keepOutlookRunning.Checked;
            draft.CloseOutlookOnExit = closeOutlookOnExit.Checked;
            draft.ExcludedSenderAddresses = new string[excludedSenders.Items.Count];
            excludedSenders.Items.CopyTo(draft.ExcludedSenderAddresses, 0);
            draft.ExcludedFolders = new TickerFolder[folders.Items.Count];
            for (int index = 0; index < folders.Items.Count; index++)
                draft.ExcludedFolders[index] = (TickerFolder)folders.Items[index];

            Result = draft;
            ResultTransparency = (int)transparency.Value;
            ResultPlacement = (PlacementAction)placement.SelectedIndex;
            DialogResult = DialogResult.OK;
        }

        private void RefreshFolderButtons()
        {
            clearFolders.Enabled = folders.Items.Count > 0;
            removeFolder.Enabled = folders.SelectedIndex >= 0;
        }

        private void RefreshCardAppearance()
        {
            foreach (MailMarquee.Role role in MailMarquee.Roles)
            {
                int index = (int)role;
                MailCardFont font = draft.GetCardFont(role);
                string description = font.Family + ", " + (font.Size * PointsPerPixel).ToString("0.##", CultureInfo.CurrentCulture) + " пт";
                if ((font.Style & FontStyle.Bold) != 0)
                    description += ", полужирный";
                if ((font.Style & FontStyle.Italic) != 0)
                    description += ", курсив";
                if ((font.Style & FontStyle.Underline) != 0)
                    description += ", подчёркнутый";
                if ((font.Style & FontStyle.Strikeout) != 0)
                    description += ", зачёркнутый";
                cardFonts[index].Text = description;
                cardFonts[index].AccessibleDescription = description;
                RefreshSwatch(cardColors[index], draft.GetCardTextColor(role));
            }

            RefreshSwatch(panelColor, draft.PanelColor);
            RefreshSwatch(priorityColor, draft.PriorityColor);
            if (sample.Visible)
                RefreshSample();
        }

        private void RefreshSample()
        {
            float scale = sample.DeviceDpi / 96f;
            float textHeight = 0;
            foreach (MailMarquee.Role role in MailMarquee.Roles)
                using (Font font = draft.GetCardFont(role).Create(scale))
                    textHeight = Math.Max(textHeight, font.GetHeight(96f));
            sample.Height = (int)Math.Ceiling(Math.Max(95 * scale, 3 * (textHeight + 2 * scale) + 18 * scale));
            sample.Invalidate();
        }

        private static void RefreshSwatch(Button swatch, Color color)
        {
            swatch.BackColor = color;
            int brightness = 299 * color.R + 587 * color.G + 114 * color.B;
            swatch.ForeColor = brightness < 128000 ? Color.White : Color.Black;
            swatch.Text = string.Format(CultureInfo.InvariantCulture, "#{0:X2}{1:X2}{2:X2}", color.R, color.G, color.B);
            swatch.AccessibleDescription = swatch.Text;
        }

        private void DrawSample(object sender, PaintEventArgs paint)
        {
            Graphics graphics = paint.Graphics;
            bool palette = UsesNikaSPalette;
            graphics.Clear(palette ? NikaSColors.Surface : draft.PanelColor);
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            float scale = graphics.DpiX / 96f;
            int margin = (int)Math.Round(4 * scale);
            Rectangle card = Rectangle.Inflate(sample.ClientRectangle, -margin, -margin);
            bool important = sampleImportant.Checked;
            MailMarquee.Role senderRole = important ? MailMarquee.Role.Priority : MailMarquee.Role.Sender;
            if (palette && card.Width > 1 && card.Height > 1)
                DrawNikaSPreviewFrame(graphics, card, important, scale);
            else
                MailCardAppearance.Draw(graphics, card, important ? TickerImportance.High : TickerImportance.Normal,
                    draft.PriorityColor, scale, 255, draft.Theme == TickerTheme.NikaS);
            using (Font senderFont = draft.GetCardFont(senderRole).Create(scale))
            using (Font subjectFont = draft.GetCardFont(MailMarquee.Role.Subject).Create(scale))
            using (Font receivedFont = draft.GetCardFont(MailMarquee.Role.Received).Create(scale))
            using (Font sizeFont = draft.GetCardFont(MailMarquee.Role.Size).Create(scale))
            using (Font recipientFont = draft.GetCardFont(MailMarquee.Role.Recipient).Create(scale))
            using (StringFormat format = StringFormat.GenericTypographic)
            {
                format.FormatFlags = StringFormatFlags.NoWrap;
                format.LineAlignment = StringAlignment.Center;
                format.Trimming = StringTrimming.EllipsisCharacter;
                float lineHeight = Math.Max(Math.Max(senderFont.GetHeight(96f), receivedFont.GetHeight(96f)),
                    Math.Max(Math.Max(subjectFont.GetHeight(96f), sizeFont.GetHeight(96f)), recipientFont.GetHeight(96f))) + 2 * scale;
                float x = card.Left + 21 * scale;
                float width = Math.Max(0, card.Width - 33 * scale);
                float y = card.Top + Math.Max(0, (card.Height - 3 * lineHeight) / 2);
                var row = new RectangleF(x, y, width, lineHeight);
                RectangleF main = DrawSampleSuffix(graphics, format, MailMarquee.Role.Received, receivedFont, "14:25", row, scale);
                DrawSampleText(graphics, format, senderRole, senderFont, important ? "!  Ирина Петрова" : "Ирина Петрова", main);

                row.Y += lineHeight;
                main = DrawSampleSuffix(graphics, format, MailMarquee.Role.Size, sizeFont, "24 КБ", row, scale);
                DrawSampleText(graphics, format, MailMarquee.Role.Subject, subjectFont, "Согласование комплекта документов", main);

                row.Y += lineHeight;
                DrawSampleText(graphics, format, MailMarquee.Role.Recipient, recipientFont, "Кому: Алексей Смирнов", row);
            }
        }

        private void DrawNikaSPreviewFrame(Graphics graphics, Rectangle card, bool important, float scale)
        {
            var bounds = new RectangleF(card.X + 0.5f, card.Y + 0.5f, card.Width - 1, card.Height - 1);
            Color accent = important ? draft.PriorityColor : Color.FromArgb(33, 125, 141);
            using (var shape = NikaSSettingsGeometry.Rounded(bounds, 8 * scale))
            using (var background = new SolidBrush(draft.PanelColor))
            using (var stripe = new SolidBrush(accent))
            using (var border = new Pen(NikaSColors.Border))
            {
                graphics.FillPath(background, shape);
                GraphicsState state = graphics.Save();
                graphics.SetClip(shape, CombineMode.Intersect);
                graphics.FillRectangle(stripe, card.X, card.Y, 6 * scale, card.Height);
                graphics.Restore(state);
                graphics.DrawPath(border, shape);
            }
        }

        private RectangleF DrawSampleSuffix(Graphics graphics, StringFormat format, MailMarquee.Role role, Font font,
            string value, RectangleF row, float scale)
        {
            float width = Math.Min(row.Width, (float)Math.Ceiling(graphics.MeasureString(value, font, PointF.Empty, format).Width) + 2 * scale);
            DrawSampleText(graphics, format, role, font, value, new RectangleF(row.Right - width, row.Y, width, row.Height));
            row.Width = Math.Max(0, row.Width - width - 16 * scale);
            return row;
        }

        private void DrawSampleText(Graphics graphics, StringFormat format, MailMarquee.Role role, Font font,
            string value, RectangleF bounds)
        {
            if (bounds.Width > 0)
                using (var ink = new SolidBrush(draft.GetCardTextColor(role)))
                    graphics.DrawString(value, font, ink, bounds, format);
        }

        private static NikaSSettingsChoice Choice(params string[] labels)
        {
            var control = new NikaSSettingsChoice
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill,
                MaximumSize = new Size(430, 0)
            };
            control.Items.AddRange(labels);
            return control;
        }

        private static NumericUpDown Number(int minimum, int maximum)
        {
            return new NumericUpDown { Minimum = minimum, Maximum = maximum, Width = 110, ThousandsSeparator = true };
        }

        private static TableLayoutPanel MakeTable(bool fill = false)
        {
            var table = new TableLayoutPanel
            {
                AutoSize = !fill, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = fill ? DockStyle.Fill : DockStyle.Top,
                Padding = new Padding(10), ColumnCount = 2
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            return table;
        }

        private static void AddRow(TableLayoutPanel table, string caption, Control input)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(RowLabel(caption), 0, row);
            table.Controls.Add(input, 1, row);
        }

        private static Label RowLabel(string caption)
        {
            return new Label { Text = caption, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 12, 6) };
        }

        private static void AddWideRow(TableLayoutPanel table, Control child, bool expand = false)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(expand ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
            table.Controls.Add(child, 0, row);
            table.SetColumnSpan(child, table.ColumnCount);
        }

        private TabPage MakePage(string caption, Control content)
        {
            var tab = new TabPage(caption) { AutoScroll = true, Font = Font };
            tab.Controls.Add(content);
            return tab;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                senderMenu.Dispose();
                tabFont.Dispose();
            }
        }
    }
}
