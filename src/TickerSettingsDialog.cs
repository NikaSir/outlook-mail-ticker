using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class TickerSettingsDialog : Form
    {
        internal enum PlacementAction { Current, Stretch, Reset }

        private readonly Action<Action<TickerFolder>> pickFolder;
        private TickerOptions draft;
        private readonly TabControl tabs = new TabControl { Dock = DockStyle.Fill };
        private readonly TabPage displayTab;
        private readonly TabPage mailTab;
        private readonly TabPage foldersTab;
        private readonly TabPage addressesTab;
        private readonly TabPage colorsTab;
        private readonly TabPage outlookTab;
        private readonly Font tabFont;

        private readonly ComboBox visibility = Choice("При непрочитанных", "Всегда", "Скрыта");
        private readonly ComboBox view = Choice("Компактный", "Подробный", "Одна строка");
        private readonly ComboBox doubleClick = Choice("Список непрочитанных", "Перейти к письму в Outlook");
        private readonly ComboBox placement = Choice("Текущие размер и положение", "На всю ширину экрана",
            "Сбросить размер и положение");
        private readonly ComboBox importance = Choice("Любой", "Низкий", "Обычный", "Высокий");
        private readonly NumericUpDown speed = Number(TickerOptions.MinimumSpeed, TickerOptions.MaximumSpeed);
        private readonly NumericUpDown transparency = Number(0, TickerLayout.MaximumTransparency);
        private readonly NumericUpDown minimumAge = Number(0, TickerOptions.MaximumAge);
        private readonly NumericUpDown maximumAge = Number(0, TickerOptions.MaximumAge);
        private readonly CheckBox alwaysOnTop = new CheckBox { Text = "Поверх окон", AutoSize = true };
        private readonly CheckBox autoDock = new CheckBox
        {
            Text = "Растягивать у верхнего и нижнего края экрана",
            AutoSize = true
        };
        private readonly CheckBox launchOutlook = new CheckBox { Text = "Загрузка", AutoSize = true };
        private readonly CheckBox keepOutlookRunning = new CheckBox { Text = "Удержание", AutoSize = true };
        private readonly CheckBox closeOutlookOnExit = new CheckBox { Text = "Выгрузка", AutoSize = true };
        private readonly Button fontButton = new Button { AutoSize = true };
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
        private readonly Button apply = new Button { Text = "ОК", AutoSize = true };
        private readonly Button restoreTab = new Button
        {
            Text = "По умолчанию",
            AccessibleDescription = "Восстанавливает настройки открытой вкладки.",
            AutoSize = true
        };
        private readonly Button restoreAll = new Button { Text = "Всё по умолчанию", AutoSize = true };
        private readonly Button[] swatches = new Button[5];
        private readonly Panel sample = new Panel { Dock = DockStyle.Top, Height = 82, Margin = new Padding(3, 10, 3, 3) };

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
            ClientSize = new Size(690, 485);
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
            colorsTab = BuildColorsTab();
            outlookTab = BuildOutlookTab();
            tabs.TabPages.AddRange(new[] { displayTab, mailTab, foldersTab, addressesTab, colorsTab, outlookTab });
            tabs.Font = tabFont;
            tabs.Multiline = true;
            tabs.Padding = new Point(9, 7);
            tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
            tabs.DrawItem += DrawTab;
            tabs.SelectedIndexChanged += delegate { tabs.Invalidate(); };

            var cancel = new Button { Text = "Отмена", AutoSize = true, DialogResult = DialogResult.Cancel };
            restoreTab.Click += RestoreActiveTab;
            restoreAll.Click += RestoreAll;
            apply.Click += Apply;
            var footer = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(8, 7, 8, 7),
                WrapContents = false
            };
            footer.Controls.Add(cancel);
            footer.Controls.Add(apply);
            footer.Controls.Add(restoreAll);
            footer.Controls.Add(restoreTab);
            Controls.Add(tabs);
            Controls.Add(footer);
            AcceptButton = apply;
            CancelButton = cancel;

            LoadDraft(currentTransparency);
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
            AddRow(table, "Показывать строку", visibility);
            AddRow(table, "Вид строки", view);
            AddRow(table, "Действие по двойному щелчку", doubleClick);
            AddRow(table, "Скорость, пикселей в секунду", speed);
            AddRow(table, "Прозрачность фона, %", transparency);
            AddRow(table, "Шрифт", fontButton);

            fontButton.Click += delegate
            {
                using (Font font = CreateSampleFont(FontStyle.Regular))
                using (var picker = new FontDialog { Font = font, FontMustExist = true, MinSize = 7, MaxSize = 20, ShowEffects = false })
                {
                    if (picker.ShowDialog(this) != DialogResult.OK)
                        return;
                    draft.FontFamily = picker.Font.Name;
                    draft.FontSize = Math.Max(TickerOptions.MinimumFontSize, Math.Min(TickerOptions.MaximumFontSize,
                        (int)Math.Round(picker.Font.SizeInPoints / 0.75f)));
                    RefreshFont();
                }
            };
            AddWideRow(table, alwaysOnTop);
            AddWideRow(table, autoDock);
            placement.AccessibleName = "Размер и положение";
            AddWideRow(table, new Label { Text = placement.AccessibleName, AutoSize = true });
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
            AddWideRow(table, excludedSenders, expand: true);

            var addAddress = new Button { Text = "Добавить адрес…", AutoSize = true, Anchor = AnchorStyles.Left };
            addAddress.Click += AddExcludedAddress;
            AddWideRow(table, addAddress);

            senderMenu.Font = Font;
            senderMenu.Items.Add("Удалить", null, delegate
            {
                if (excludedSenders.SelectedIndex >= 0)
                    excludedSenders.Items.RemoveAt(excludedSenders.SelectedIndex);
            });
            senderMenu.Opening += (sender, args) => args.Cancel = excludedSenders.SelectedIndex < 0;
            excludedSenders.ContextMenuStrip = senderMenu;
            excludedSenders.MouseDown += SelectAddressUnderPointer;
            return MakePage("Исключения адресов", table);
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

        private TabPage BuildColorsTab()
        {
            TableLayoutPanel table = MakeTable();
            var labels = new[] { "Фон", "Отправитель", "Тема", "Размер и время", "Высокий приоритет" };
            for (int index = 0; index < labels.Length; index++)
            {
                int colorIndex = index;
                var swatch = new Button { Width = 110, Height = 30, UseVisualStyleBackColor = false };
                swatch.AccessibleName = labels[index];
                swatch.Click += delegate
                {
                    using (var picker = new ColorDialog { Color = ColorAt(colorIndex), FullOpen = true })
                    {
                        if (picker.ShowDialog(this) != DialogResult.OK)
                            return;
                        SetColor(colorIndex, picker.Color);
                        RefreshColors();
                    }
                };
                swatches[index] = swatch;
                AddRow(table, labels[index], swatch);
            }

            sample.Paint += DrawSample;
            AddWideRow(table, sample);
            return MakePage("Цвета", table);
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
            LoadColors(draft);
            LoadOutlook(draft);
        }

        private void LoadDisplay(TickerOptions values, int backgroundTransparency)
        {
            visibility.SelectedIndex = (int)values.Visibility;
            view.SelectedIndex = (int)values.View;
            doubleClick.SelectedIndex = (int)values.DoubleClick;
            speed.Value = values.Speed;
            transparency.Value = Math.Max(0, Math.Min(TickerLayout.MaximumTransparency, backgroundTransparency));
            alwaysOnTop.Checked = values.AlwaysOnTop;
            autoDock.Checked = values.AutoDock;
            placement.SelectedIndex = (int)PlacementAction.Current;
            draft.FontFamily = values.FontFamily;
            draft.FontSize = values.FontSize;
            RefreshFont();
        }

        private void LoadMail(TickerOptions values)
        {
            importance.SelectedIndex = (int)values.Importance;
            minimumAge.Value = values.MinAgeMinutes;
            maximumAge.Value = values.MaxAgeMinutes;
        }

        private void LoadExcludedAddresses(TickerOptions values)
        {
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

        private void LoadColors(TickerOptions values)
        {
            draft.PanelColor = values.PanelColor;
            draft.SenderColor = values.SenderColor;
            draft.SubjectColor = values.SubjectColor;
            draft.MetadataColor = values.MetadataColor;
            draft.PriorityColor = values.PriorityColor;
            RefreshColors();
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
            else if (active == colorsTab)
                LoadColors(defaults);
            else if (active == outlookTab)
                LoadOutlook(defaults);
        }

        private void RestoreAll(object sender, EventArgs args)
        {
            DialogResult confirmation = MessageBox.Show(this,
                "Сбросить настройки всех вкладок, включая исключения папок и адресов?\n\n" +
                "Чтобы сохранить изменения, нажмите «ОК» в окне настроек.",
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

        private void RefreshFont()
        {
            fontButton.Text = draft.FontFamily + ", " + draft.FontSize.ToString(CultureInfo.CurrentCulture) + " пикс.";
            sample.Invalidate();
        }

        private void RefreshColors()
        {
            for (int index = 0; index < swatches.Length; index++)
            {
                Color color = ColorAt(index);
                swatches[index].BackColor = color;
                swatches[index].ForeColor = color.GetBrightness() < 0.5 ? Color.White : Color.Black;
                swatches[index].Text = string.Format(CultureInfo.InvariantCulture, "#{0:X2}{1:X2}{2:X2}", color.R, color.G, color.B);
            }

            sample.Invalidate();
        }

        private void DrawSample(object sender, PaintEventArgs paint)
        {
            Graphics graphics = paint.Graphics;
            graphics.Clear(draft.PanelColor);
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = graphics.DpiX / 96f;
            int margin = (int)Math.Round(4 * scale);
            Rectangle card = Rectangle.Inflate(sample.ClientRectangle, -margin, -margin);
            MailCardAppearance.Draw(graphics, card, TickerImportance.High, draft.PriorityColor, scale, 255);
            using (Font font = CreateSampleFont(FontStyle.Regular, MailCardAppearance.DetailFontRatio))
            using (Font emphasis = CreateSampleFont(FontStyle.Bold))
            {
                const TextFormatFlags flags = TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix;
                int lineHeight = (int)Math.Ceiling(emphasis.GetHeight(graphics) + 2 * scale);
                int x = card.Left + (int)Math.Round(21 * scale);
                int right = card.Right - (int)Math.Round(12 * scale);
                int y = card.Top + (card.Height - 2 * lineHeight) / 2;
                int timeWidth = TextRenderer.MeasureText(graphics, "14:25", font, Size.Empty, flags).Width;
                TextRenderer.DrawText(graphics, "Ирина Петрова", font,
                    new Rectangle(x, y, Math.Max(0, right - x - timeWidth - margin), lineHeight),
                    MailCardAppearance.TextColor(draft.SenderColor), flags);
                TextRenderer.DrawText(graphics, "14:25", font,
                    new Rectangle(right - timeWidth, y, timeWidth, lineHeight),
                    MailCardAppearance.TextColor(draft.MetadataColor), flags);
                TextRenderer.DrawText(graphics, "Согласование комплекта документов", emphasis,
                    new Rectangle(x, y + lineHeight, Math.Max(0, right - x), lineHeight),
                    MailCardAppearance.TextColor(draft.SubjectColor), flags);
            }
        }

        private Font CreateSampleFont(FontStyle style, float sizeRatio = 1f)
        {
            float points = draft.FontSize * 0.75f * sizeRatio;
            try { return new Font(draft.FontFamily, points, style); }
            catch (ArgumentException) { return new Font(FontFamily.GenericSansSerif, points, style); }
        }

        private Color ColorAt(int index)
        {
            switch (index)
            {
                case 0: return draft.PanelColor;
                case 1: return draft.SenderColor;
                case 2: return draft.SubjectColor;
                case 3: return draft.MetadataColor;
                default: return draft.PriorityColor;
            }
        }

        private void SetColor(int index, Color color)
        {
            switch (index)
            {
                case 0: draft.PanelColor = color; break;
                case 1: draft.SenderColor = color; break;
                case 2: draft.SubjectColor = color; break;
                case 3: draft.MetadataColor = color; break;
                default: draft.PriorityColor = color; break;
            }
        }

        private static ComboBox Choice(params string[] labels)
        {
            var control = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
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
            var label = new Label { Text = caption, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 12, 6) };
            table.Controls.Add(label, 0, row);
            table.Controls.Add(input, 1, row);
        }

        private static void AddWideRow(TableLayoutPanel table, Control child, bool expand = false)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(expand ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
            table.Controls.Add(child, 0, row);
            table.SetColumnSpan(child, 2);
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
