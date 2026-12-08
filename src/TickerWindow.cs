using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class TickerWindow : Form
    {
        private enum GrabMode { None, Move, LeftEdge, RightEdge }

        private const int TextImageBudget = 2 * 1024 * 1024;
        private const int TextImageLimit = 128;
        private const int BadgeSize = 23;
        private const int DefaultDpi = 96;
        private const int WmDpiChanged = 0x02E0;
        private const string DemoCaption = "Демо";
        private static readonly Color BadgeColor = Color.FromArgb(26, 83, 106);
        private static readonly IntPtr PerMonitorV2 = new IntPtr(-4);

        private readonly bool demo;
        private readonly TickerLayout layout;
        private readonly LayeredSurface surface = new LayeredSurface();
        private readonly Action<Graphics> paintLayeredFrame;
        private readonly StringFormat textFormat;
        private readonly StringFormat countFormat;
        private readonly ToolTip toolTip;
        private readonly Timer clickTimer;
        private readonly Bitmap measuringBitmap;
        private readonly Graphics measuringGraphics;
        private readonly Dictionary<string, Bitmap>[,] textImages =
            new Dictionary<string, Bitmap>[3, Enum.GetValues(typeof(MailMarquee.Role)).Length];
        private readonly SolidBrush senderInk = new SolidBrush(Color.White);
        private readonly SolidBrush subjectInk = new SolidBrush(Color.White);
        private readonly SolidBrush metadataInk = new SolidBrush(Color.White);
        private readonly SolidBrush priorityInk = new SolidBrush(Color.White);
        private readonly SolidBrush captionInk = new SolidBrush(Color.White);
        private readonly SolidBrush captionHalo = new SolidBrush(Color.White);
        private readonly SolidBrush countBackground = new SolidBrush(BadgeColor);
        private readonly Pen outline = new Pen(Color.FromArgb(75, 156, 179, 197));
        private readonly Pen grip = new Pen(Color.FromArgb(225, 144, 174, 193));

        private bool useLayered = LayeredSurface.IsSupported;
        private TickerOptions options;
        private MailMarquee marquee;
        private int currentDpi;
        private int deferredDpi;
        private IntPtr dpiContext;
        private float scale;
        private Bitmap badge;
        private Bitmap staleBadge;
        private Font countFont;
        private Font textFont;
        private Font detailFont;
        private float textHeight;
        private float detailHeight;
        private int textImageCount;
        private int textImageBytes;
        private int textImagePanelHeight;
        private int textPadding;
        private int demoCaptionWidth;
        private int countWidth;
        private string countText = "";
        private bool mailStale;
        private MailPreview[] messages;
        private string emptyCaption = "";
        private GrabMode grab;
        private bool moved;
        private Point downPoint;
        private Rectangle originalBounds;
        private MailPreview pressedMessage;
        private bool clickQueued;
        private bool doubleClick;
        private Point clickPoint;
        private MailPreview queuedMessage;
        private bool layoutSaveFailed;

        internal event Action<MailPreview> OpenRequested;
        internal event Action<MailPreview> DoubleClickRequested;
        internal event Action<Exception> LayoutSaveFailed;

        internal static TickerWindow Create(bool demo, TickerOptions options)
        {
            using (DpiScope.EnterPerMonitor())
                return new TickerWindow(demo, options);
        }

        private TickerWindow(bool demo, TickerOptions options)
        {
            this.demo = demo;
            layout = TickerLayout.Load(demo);
            Text = demo ? "Почта Outlook — демо" : "Почта Outlook";
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.None;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer, true);

            this.options = options;
            using (Graphics desktop = Graphics.FromHwnd(IntPtr.Zero))
                currentDpi = (int)Math.Round(desktop.DpiX);
            paintLayeredFrame = graphics => DrawFrame(graphics, true);
            textFormat = (StringFormat)StringFormat.GenericTypographic.Clone();
            textFormat.FormatFlags = StringFormatFlags.NoWrap | StringFormatFlags.MeasureTrailingSpaces;
            countFormat = new StringFormat(StringFormatFlags.NoWrap)
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center
            };
            measuringBitmap = new Bitmap(1, 1);
            measuringGraphics = Graphics.FromImage(measuringBitmap);
            measuringGraphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            ApplyDpiResources(currentDpi);
            toolTip = new ToolTip { InitialDelay = 500, ReshowDelay = 125, AutoPopDelay = 12000 };
            toolTip.SetToolTip(this, "Перетащите плашку. Потяните за край, чтобы изменить ширину.");
            clickTimer = new Timer { Interval = SystemInformation.DoubleClickTime };
            clickTimer.Tick += (sender, args) => OpenPendingClick();
            AccessibleName = Text;

            ApplyColors();
            TopMost = options.AlwaysOnTop;
            Rectangle initial = layout.SavedBounds ?? DefaultPlacement();
            Bounds = FitHeight(initial);
            UpdateMarqueeWidth();
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                const int toolWindow = 0x00000080;
                CreateParams parameters = base.CreateParams;
                parameters.ExStyle |= toolWindow;
                if (useLayered)
                    parameters.ExStyle |= LayeredSurface.ExtendedStyle;
                return parameters;
            }
        }

        protected override void CreateHandle()
        {
            // Only the custom-drawn ticker uses per-monitor DPI. Restore the thread context for other windows.
            using (DpiScope awareness = DpiScope.EnterPerMonitor())
            {
                dpiContext = awareness.Applied ? PerMonitorV2 : IntPtr.Zero;
                base.CreateHandle();
                if (dpiContext != IntPtr.Zero)
                    ApplyMonitorDpi((int)GetDpiForWindow(Handle), Bounds);
            }
        }

        protected override void SetVisibleCore(bool value)
        {
            using (new DpiScope(dpiContext))
                base.SetVisibleCore(value);
        }

        protected override void WndProc(ref Message message)
        {
            if (message.Msg == WmDpiChanged && dpiContext != IntPtr.Zero && marquee != null && !Disposing)
            {
                int dpi = (int)(message.WParam.ToInt64() & 0xFFFF);
                if (IsDragging)
                {
                    // Finish using the original geometry while the mouse is captured.
                    deferredDpi = dpi;
                }
                else if (message.LParam != IntPtr.Zero)
                {
                    var bounds = (DpiRect)Marshal.PtrToStructure(message.LParam, typeof(DpiRect));
                    ApplyMonitorDpi(dpi, Rectangle.FromLTRB(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom));
                }
                message.Result = IntPtr.Zero;
                return;
            }

            base.WndProc(ref message);
        }

        internal MailPreview Leading { get { return marquee.Leading; } }
        internal bool IsDragging { get { return grab != GrabMode.None; } }
        internal bool PointerOver
        {
            get
            {
                using (new DpiScope(dpiContext))
                    return Bounds.Contains(Cursor.Position);
            }
        }
        internal int Transparency { get { return layout.Transparency; } }
        private int BadgeLeft { get { return ScalePixels(14); } }
        private int CountLeft { get { return BadgeLeft + badge.Width + ScalePixels(5); } }
        private int CountHeight { get { return ScalePixels(22); } }
        private int LabelLeft
        {
            get { return (countWidth == 0 ? BadgeLeft + badge.Width : CountLeft + countWidth) + ScalePixels(7); }
        }
        private int ContentLeft { get { return LabelLeft + (demo ? demoCaptionWidth + ScalePixels(10) : 0); } }
        private int ContentRight { get { return ScalePixels(15); } }
        private int ContentWidth { get { return Math.Max(0, ClientSize.Width - ContentLeft - ContentRight); } }
        private int CardInset { get { return ScalePixels(4); } }
        private int MinimumWidth { get { return ScalePixels(225); } }
        private float LineHeight { get { return textHeight + ScalePixels(2); } }
        private int RowCount
        {
            get
            {
                if (options.View == TickerView.SingleLine)
                    return 1;
                return options.View == TickerView.Compact ? 2 : 3;
            }
        }
        private int PanelHeight
        {
            get { return Math.Max(ScalePixels(40), (int)Math.Ceiling(RowCount * LineHeight) + ScalePixels(18)); }
        }

        internal void SetMessages(MailPreview[] messages)
        {
            this.messages = messages;
            string label = messages == null ? "" : messages.Length.ToString();
            bool countChanged = label != countText;
            if (countChanged)
            {
                countText = label;
                MeasureCount();
                UpdateMailDescription();
                UpdateMarqueeWidth();
            }
            using (new DpiScope(dpiContext))
            {
                Point pointer = Cursor.Position;
                bool pointerOver = Bounds.Contains(pointer);
                marquee.SetMessages(messages, options.View, Measure, !pointerOver && !IsDragging);
                if (Visible && !IsDragging && pointerOver)
                    UpdatePointer(PointToClient(pointer));
            }
        }

        internal void SetEmptyCaption(string caption)
        {
            if (emptyCaption == caption)
                return;
            emptyCaption = caption ?? "";
            if (!marquee.HasMessages)
                RenderFrame();
        }

        internal void SetMailStale(bool stale)
        {
            if (mailStale == stale)
                return;

            mailStale = stale;
            UpdateMailDescription();
            using (new DpiScope(dpiContext))
            {
                Point pointer = Cursor.Position;
                if (Visible && !IsDragging && Bounds.Contains(pointer))
                    UpdatePointer(PointToClient(pointer));
            }
            RenderFrame();
        }

        private void UpdateMailDescription()
        {
            string description = countText.Length == 0 ? "" : "Непрочитанных писем: " + countText;
            if (mailStale)
                description = countText.Length == 0 ? "Outlook долго не отвечает." :
                    description + Environment.NewLine + "Данные Outlook устарели.";
            AccessibleDescription = description;
        }

        internal void ApplyOptions(TickerOptions updated)
        {
            bool fontChanged = options.FontSize != updated.FontSize ||
                !string.Equals(options.FontFamily, updated.FontFamily, StringComparison.OrdinalIgnoreCase);
            bool layoutChanged = fontChanged || options.View != updated.View;
            bool inkChanged = options.SenderColor.ToArgb() != updated.SenderColor.ToArgb() ||
                options.SubjectColor.ToArgb() != updated.SubjectColor.ToArgb() ||
                options.MetadataColor.ToArgb() != updated.MetadataColor.ToArgb() ||
                options.PriorityColor.ToArgb() != updated.PriorityColor.ToArgb();
            bool colorsChanged = inkChanged || options.PanelColor.ToArgb() != updated.PanelColor.ToArgb();

            options = updated;
            if (fontChanged)
                ApplyFonts();
            if (colorsChanged)
                ApplyColors();
            if (TopMost != options.AlwaysOnTop)
                TopMost = options.AlwaysOnTop;
            if (layoutChanged || inkChanged)
                ClearTextImages();

            if (layoutChanged)
            {
                marquee.SetMessages(messages, options.View, Measure, false, fontChanged);
                using (new DpiScope(dpiContext))
                {
                    Rectangle placement = FitHeight(Bounds);
                    if (placement != Bounds)
                    {
                        SetPlacement(placement);
                        return;
                    }
                }
            }
            if (layoutChanged || colorsChanged)
                RenderFrame();
        }

        private void ApplyMonitorDpi(int dpi, Rectangle bounds)
        {
            if (dpi <= 0 || dpi == currentDpi || measuringGraphics == null)
                return;

            RebuildDpiContent(dpi);
            ApplyDpiPlacement(FitHeight(bounds));
        }

        private void RebuildDpiContent(int dpi)
        {
            ApplyDpiResources(dpi);
            marquee.SetMessages(messages, options.View, Measure, false);
            ClearTextImages();
        }

        private void ApplyDpiPlacement(Rectangle placement)
        {
            if (placement != Bounds)
                SetPlacement(placement);
            else
            {
                UpdateMarqueeWidth();
                RenderFrame();
            }
        }

        private void ApplyDpiResources(int dpi)
        {
            currentDpi = dpi;
            scale = dpi / (float)DefaultDpi;
            if (badge != null)
                badge.Dispose();
            if (staleBadge != null)
                staleBadge.Dispose();
            if (countFont != null)
                countFont.Dispose();

            int badgePixels = ScalePixels(BadgeSize);
            badge = CreateEnvelopeBadge(badgePixels, false);
            staleBadge = CreateEnvelopeBadge(badgePixels, true);
            countFont = new Font("Segoe UI", 13 * scale, FontStyle.Bold, GraphicsUnit.Pixel);
            marquee = new MailMarquee(ScalePixels(8), ScalePixels(16), ScalePixels(21), ScalePixels(12));
            ApplyFonts();
            MeasureCount();
        }

        private void MeasureCount()
        {
            countWidth = 0;
            if (countText.Length == 0)
                return;

            int labelWidth = (int)Math.Ceiling(measuringGraphics.MeasureString(countText, countFont, PointF.Empty,
                countFormat).Width);
            countWidth = Math.Max(CountHeight, labelWidth + ScalePixels(12));
        }

        private void ApplyFonts()
        {
            Font replacement;
            try
            {
                using (var family = new FontFamily(options.FontFamily))
                {
                    FontStyle style = family.IsStyleAvailable(FontStyle.Bold) ? FontStyle.Bold : FontStyle.Regular;
                    replacement = new Font(family, Math.Max(1f, options.FontSize * scale), style, GraphicsUnit.Pixel);
                }
            }
            catch (ArgumentException)
            {
                replacement = new Font("Segoe UI", Math.Max(1f, options.FontSize * scale),
                    FontStyle.Bold, GraphicsUnit.Pixel);
            }
            if (textFont != null)
                textFont.Dispose();
            if (detailFont != null)
                detailFont.Dispose();
            textFont = replacement;
            using (FontFamily family = textFont.FontFamily)
                detailFont = new Font(family, Math.Max(1f, textFont.Size * MailCardAppearance.DetailFontRatio),
                    family.IsStyleAvailable(FontStyle.Regular) ? FontStyle.Regular : textFont.Style, GraphicsUnit.Pixel);
            textHeight = textFont.GetHeight(96f);
            detailHeight = detailFont.GetHeight(96f);
            demoCaptionWidth = demo ? Measure(DemoCaption, MailMarquee.Role.Metadata) : 0;
            textPadding = Math.Max(3, (int)Math.Ceiling(textFont.Size));
        }

        private void ApplyColors()
        {
            senderInk.Color = MailCardAppearance.TextColor(options.SenderColor);
            subjectInk.Color = MailCardAppearance.TextColor(options.SubjectColor);
            metadataInk.Color = MailCardAppearance.TextColor(options.MetadataColor);
            priorityInk.Color = MailCardAppearance.TextColor(options.PriorityColor);
            bool darkPanel = options.PanelColor.GetBrightness() < 0.45f;
            captionInk.Color = darkPanel ? Color.White : metadataInk.Color;
            captionHalo.Color = darkPanel ? Color.FromArgb(230, 9, 14, 23) : Color.FromArgb(230, 255, 255, 255);
        }

        internal void Advance(long elapsedMs)
        {
            if (marquee.HasMessages && marquee.Advance(elapsedMs * options.Speed * scale / 1000d))
                RenderFrame();
        }

        internal void ChangeTransparency(int value)
        {
            layout.Transparency = value;
            SaveLayout();
            RenderFrame();
        }

        internal void StretchToScreen()
        {
            using (new DpiScope(dpiContext))
            {
                Rectangle area = PlacementArea(Screen.FromRectangle(Bounds));
                Rectangle fullWidth = new Rectangle(area.Left, Top, area.Width, Height);
                SetPlacement(TickerLayout.Fit(area, fullWidth, MinimumWidth));
                SavePlacement();
            }
        }

        internal void ResetPlacement()
        {
            using (new DpiScope(dpiContext))
            {
                int primaryDpi = dpiContext == IntPtr.Zero ? currentDpi : (int)GetDpiForSystem();
                if (primaryDpi > 0 && primaryDpi != currentDpi)
                {
                    RebuildDpiContent(primaryDpi);
                    ApplyDpiPlacement(DefaultPlacement());
                }
                else
                    SetPlacement(DefaultPlacement());
                SavePlacement();
            }
        }

        internal void FitToScreen()
        {
            if (!IsDragging)
            {
                using (new DpiScope(dpiContext))
                    SetPlacement(TickerLayout.Fit(PlacementArea(Screen.FromRectangle(Bounds)), Bounds, MinimumWidth));
            }
        }

        internal void RenderFrame()
        {
            if (!Visible || !IsHandleCreated)
                return;

            if (useLayered)
            {
                using (new DpiScope(dpiContext))
                {
                    if (surface.Present(Handle, Bounds, paintLayeredFrame))
                        return;
                }

                useLayered = false;
                surface.Dispose();
                UpdateStyles();
            }

            Invalidate();
        }

        protected override void OnPaintBackground(PaintEventArgs paint)
        {
            // The frame paints the full client area in both modes.
        }

        protected override void OnPaint(PaintEventArgs paint)
        {
            if (!useLayered)
                DrawFrame(paint.Graphics, false);
        }

        private void DrawFrame(Graphics graphics, bool translucent)
        {
            int alpha = translucent ? (int)Math.Round(255 * (100 - layout.Transparency) / 100.0) : 255;
            graphics.Clear(Color.FromArgb(alpha, options.PanelColor));
            int width = ClientSize.Width;
            int height = ClientSize.Height;
            if (width <= 0 || height <= 0)
                return;

            graphics.DrawRectangle(outline, 0, 0, width - 1, height - 1);
            int center = height / 2;
            int gripInset = ScalePixels(6);
            int gripSpan = ScalePixels(7);
            graphics.DrawLine(grip, gripInset, center - gripSpan, gripInset, center + gripSpan);
            graphics.DrawLine(grip, width - 1 - gripInset, center - gripSpan,
                width - 1 - gripInset, center + gripSpan);

            Rectangle envelope = BadgeBounds;
            DrawBitmap(graphics, mailStale ? staleBadge : badge, envelope.Left, envelope.Top);
            graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            if (countWidth > 0)
                DrawUnreadCount(graphics);
            float lineY = (height - detailHeight) / 2;
            if (demo)
                DrawCaption(graphics, DemoCaption, LabelLeft, lineY, translucent);

            GraphicsState state = graphics.Save();
            graphics.SetClip(new Rectangle(ContentLeft, 0, ContentWidth, height));
            if (marquee.HasMessages)
            {
                if (textImagePanelHeight != height)
                {
                    ClearTextImages();
                    textImagePanelHeight = height;
                }
                float lineHeight = LineHeight;
                float firstLineY = (height - RowCount * lineHeight) / 2;
                int contentLeft = ContentLeft;
                int inset = CardInset;
                int cardAlpha = 224 + alpha * 31 / 255;
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                marquee.Draw(ContentWidth, textPadding,
                    (importance, x, cardWidth) => MailCardAppearance.Draw(graphics,
                        new Rectangle(contentLeft + x, inset, cardWidth, height - 2 * inset),
                        importance, options.PriorityColor, scale, cardAlpha),
                    (text, x, row, role, measuredWidth) =>
                    {
                        float roleHeight = role == MailMarquee.Role.Subject ? textHeight : detailHeight;
                        float y = firstLineY + row * lineHeight + (lineHeight - roleHeight) / 2;
                        DrawScrollingText(graphics, text, contentLeft + x, y, row, role, measuredWidth);
                    });
            }
            else if (emptyCaption.Length != 0)
            {
                DrawCaption(graphics, emptyCaption, ContentLeft, lineY, translucent);
            }
            graphics.Restore(state);
        }

        private Rectangle BadgeBounds
        {
            get { return new Rectangle(BadgeLeft, (ClientSize.Height - badge.Height) / 2, badge.Width, badge.Height); }
        }

        private Rectangle CountBounds
        {
            get
            {
                int height = CountHeight;
                return new Rectangle(CountLeft, (ClientSize.Height - height) / 2, countWidth, height);
            }
        }

        private void DrawUnreadCount(Graphics graphics)
        {
            Rectangle bounds = CountBounds;
            int diameter = bounds.Height;
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.FillEllipse(countBackground, bounds.Left, bounds.Top, diameter, diameter);
            if (bounds.Width > diameter)
            {
                graphics.FillRectangle(countBackground, bounds.Left + diameter / 2, bounds.Top,
                    bounds.Width - diameter, diameter);
                graphics.FillEllipse(countBackground, bounds.Right - diameter, bounds.Top, diameter, diameter);
            }
            graphics.DrawString(countText, countFont, Brushes.White, bounds, countFormat);
        }

        private Brush TextBrush(MailMarquee.Role role)
        {
            switch (role)
            {
                case MailMarquee.Role.Priority: return priorityInk;
                case MailMarquee.Role.Sender: return senderInk;
                case MailMarquee.Role.Metadata: return metadataInk;
                default: return subjectInk;
            }
        }

        private void DrawScrollingText(Graphics graphics, string text, int x, float y, int row,
            MailMarquee.Role role, int measuredWidth)
        {
            Font font = FontFor(role);
            int top = (int)Math.Floor(y);
            Dictionary<string, Bitmap> images = textImages[row, (int)role];
            if (images == null)
                textImages[row, (int)role] = images = new Dictionary<string, Bitmap>(StringComparer.Ordinal);

            Bitmap image;
            if (!images.TryGetValue(text, out image))
            {
                int width = measuredWidth + 2 * textPadding;
                int height = (int)Math.Ceiling(textHeight) + 2 * textPadding + 1;
                int imageBytes = width * height * 4;
                if (imageBytes > TextImageBudget)
                {
                    DrawText(graphics, text, x, y, font, TextBrush(role));
                    return;
                }
                if (textImageBytes + imageBytes > TextImageBudget || textImageCount == TextImageLimit)
                    ClearTextImages();

                image = new Bitmap(width, height, PixelFormat.Format32bppPArgb);
                try
                {
                    using (Graphics textGraphics = Graphics.FromImage(image))
                    {
                        textGraphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                        DrawText(textGraphics, text, textPadding, textPadding + (y - top), font, TextBrush(role));
                    }
                    images.Add(text, image);
                }
                catch
                {
                    image.Dispose();
                    throw;
                }
                textImageCount++;
                textImageBytes += imageBytes;
            }

            DrawBitmap(graphics, image, x - textPadding, top - textPadding);
        }

        private void ClearTextImages()
        {
            foreach (Dictionary<string, Bitmap> images in textImages)
            {
                if (images == null)
                    continue;
                foreach (Bitmap image in images.Values)
                    image.Dispose();
                images.Clear();
            }
            textImageCount = 0;
            textImageBytes = 0;
        }

        private static Bitmap CreateEnvelopeBadge(int size, bool stale)
        {
            var image = new Bitmap(size, size, PixelFormat.Format32bppPArgb);
            using (Graphics graphics = Graphics.FromImage(image))
            using (var body = new GraphicsPath())
            using (var outline = new Pen(BadgeColor, 1.7f) { LineJoin = LineJoin.Round })
            {
                float scale = (float)size / BadgeSize;
                graphics.ScaleTransform(scale, scale);
                graphics.SmoothingMode = SmoothingMode.AntiAlias;

                body.AddArc(1.5f, 4.5f, 4, 4, 180, 90);
                body.AddArc(17.5f, 4.5f, 4, 4, 270, 90);
                body.AddArc(17.5f, 14.5f, 4, 4, 0, 90);
                body.AddArc(1.5f, 14.5f, 4, 4, 90, 90);
                body.CloseFigure();
                graphics.FillPath(Brushes.White, body);
                graphics.DrawPath(outline, body);
                graphics.DrawLines(outline, new[]
                {
                    new PointF(2.4f, 6.2f), new PointF(11.5f, 13f), new PointF(20.6f, 6.2f)
                });
                if (stale)
                {
                    using (var warning = new SolidBrush(Color.FromArgb(153, 66, 0)))
                    {
                        graphics.FillEllipse(Brushes.White, 11.5f, 11.5f, 11.5f, 11.5f);
                        graphics.FillEllipse(warning, 12f, 12f, 10.5f, 10.5f);
                        graphics.FillRectangle(Brushes.White, 16.4f, 14f, 1.7f, 4f);
                        graphics.FillEllipse(Brushes.White, 16.4f, 19f, 1.7f, 1.7f);
                    }
                }
            }
            return image;
        }

        private static void DrawBitmap(Graphics graphics, Bitmap image, int x, int y)
        {
            var destination = new Rectangle(x, y, image.Width, image.Height);
            var source = new Rectangle(Point.Empty, image.Size);
            graphics.DrawImage(image, destination, source, GraphicsUnit.Pixel);
        }

        private void DrawText(Graphics graphics, string text, int x, float y, Font font, Brush brush)
        {
            graphics.DrawString(text, font, brush, new PointF(x, y), textFormat);
        }

        private void DrawCaption(Graphics graphics, string text, int x, float y, bool translucent)
        {
            if (translucent && layout.Transparency >= 50)
            {
                DrawText(graphics, text, x - 1, y + 1, detailFont, captionHalo);
                DrawText(graphics, text, x + 1, y + 1, detailFont, captionHalo);
            }
            DrawText(graphics, text, x, y, detailFont, captionInk);
        }

        private Font FontFor(MailMarquee.Role role)
        {
            return role == MailMarquee.Role.Subject ? textFont : detailFont;
        }

        private int Measure(string text, MailMarquee.Role role)
        {
            return (int)Math.Ceiling(measuringGraphics.MeasureString(text, FontFor(role), PointF.Empty, textFormat).Width);
        }

        private int ScalePixels(int value)
        {
            return (int)Math.Round(value * scale);
        }

        private static Rectangle PlacementArea(Screen screen)
        {
            Rectangle work = screen.WorkingArea;
            return new Rectangle(screen.Bounds.Left, work.Top, screen.Bounds.Width, work.Height);
        }

        private Rectangle DefaultPlacement()
        {
            return TickerLayout.DefaultBounds(Screen.FromPoint(Point.Empty).WorkingArea,
                ScalePixels(580), PanelHeight, ScalePixels(12));
        }

        private Rectangle FitHeight(Rectangle previous)
        {
            Rectangle area = PlacementArea(Screen.FromRectangle(previous));
            bool nearBottom = previous.Bottom >= area.Bottom - ScalePixels(24);
            int y = nearBottom ? previous.Bottom - PanelHeight : previous.Top;
            return TickerLayout.Fit(area, new Rectangle(previous.X, y, previous.Width, PanelHeight), MinimumWidth);
        }

        private void UpdateMarqueeWidth()
        {
            marquee.SetViewportWidth(ContentWidth);
        }

        private void SetPlacement(Rectangle placement)
        {
            if (placement == Bounds)
                return;
            Bounds = placement;
            UpdateMarqueeWidth();
            RenderFrame();
        }

        private void SavePlacement()
        {
            layout.SavedBounds = Bounds;
            SaveLayout();
        }

        private void SaveLayout()
        {
            Exception error;
            if (layout.TrySave(demo, out error))
            {
                layoutSaveFailed = false;
                return;
            }

            if (!layoutSaveFailed)
            {
                layoutSaveFailed = true;
                if (LayoutSaveFailed != null)
                    LayoutSaveFailed(error);
            }
        }

        private GrabMode ModeAt(int x)
        {
            int gripWidth = ScalePixels(12);
            if (x < gripWidth)
                return GrabMode.LeftEdge;
            return x >= ClientSize.Width - gripWidth ? GrabMode.RightEdge : GrabMode.Move;
        }

        protected override void OnMouseDown(MouseEventArgs mouse)
        {
            base.OnMouseDown(mouse);
            if (mouse.Button != MouseButtons.Left)
                return;

            grab = ModeAt(mouse.X);
            downPoint = Cursor.Position;
            originalBounds = Bounds;
            moved = false;
            pressedMessage = grab == GrabMode.Move ? CardAt(mouse.Location) : null;
            doubleClick = false;
            if (clickQueued)
            {
                Size tolerance = SystemInformation.DoubleClickSize;
                doubleClick = grab == GrabMode.Move &&
                    Math.Abs(downPoint.X - clickPoint.X) <= Math.Max(1, tolerance.Width / 2) &&
                    Math.Abs(downPoint.Y - clickPoint.Y) <= Math.Max(1, tolerance.Height / 2);
                if (doubleClick)
                    clickTimer.Stop();
                else
                    OpenPendingClick();
            }
            toolTip.Hide(this);
            Capture = true;
        }

        protected override void OnMouseMove(MouseEventArgs mouse)
        {
            base.OnMouseMove(mouse);
            if (grab == GrabMode.None)
            {
                UpdatePointer(mouse.Location);
                return;
            }

            Point pointer = Cursor.Position;
            int dx = pointer.X - downPoint.X;
            int dy = pointer.Y - downPoint.Y;
            if (!moved && Math.Abs(dx) < Math.Max(2, SystemInformation.DragSize.Width / 2) &&
                (grab != GrabMode.Move || Math.Abs(dy) < Math.Max(2, SystemInformation.DragSize.Height / 2)))
                return;

            moved = true;
            if (grab == GrabMode.Move)
            {
                Cursor = Cursors.SizeAll;
                Rectangle area = PlacementArea(Screen.FromPoint(pointer));
                Rectangle requested = originalBounds;
                requested.Offset(dx, dy);
                SetPlacement(TickerLayout.Fit(area, requested, MinimumWidth));
            }
            else
            {
                Cursor = Cursors.SizeWE;
                Rectangle area = PlacementArea(Screen.FromRectangle(originalBounds));
                SetPlacement(TickerLayout.Resize(area, originalBounds, dx, grab == GrabMode.LeftEdge, MinimumWidth));
            }
        }

        protected override void OnMouseUp(MouseEventArgs mouse)
        {
            base.OnMouseUp(mouse);
            if (mouse.Button != MouseButtons.Left || grab == GrabMode.None)
                return;

            bool click = !moved && grab == GrabMode.Move && ClientRectangle.Contains(mouse.Location);
            bool second = doubleClick;
            MailPreview clicked = pressedMessage;
            FinishGrab();
            Capture = false;
            UpdatePointer(PointToClient(Cursor.Position));

            if (second)
            {
                MailPreview target = clicked ?? queuedMessage;
                ClearPendingClick();
                if (click && DoubleClickRequested != null)
                    DoubleClickRequested(target);
            }
            else if (click)
            {
                clickQueued = true;
                queuedMessage = clicked;
                clickPoint = Cursor.Position;
                clickTimer.Start();
            }
        }

        protected override void OnMouseCaptureChanged(EventArgs args)
        {
            base.OnMouseCaptureChanged(args);
            if (!Capture && grab != GrabMode.None)
            {
                if (doubleClick)
                    ClearPendingClick();
                FinishGrab();
            }
        }

        private void FinishGrab()
        {
            bool save = moved;
            bool dock = moved && grab == GrabMode.Move && options.AutoDock &&
                Math.Abs(Cursor.Position.Y - downPoint.Y) >= ScalePixels(5);
            grab = GrabMode.None;
            pressedMessage = null;
            moved = false;
            doubleClick = false;

            if (deferredDpi > 0)
            {
                int dpi = deferredDpi;
                deferredDpi = 0;
                Rectangle bounds = Bounds;
                bounds.Width = TickerLayout.ScaleWidth(bounds.Width, currentDpi, dpi);
                ApplyMonitorDpi(dpi, bounds);
            }

            if (save)
            {
                if (dock)
                    DockAtEdge();
                SavePlacement();
            }
        }

        private void DockAtEdge()
        {
            Rectangle area = PlacementArea(Screen.FromRectangle(Bounds));
            int margin = ScalePixels(12);
            if (Top - area.Top <= margin)
                SetPlacement(new Rectangle(area.Left, area.Top, area.Width, Height));
            else if (area.Bottom - Bottom <= margin)
                SetPlacement(new Rectangle(area.Left, area.Bottom - Height, area.Width, Height));
        }

        private void ClearPendingClick()
        {
            clickTimer.Stop();
            clickQueued = false;
            queuedMessage = null;
        }

        private void OpenPendingClick()
        {
            MailPreview target = queuedMessage;
            ClearPendingClick();
            if (target != null && Visible && OpenRequested != null)
                OpenRequested(target);
        }

        private MailPreview CardAt(Point location)
        {
            return location.Y >= CardInset && location.Y < ClientSize.Height - CardInset
                ? marquee.At(location.X - ContentLeft) : null;
        }

        private void UpdatePointer(Point location)
        {
            string hint;
            if (ModeAt(location.X) != GrabMode.Move)
            {
                Cursor = Cursors.SizeWE;
                hint = "Потяните за край, чтобы изменить ширину.";
            }
            else
            {
                MailPreview item = CardAt(location);
                Cursor = item == null || demo ? Cursors.SizeAll : Cursors.Hand;
                if (item != null)
                    hint = (item.Sender ?? "") + Environment.NewLine + (item.Subject ?? "");
                else if (CountBounds.Contains(location) || (mailStale && BadgeBounds.Contains(location)))
                    hint = AccessibleDescription;
                else
                    hint = "Перетащите плашку в любое место.";
            }

            if (toolTip.GetToolTip(this) != hint)
                toolTip.SetToolTip(this, hint);
        }

        private struct DpiScope : IDisposable
        {
            private readonly IntPtr previous;

            internal static DpiScope EnterPerMonitor()
            {
                try { return new DpiScope(PerMonitorV2); }
                catch (EntryPointNotFoundException) { return new DpiScope(); }
            }

            internal DpiScope(IntPtr context)
            {
                previous = context == IntPtr.Zero ? IntPtr.Zero : SetThreadDpiAwarenessContext(context);
            }

            internal bool Applied { get { return previous != IntPtr.Zero; } }

            public void Dispose()
            {
                if (previous != IntPtr.Zero)
                    SetThreadDpiAwarenessContext(previous);
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct DpiRect
        {
            internal int Left;
            internal int Top;
            internal int Right;
            internal int Bottom;
        }

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern uint GetDpiForWindow(IntPtr window);

        [DllImport("user32.dll", ExactSpelling = true)]
        private static extern uint GetDpiForSystem();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                surface.Dispose();
                clickTimer.Dispose();
                toolTip.Dispose();
                measuringGraphics.Dispose();
                measuringBitmap.Dispose();
                textFormat.Dispose();
                countFormat.Dispose();
                countFont.Dispose();
                ClearTextImages();
                textFont.Dispose();
                detailFont.Dispose();
                badge.Dispose();
                staleBadge.Dispose();
                outline.Dispose();
                grip.Dispose();
                captionInk.Dispose();
                captionHalo.Dispose();
                countBackground.Dispose();
                senderInk.Dispose();
                subjectInk.Dispose();
                metadataInk.Dispose();
                priorityInk.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    internal static class MailCardAppearance
    {
        internal const float DetailFontRatio = 0.86f;

        internal static void Draw(Graphics graphics, Rectangle bounds, TickerImportance importance,
            Color priority, float scale, int alpha)
        {
            float diameter = Math.Min(16 * scale, Math.Min(bounds.Width, bounds.Height) - 1);
            if (diameter <= 0)
                return;

            Color accent = importance == TickerImportance.High ? priority : importance == TickerImportance.Low
                ? Color.FromArgb(105, 117, 124) : Color.FromArgb(33, 125, 141);
            // Blend with white to keep the cards light with both default and custom accents.
            Color fill = Color.FromArgb(alpha, 227 + accent.R / 9, 227 + accent.G / 9, 227 + accent.B / 9);
            float right = bounds.Right - 1 - diameter;
            float bottom = bounds.Bottom - 1 - diameter;
            using (var shape = new GraphicsPath())
            using (var brush = new SolidBrush(fill))
            using (var pen = new Pen(Color.FromArgb(82, 91, 108, 116)))
            {
                shape.AddArc(bounds.Left, bounds.Top, diameter, diameter, 180, 90);
                shape.AddArc(right, bounds.Top, diameter, diameter, 270, 90);
                shape.AddArc(right, bottom, diameter, diameter, 0, 90);
                shape.AddArc(bounds.Left, bottom, diameter, diameter, 90, 90);
                shape.CloseFigure();
                graphics.FillPath(brush, shape);
                graphics.DrawPath(pen, shape);

                float stripeX = bounds.Left + 10 * scale;
                float stripeInset = 7 * scale;
                if (bounds.Height > 2 * stripeInset)
                {
                    pen.Color = accent;
                    pen.Width = 3 * scale;
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    graphics.DrawLine(pen, stripeX, bounds.Top + stripeInset, stripeX, bounds.Bottom - stripeInset);
                }
            }
        }

        internal static Color TextColor(Color color)
        {
            // Keep bright custom inks readable on the light card, even over a dark desktop.
            while (0.2126 * Linear(color.R) + 0.7152 * Linear(color.G) + 0.0722 * Linear(color.B) > 0.085)
                color = Color.FromArgb(color.R * 9 / 10, color.G * 9 / 10, color.B * 9 / 10);
            return color;
        }

        private static double Linear(byte channel)
        {
            double value = channel / 255.0;
            return value <= 0.04045 ? value / 12.92 : Math.Pow((value + 0.055) / 1.055, 2.4);
        }
    }
}
