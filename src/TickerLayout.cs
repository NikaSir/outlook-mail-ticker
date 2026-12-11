using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;

namespace OutlookMailTicker
{
    internal sealed class TickerLayout
    {
        internal const int MaximumTransparency = 90;

        internal Rectangle? SavedBounds;
        internal int Transparency = 20;

        internal static TickerLayout Load(bool demo)
        {
            var layout = new TickerLayout();
            try
            {
                string path = SettingsFile.GetPath(GetFileName(demo));
                if (path == null)
                    return layout;

                string[] fields = File.ReadAllText(path).Split(',');
                if (fields.Length != 1 && fields.Length != 5)
                    return layout;

                var values = new int[fields.Length];
                for (int index = 0; index < fields.Length; index++)
                {
                    if (!int.TryParse(fields[index], NumberStyles.Integer, CultureInfo.InvariantCulture, out values[index]))
                        return layout;
                }

                layout.Transparency = Clamp(values[0], 0, MaximumTransparency);
                if (values.Length == 5 && values[3] > 0 && values[4] > 0)
                    layout.SavedBounds = new Rectangle(values[1], values[2], values[3], values[4]);
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error))
                    throw;
            }
            return layout;
        }

        internal bool TrySave(bool demo, out Exception error)
        {
            int transparency = Clamp(Transparency, 0, MaximumTransparency);
            string settings = transparency.ToString(CultureInfo.InvariantCulture);
            if (SavedBounds.HasValue)
            {
                Rectangle bounds = SavedBounds.Value;
                settings = string.Format(CultureInfo.InvariantCulture, "{0},{1},{2},{3},{4}",
                    transparency, bounds.X, bounds.Y, bounds.Width, bounds.Height);
            }
            return SettingsFile.TrySave(GetFileName(demo), path => File.WriteAllText(path, settings), out error);
        }

        internal static Rectangle DefaultBounds(Rectangle workingArea, int width, int height, int margin)
        {
            if (workingArea.Width < 1 || workingArea.Height < 1)
                return Rectangle.Empty;

            width = Clamp(width, 1, workingArea.Width);
            height = Clamp(height, 1, workingArea.Height);
            margin = Math.Max(0, margin);
            int x = Clamp((long)workingArea.Right - width - margin, workingArea.Left, workingArea.Right - width);
            int y = Clamp((long)workingArea.Bottom - height - margin, workingArea.Top, workingArea.Bottom - height);
            return new Rectangle(x, y, width, height);
        }

        internal static Rectangle Fit(Rectangle area, Rectangle requested, int minimumWidth)
        {
            if (area.Width < 1 || area.Height < 1)
                return Rectangle.Empty;

            minimumWidth = Clamp(minimumWidth, 1, area.Width);
            int width = Clamp(requested.Width, minimumWidth, area.Width);
            int height = Clamp(requested.Height, 1, area.Height);
            int x = Clamp(requested.Left, area.Left, area.Right - width);
            int y = Clamp(requested.Top, area.Top, area.Bottom - height);
            return new Rectangle(x, y, width, height);
        }

        internal static Rectangle Stretch(Rectangle workingArea, Rectangle requested)
        {
            var fullWidth = new Rectangle(workingArea.Left, requested.Top, workingArea.Width, requested.Height);
            return Fit(workingArea, fullWidth, 1);
        }

        internal static bool TryGetTwoScreenArea(Rectangle anchor, IEnumerable<Rectangle> workingAreas,
            Rectangle requested, out Rectangle area)
        {
            area = Rectangle.Empty;
            if (anchor.Width < 1 || requested.Height < 1)
                return false;

            int bestOverlap = -1;
            long bestShift = long.MaxValue;
            foreach (Rectangle other in workingAreas)
            {
                bool onRight = other.Left == anchor.Right;
                if (other.Width < 1 || (!onRight && other.Right != anchor.Left))
                    continue;

                int top = Math.Max(anchor.Top, other.Top);
                int bottom = Math.Min(anchor.Bottom, other.Bottom);
                long width = (long)anchor.Width + other.Width;
                if (bottom < (long)top + requested.Height || width > int.MaxValue)
                    continue;

                int left = onRight ? anchor.Left : other.Left;
                int right = onRight ? other.Right : anchor.Right;
                int overlap = Math.Max(0, Math.Min(requested.Right, right) - Math.Max(requested.Left, left));
                long shift = Math.Abs((long)Clamp(requested.Top, top, bottom - requested.Height) - requested.Top);
                // Retain the current pair when possible. Otherwise minimize the vertical move, preferring the right on ties.
                if (overlap < bestOverlap || overlap == bestOverlap &&
                    (shift > bestShift || shift == bestShift && (!onRight || area.Left == anchor.Left)))
                    continue;

                area = new Rectangle(left, top, (int)width, bottom - top);
                bestOverlap = overlap;
                bestShift = shift;
            }

            return !area.IsEmpty;
        }

        internal static Rectangle Resize(Rectangle area, Rectangle original, int horizontalDelta, bool left, int minimumWidth)
        {
            Rectangle bounds = Fit(area, original, minimumWidth);
            if (bounds.IsEmpty)
                return bounds;

            minimumWidth = Clamp(minimumWidth, 1, area.Width);
            if (left)
            {
                int edge = Clamp((long)bounds.Left + horizontalDelta, area.Left, bounds.Right - minimumWidth);
                return new Rectangle(edge, bounds.Top, bounds.Right - edge, bounds.Height);
            }

            int right = Clamp((long)bounds.Right + horizontalDelta, bounds.Left + minimumWidth, area.Right);
            return new Rectangle(bounds.Left, bounds.Top, right - bounds.Left, bounds.Height);
        }

        internal static int ScaleWidth(int width, int sourceDpi, int targetDpi)
        {
            if (sourceDpi <= 0 || targetDpi <= 0)
                return width;

            long scaled = ((long)width * targetDpi + sourceDpi / 2) / sourceDpi;
            return Clamp(scaled, 1, int.MaxValue);
        }

        private static string GetFileName(bool demo)
        {
            return demo ? "demo-layout.txt" : "layout.txt";
        }

        private static int Clamp(long value, int minimum, int maximum)
        {
            return (int)Math.Max(minimum, Math.Min(value, maximum));
        }
    }
}
