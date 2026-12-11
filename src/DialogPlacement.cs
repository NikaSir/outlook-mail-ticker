using System;
using System.Drawing;
using System.Globalization;
using System.IO;

namespace OutlookMailTicker
{
    internal sealed class DialogPlacement
    {
        private readonly Rectangle relativeBounds;
        private readonly int savedDpi;

        internal DialogPlacement(string monitor, Rectangle relativeBounds, int dpi)
        {
            Monitor = monitor;
            this.relativeBounds = relativeBounds;
            savedDpi = dpi > 0 ? dpi : 96;
        }

        internal string Monitor { get; private set; }

        internal Rectangle Restore(Rectangle workArea, int dpi, Size minimumSize)
        {
            int availableWidth = (int)Math.Min(workArea.Width, (long)int.MaxValue - workArea.Left);
            int availableHeight = (int)Math.Min(workArea.Height, (long)int.MaxValue - workArea.Top);
            if (availableWidth <= 0 || availableHeight <= 0)
                return Rectangle.Empty;

            if (dpi <= 0)
                dpi = savedDpi;
            int width = Clamp(Scale(relativeBounds.Width, dpi), Clamp(minimumSize.Width, 1, availableWidth), availableWidth);
            int height = Clamp(Scale(relativeBounds.Height, dpi), Clamp(minimumSize.Height, 1, availableHeight), availableHeight);
            int left = workArea.Left + Clamp(Scale(relativeBounds.Left, dpi), 0, availableWidth - width);
            int top = workArea.Top + Clamp(Scale(relativeBounds.Top, dpi), 0, availableHeight - height);
            return new Rectangle(left, top, width, height);
        }

        internal static DialogPlacement Load(string fileName)
        {
            try
            {
                string path = SettingsFile.GetPath(fileName);
                if (path == null)
                    return null;

                string[] lines = File.ReadAllLines(path);
                if (lines.Length != 2 || string.IsNullOrWhiteSpace(lines[0]))
                    return null;

                string[] fields = lines[1].Split(',');
                var values = new int[5];
                if (fields.Length != values.Length)
                    return null;
                for (int index = 0; index < fields.Length; index++)
                    if (!int.TryParse(fields[index], NumberStyles.Integer, CultureInfo.InvariantCulture, out values[index]))
                        return null;

                if (values[2] <= 0 || values[3] <= 0 || values[4] <= 0)
                    return null;
                return new DialogPlacement(lines[0], new Rectangle(values[0], values[1], values[2], values[3]), values[4]);
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error))
                    throw;
                return null;
            }
        }

        internal void Save(string fileName)
        {
            string values = string.Format(CultureInfo.InvariantCulture, "{0},{1},{2},{3},{4}",
                relativeBounds.X, relativeBounds.Y, relativeBounds.Width, relativeBounds.Height, savedDpi);
            Exception error;
            SettingsFile.TrySave(fileName, path => File.WriteAllLines(path, new[] { Monitor, values }), out error);
        }

        private long Scale(int value, int dpi)
        {
            long scaled = (long)value * dpi;
            int halfDpi = savedDpi / 2;
            return (scaled + (scaled < 0 ? -halfDpi : halfDpi)) / savedDpi;
        }

        private static int Clamp(long value, int minimum, int maximum)
        {
            return (int)Math.Min(maximum, Math.Max(minimum, value));
        }
    }
}
