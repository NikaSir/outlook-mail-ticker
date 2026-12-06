using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace OutlookMailTicker
{
    internal sealed class LayeredSurface : IDisposable
    {
        internal const int ExtendedStyle = 0x00080000;
        private const uint DibRgbColors = 0;
        private const uint UlwAlpha = 2;
        private const byte AcSrcAlpha = 1;
        private static readonly IntPtr InvalidGdiObject = new IntPtr(-1);

        private IntPtr memoryDc;
        private IntPtr dib;
        private IntPtr previousBitmap;
        private Bitmap bitmap;
        private Graphics bufferGraphics;
        private Size bufferSize;
        private bool disposed;

        internal static bool IsSupported
        {
            get { return Environment.OSVersion.Platform == PlatformID.Win32NT; }
        }

        internal bool Present(IntPtr handle, Rectangle bounds, Action<Graphics> paint)
        {
            if (disposed)
                throw new ObjectDisposedException("LayeredSurface");
            if (bounds.Width <= 0 || bounds.Height <= 0)
                return true;
            if (!EnsureBuffer(bounds.Size))
                return false;

            // The frame painter initializes the whole surface.
            paint(bufferGraphics);
            bufferGraphics.Flush(FlushIntention.Sync);

            var destination = new NativePoint { X = bounds.Left, Y = bounds.Top };
            var source = new NativePoint();
            var size = new NativeSize { Width = bounds.Width, Height = bounds.Height };
            var blend = new BlendFunction { SourceConstantAlpha = 255, AlphaFormat = AcSrcAlpha };

            return UpdateLayeredWindow(handle, IntPtr.Zero, ref destination, ref size, memoryDc,
                ref source, 0, ref blend, UlwAlpha);
        }

        private bool EnsureBuffer(Size size)
        {
            if (bufferGraphics != null && bufferSize == size)
                return true;

            ReleaseBuffer();
            int stride = checked(size.Width * 4);
            try
            {
                memoryDc = CreateCompatibleDC(IntPtr.Zero);
                if (memoryDc == IntPtr.Zero)
                    return false;

                var info = new BitmapInfo
                {
                    Header = new BitmapInfoHeader
                    {
                        Size = (uint)Marshal.SizeOf(typeof(BitmapInfoHeader)),
                        Width = size.Width,
                        Height = -size.Height,
                        Planes = 1,
                        BitCount = 32
                    }
                };
                IntPtr pixels;
                dib = CreateDIBSection(memoryDc, ref info, DibRgbColors, out pixels, IntPtr.Zero, 0);
                if (dib == IntPtr.Zero || pixels == IntPtr.Zero)
                    return false;

                previousBitmap = SelectObject(memoryDc, dib);
                if (previousBitmap == IntPtr.Zero || previousBitmap == InvalidGdiObject)
                    return false;

                bitmap = new Bitmap(size.Width, size.Height, stride, PixelFormat.Format32bppPArgb, pixels);
                bufferGraphics = Graphics.FromImage(bitmap);
                bufferSize = size;
                return true;
            }
            finally
            {
                if (bufferGraphics == null)
                    ReleaseBuffer();
            }
        }

        public void Dispose()
        {
            if (disposed)
                return;

            disposed = true;
            ReleaseBuffer();
        }

        private void ReleaseBuffer()
        {
            if (bufferGraphics != null)
            {
                bufferGraphics.Dispose();
                bufferGraphics = null;
            }

            if (bitmap != null)
            {
                bitmap.Dispose();
                bitmap = null;
            }

            if (memoryDc != IntPtr.Zero)
            {
                if (previousBitmap != IntPtr.Zero && previousBitmap != InvalidGdiObject)
                    SelectObject(memoryDc, previousBitmap);
                DeleteDC(memoryDc);
                memoryDc = IntPtr.Zero;
                previousBitmap = IntPtr.Zero;
            }

            if (dib != IntPtr.Zero)
            {
                DeleteObject(dib);
                dib = IntPtr.Zero;
            }

            bufferSize = Size.Empty;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BitmapInfoHeader
        {
            internal uint Size;
            internal int Width;
            internal int Height;
            internal ushort Planes;
            internal ushort BitCount;
            internal uint Compression;
            internal uint ImageSize;
            internal int XPelsPerMeter;
            internal int YPelsPerMeter;
            internal uint ColorsUsed;
            internal uint ColorsImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BitmapInfo
        {
            internal BitmapInfoHeader Header;
            internal uint Color;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativePoint
        {
            internal int X;
            internal int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeSize
        {
            internal int Width;
            internal int Height;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BlendFunction
        {
            internal byte BlendOp;
            internal byte BlendFlags;
            internal byte SourceConstantAlpha;
            internal byte AlphaFormat;
        }

        [DllImport("gdi32.dll", ExactSpelling = true)]
        private static extern IntPtr CreateCompatibleDC(IntPtr dc);

        [DllImport("gdi32.dll", ExactSpelling = true)]
        private static extern IntPtr CreateDIBSection(IntPtr dc, ref BitmapInfo info, uint usage,
            out IntPtr pixels, IntPtr section, uint offset);

        [DllImport("gdi32.dll", ExactSpelling = true)]
        private static extern IntPtr SelectObject(IntPtr dc, IntPtr gdiObject);

        [DllImport("gdi32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteDC(IntPtr dc);

        [DllImport("gdi32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteObject(IntPtr gdiObject);

        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UpdateLayeredWindow(IntPtr window, IntPtr destinationDc,
            ref NativePoint destination, ref NativeSize size, IntPtr sourceDc, ref NativePoint source,
            uint colorKey, ref BlendFunction blend, uint flags);
    }
}
