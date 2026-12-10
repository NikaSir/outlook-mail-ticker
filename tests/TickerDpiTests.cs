using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using OutlookMailTicker;

internal static class TickerDpiTests
{
    internal static void WidthScaling()
    {
        Equal(600, TickerLayout.ScaleWidth(480, 96, 120), "100 to 125 percent");
        Equal(720, TickerLayout.ScaleWidth(600, 120, 144), "125 to 150 percent");
        Equal(480, TickerLayout.ScaleWidth(720, 144, 96), "150 to 100 percent");
        Equal(250, TickerLayout.ScaleWidth(250, 96, 96), "Unchanged DPI");
        Equal(int.MaxValue, TickerLayout.ScaleWidth(int.MaxValue, 96, 144), "Overflow clamp");
    }

    internal static void WindowTransition()
    {
        IntPtr callerContext = GetThreadDpiAwarenessContext();
        using (var window = TickerWindow.Create(true, new TickerOptions()))
        {
            IntPtr handle = window.Handle;
            Assert(AreDpiAwarenessContextsEqual(callerContext, GetThreadDpiAwarenessContext()),
                "Creating the ticker should restore the caller DPI context");
            Assert(AreDpiAwarenessContextsEqual(new IntPtr(-4), GetWindowDpiAwarenessContext(handle)),
                "The ticker window should use per-monitor DPI V2");

            var message = new MailPreview { EntryId = "one", StoreId = "store", Subject = "DPI" };
            window.SetMessages(new[] { message });
            window.SetMailStale(true);

            int currentDpi = (int)GetDpiForWindow(handle);
            int increasedDpi = currentDpi + 48;
            int initialHeight = window.Height;
            int initialBadgeWidth = BadgeWidth(window, "badge");
            int initialCountWidth = (int)ReadField(window, "countWidth");
            Rectangle bounds = window.Bounds;
            bounds.Width = TickerLayout.ScaleWidth(bounds.Width, currentDpi, increasedDpi);
            SendDpiChanged(handle, increasedDpi, bounds);

            Assert(window.Height > initialHeight, "The panel should grow vertically at higher DPI");
            Assert(BadgeWidth(window, "badge") > initialBadgeWidth, "The envelope should be drawn at higher DPI");
            Equal(BadgeWidth(window, "badge"), BadgeWidth(window, "staleBadge"), "Stale envelope dimensions");
            Assert((int)ReadField(window, "countWidth") > initialCountWidth, "The count should be remeasured");
            Assert(ReferenceEquals(message, window.Leading), "The mail should remain in the rebuilt marquee");
            Assert(window.AccessibleDescription.Contains("Непрочитанных писем: 1") &&
                window.AccessibleDescription.Contains("устарели"), "Count and stale state should remain available");

            SendDpiChanged(handle, currentDpi, window.Bounds);
            Equal(initialHeight, window.Height, "Original panel height");
            Equal(initialBadgeWidth, BadgeWidth(window, "badge"), "Original envelope width");
            Equal(initialCountWidth, (int)ReadField(window, "countWidth"), "Original count width");

            Rectangle placement = window.Bounds;
            window.ApplyOptions(new TickerOptions { Theme = TickerTheme.Classic });
            Assert(window.Bounds == placement && ReferenceEquals(message, window.Leading),
                "Classic mode should retain the ticker position and current mail.");
            window.ApplyOptions(new TickerOptions { Theme = TickerTheme.NikaS });
            Assert(window.Bounds == placement && ReferenceEquals(message, window.Leading) &&
                window.AccessibleDescription.Contains("устарели"),
                "Returning to NikaS should retain the ticker position, mail and stale state.");

            var typography = new TickerOptions();
            typography.SetCardFont(MailMarquee.Role.Subject, new MailCardFont("Segoe UI", 26f, FontStyle.Bold));
            window.ApplyOptions(typography);
            Assert(window.Height > initialHeight && ReferenceEquals(message, window.Leading),
                "A larger subject font should resize the live ticker and keep the current mail.");

            window.ApplyOptions(new TickerOptions());
            Equal(initialHeight, window.Height, "Reset live typography height");
        }
        Assert(AreDpiAwarenessContextsEqual(callerContext, GetThreadDpiAwarenessContext()),
            "DPI notifications should not change the caller DPI context");
    }

    private static int BadgeWidth(TickerWindow window, string name)
    {
        return ((Bitmap)ReadField(window, name)).Width;
    }

    private static object ReadField(TickerWindow window, string name)
    {
        return typeof(TickerWindow).GetField(name, BindingFlags.Instance | BindingFlags.NonPublic).GetValue(window);
    }

    private static void SendDpiChanged(IntPtr window, int dpi, Rectangle bounds)
    {
        const uint message = 0x02E0;
        var native = new NativeRect { Left = bounds.Left, Top = bounds.Top, Right = bounds.Right, Bottom = bounds.Bottom };
        SendMessageW(window, message, new IntPtr((dpi << 16) | dpi), ref native);
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    private static void Equal(int expected, int actual, string message)
    {
        Assert(expected == actual, message + " expected " + expected + ", got " + actual);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect
    {
        internal int Left;
        internal int Top;
        internal int Right;
        internal int Bottom;
    }

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr SendMessageW(IntPtr window, uint message, IntPtr wParam, ref NativeRect lParam);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern uint GetDpiForWindow(IntPtr window);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr GetThreadDpiAwarenessContext();

    [DllImport("user32.dll", ExactSpelling = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AreDpiAwarenessContextsEqual(IntPtr first, IntPtr second);
}
