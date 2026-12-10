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

    internal static void TwoScreenAreas()
    {
        var center = new Rectangle(0, 0, 1920, 1040);
        var left = new Rectangle(-1280, 140, 1280, 860);
        var right = new Rectangle(1920, -120, 2560, 1380);
        var screens = new[] { left, center, right };
        var sameHeight = new Rectangle(200, 400, 580, 50);
        var acrossRight = new Rectangle(0, 0, 4480, 1040);
        var acrossLeft = new Rectangle(-1280, 140, 3200, 860);

        Equal(acrossRight, FindTwoScreenArea(center, screens, sameHeight), "Prefer the right monitor on equal fit");
        Equal(acrossRight, FindTwoScreenArea(center, new[] { right, left, center }, sameHeight),
            "The tie preference should not depend on monitor enumeration order");
        Equal(acrossRight, FindTwoScreenArea(right, screens, sameHeight), "Select a sole left neighbor");
        Equal(acrossLeft, FindTwoScreenArea(center, screens, new Rectangle(-1280, 930, 3200, 50)),
            "Keep an existing two-monitor span when other neighbors are available");

        var shortRight = new Rectangle(1920, 280, 1600, 500);
        Equal(acrossLeft, FindTwoScreenArea(center, new[] { left, shortRight }, new Rectangle(200, 160, 580, 50)),
            "Prefer the neighbor requiring the least vertical movement");
        Equal(new Rectangle(-1280, 950, 3200, 50),
            TickerLayout.Fit(acrossLeft, new Rectangle(-1280, 980, 3200, 50), 225),
            "Fit above both taskbars with different work-area bottoms");

        Rectangle unavailable;
        var nonAdjacent = new[]
        {
            center,
            new Rectangle(0, 1040, 1920, 1080),      // Below.
            new Rectangle(-1280, 1040, 1280, 860),  // Corner only.
            new Rectangle(1960, 0, 1880, 1040),     // Gap at a side taskbar.
            new Rectangle(1920, 1010, 1920, 1080)   // Shared band too short for the ribbon.
        };
        Assert(!TickerLayout.TryGetTwoScreenArea(center, nonAdjacent, sameHeight, out unavailable) &&
            unavailable == Rectangle.Empty, "A span must fit within two contiguous working areas.");
    }

    private static Rectangle FindTwoScreenArea(Rectangle anchor, Rectangle[] screens, Rectangle requested)
    {
        Rectangle area;
        Assert(TickerLayout.TryGetTwoScreenArea(anchor, screens, requested, out area),
            "Expected an adjacent monitor with enough vertical room.");
        return area;
    }

    internal static void SideTaskbars()
    {
        var leftWorkArea = new Rectangle(-1216, 0, 1216, 1024);
        var rightWorkArea = new Rectangle(1920, -120, 2496, 1440);
        var ribbon = new Rectangle(-1280, 950, 1280, 80);

        Equal(new Rectangle(-1216, 944, 1216, 80), TickerLayout.Stretch(leftWorkArea, ribbon),
            "Stretch stays clear of a left taskbar on a negative-coordinate monitor");
        Equal(new Rectangle(1920, 950, 2496, 80), TickerLayout.Stretch(rightWorkArea, ribbon),
            "Stretch stays clear of the right-side taskbar");
    }

    internal static void CompanionWindowAwareness()
    {
        var expectedContext = new IntPtr(-4);
        using (var font = new Font("Segoe UI", 10f))
        using (var settings = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
        using (var unread = new UnreadWindow(true, TickerTheme.NikaS, null, false))
        {
            Assert(AreDpiAwarenessContextsEqual(expectedContext, GetWindowDpiAwarenessContext(settings.Handle)),
                "The settings dialog should use per-monitor DPI V2.");
            Assert(AreDpiAwarenessContextsEqual(expectedContext, GetWindowDpiAwarenessContext(unread.Handle)),
                "The unread list should use per-monitor DPI V2.");
        }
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

            if (System.Windows.Forms.Screen.AllScreens.Length == 1)
            {
                Rectangle singleScreenBounds = window.Bounds;
                Assert(!window.StretchToTwoScreens() && window.Bounds == singleScreenBounds,
                    "The two-screen command should keep the window in place if only one monitor is connected.");
            }

            var message = new MailPreview { EntryId = "one", StoreId = "store", Subject = "DPI" };
            window.SetMessages(new[] { message });
            window.SetMailStale(true);

            int currentDpi = (int)GetDpiForWindow(handle);
            int increasedDpi = currentDpi + 48;
            int initialHeight = window.Height;
            int initialContentLeft = ContentLeft(window);
            Rectangle bounds = window.Bounds;
            bounds.Width = TickerLayout.ScaleWidth(bounds.Width, currentDpi, increasedDpi);
            SendDpiChanged(handle, increasedDpi, bounds);

            Assert(window.Height > initialHeight, "The panel should grow vertically at higher DPI");
            Assert(ContentLeft(window) > initialContentLeft, "The inset and demo caption should scale with DPI.");
            Assert(ReferenceEquals(message, window.Leading), "The mail should remain in the rebuilt marquee");
            Assert(window.AccessibleDescription.Contains("Непрочитанных писем: 1") &&
                window.AccessibleDescription.Contains("устарели"), "Count and stale state should remain available");

            SendDpiChanged(handle, currentDpi, window.Bounds);
            Equal(initialHeight, window.Height, "Original panel height");
            Equal(initialContentLeft, ContentLeft(window), "Original content inset");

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

    private static int ContentLeft(TickerWindow window)
    {
        return (int)typeof(TickerWindow).GetProperty("ContentLeft", BindingFlags.Instance | BindingFlags.NonPublic)
            .GetValue(window, null);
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

    private static void Equal(Rectangle expected, Rectangle actual, string message)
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
