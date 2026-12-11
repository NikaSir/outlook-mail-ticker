using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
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

    internal static void CompanionPlacement()
    {
        string prefix = "companion-" + Guid.NewGuid().ToString("N");
        string settingsName = prefix + "-settings.txt";
        string unreadName = prefix + "-unread.txt";
        string settingsPath = SettingsFile.GetPath(settingsName);
        string unreadPath = SettingsFile.GetPath(unreadName);
        Assert(settingsPath != null && unreadPath != null, "The placement test needs local application data.");

        try
        {
            using (var font = new Font("Segoe UI", 10f))
            {
                Rectangle settingsBounds = Rectangle.Empty;
                Rectangle unreadBounds;
                using (var unread = new UnreadWindow(true, TickerTheme.NikaS, null, false))
                {
                    unread.RememberPlacement(unreadName);
                    unread.Show();
                    unreadBounds = PositionCompanion(unread, 52);
                    AssertResizeGrip(unread);
                    using (var settings = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
                    {
                        settings.RememberPlacement(settingsName);
                        settings.Shown += delegate
                        {
                            settingsBounds = PositionCompanion(settings, 25);
                            settings.DialogResult = DialogResult.Cancel;
                        };
                        Assert(settings.ShowDialog() == DialogResult.Cancel && !settingsBounds.IsEmpty,
                            "Cancelling preferences should close the settings window without affecting the open list.");
                    }
                    unread.WindowState = FormWindowState.Maximized;
                    Application.DoEvents();
                    Assert(unread.WindowState == FormWindowState.Maximized,
                        "The list must maximize before the normal bounds are saved.");
                    Assert(!unread.Controls.Find("resizeGrip", true)[0].Visible,
                        "A maximized window should hide its sizing grip.");
                    unread.Close();
                }

                using (var settings = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
                {
                    settings.RememberPlacement(settingsName);
                    settings.Show();
                    Application.DoEvents();
                    Equal(settingsBounds, settings.Bounds, "Reopening settings after Cancel");
                    AssertResizeGrip(settings);
                }

                using (var unread = new UnreadWindow(true, TickerTheme.NikaS, null, false))
                {
                    unread.RememberPlacement(unreadName);
                    unread.Show();
                    unread.WindowState = FormWindowState.Normal;
                    Application.DoEvents();
                    Equal(unreadBounds, unread.Bounds, "Reopening the maximized list at its prior normal bounds");
                    unread.WindowState = FormWindowState.Minimized;
                    Application.DoEvents();
                    unread.Close();
                }

                using (var unread = new UnreadWindow(true, TickerTheme.NikaS, null, false))
                {
                    unread.RememberPlacement(unreadName);
                    unread.Show();
                    unread.WindowState = FormWindowState.Normal;
                    Application.DoEvents();
                    Equal(unreadBounds, unread.Bounds, "Reopening the minimized list at its prior normal bounds");
                }
            }
        }
        finally
        {
            File.Delete(settingsPath);
            File.Delete(unreadPath);
        }
    }

    internal static void CompanionPlacementScaling()
    {
        var area = new Rectangle(-1920, -180, 1920, 1100);
        var minimum = new Size(450, 300);
        var placement = new DialogPlacement("display", new Rectangle(70, 50, 550, 370), 96);
        Equal(new Rectangle(-1780, -80, 1100, 740), placement.Restore(area, 192, minimum),
            "Restoration at 200 percent scales monitor-relative normal bounds");

        var offscreen = new DialogPlacement("disconnected", new Rectangle(-340, 900, 660, 480), 96);
        Rectangle fitted = offscreen.Restore(area, 96, minimum);
        Assert(area.Contains(fitted) && fitted.Size == new Size(660, 480),
            "Bounds from a disconnected display should fit within the available monitor.");
    }

    private static Rectangle PositionCompanion(Form window, int offset)
    {
        Rectangle area = Screen.FromControl(window).WorkingArea;
        int width = Math.Max(window.MinimumSize.Width, Math.Min(area.Width - offset, 705 + offset));
        int height = Math.Max(window.MinimumSize.Height, Math.Min(area.Height - offset, 410 + offset));
        window.Bounds = TickerLayout.Fit(area, new Rectangle(area.Left + offset, area.Top + offset, width, height), width);
        return window.Bounds;
    }

    private static void AssertResizeGrip(Form window)
    {
        const uint hitTest = 0x0084;
        const int bottomRight = 17;
        Control[] grips = window.Controls.Find("resizeGrip", true);
        Assert(grips.Length == 1 && grips[0].Visible && grips[0].Width >= 12 && grips[0].Height >= 12,
            "A normally sized NikaS companion window should show a bottom-right grip.");
        Control grip = grips[0];
        Point screen = grip.PointToScreen(new Point(grip.Width / 2, grip.Height / 2));
        var point = new IntPtr(unchecked((screen.Y << 16) | (screen.X & 0xFFFF)));
        Equal(bottomRight, SendMessageW(window.Handle, hitTest, IntPtr.Zero, point).ToInt32(),
            "The visible grip center should start bottom-right resizing");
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
    private static extern IntPtr SendMessageW(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);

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
