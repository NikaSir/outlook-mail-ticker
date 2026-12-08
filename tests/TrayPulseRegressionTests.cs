using System;
using OutlookMailTicker;

internal static class TrayPulseRegressionTests
{
    internal static void Run()
    {
        var pulse = new TrayMailPulse();
        AssertFrame(pulse, TrayMailFrame.Idle, false);
        pulse.Update(true, false);
        AssertFrame(pulse, TrayMailFrame.Unread, false);

        pulse.Update(true, true);
        AssertFrame(pulse, TrayMailFrame.Pulse, true);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, true);
        pulse.Update(true, false);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Pulse, true);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, false);
        pulse.Update(true, false);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, false);

        pulse.Update(true, true);
        pulse.Update(true, true);
        AssertFrame(pulse, TrayMailFrame.Unread, true);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Pulse, true);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, true);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Pulse, true);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Unread, false);

        pulse.Update(true, true);
        pulse.Update(false, false);
        pulse.Advance();
        AssertFrame(pulse, TrayMailFrame.Idle, false);
    }

    private static void AssertFrame(TrayMailPulse pulse, TrayMailFrame frame, bool animating)
    {
        if (pulse.Frame != frame || pulse.IsAnimating != animating)
            throw new InvalidOperationException("Unexpected tray animation frame or timer state.");
    }
}
