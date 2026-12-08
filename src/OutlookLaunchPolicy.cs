namespace OutlookMailTicker
{
    internal sealed class OutlookLaunchPolicy
    {
        private const long InitialRetryDelay = 15000;
        private const long MaximumRetryDelay = 120000;
        private const long ProcessObservationTimeout = 30000;

        private bool startupLaunchPending;
        private bool holdArmed;
        private bool launchInProgress;
        private long nextAttemptAt;
        private long retryDelay = InitialRetryDelay;
        private long? awaitingProcessSince;

        internal OutlookLaunchPolicy(bool launchAtStart)
        {
            startupLaunchPending = launchAtStart;
        }

        internal bool StartupLaunchPending { get { return startupLaunchPending; } }

        internal bool ShouldLaunch(bool running, bool keepRunning, long elapsedMilliseconds)
        {
            bool launchAtStart = startupLaunchPending;
            startupLaunchPending = false;

            if (running)
            {
                awaitingProcessSince = null;
                holdArmed = true;
                if (!launchInProgress && elapsedMilliseconds >= nextAttemptAt)
                    retryDelay = InitialRetryDelay;
                return false;
            }

            bool launchRequired = launchAtStart || (keepRunning && holdArmed);
            if (!launchRequired || launchInProgress || elapsedMilliseconds < nextAttemptAt)
                return false;

            launchInProgress = true;
            return true;
        }

        internal void LaunchCompleted(bool success, long elapsedMilliseconds)
        {
            if (!launchInProgress)
                return;

            launchInProgress = false;
            if (success)
            {
                holdArmed = true;
                if (!awaitingProcessSince.HasValue)
                    awaitingProcessSince = elapsedMilliseconds;
            }

            // A successful launch request can return before the process has become visible.
            nextAttemptAt = elapsedMilliseconds + retryDelay;
            if (retryDelay < MaximumRetryDelay)
                retryDelay *= 2;
        }

        internal bool TakeProcessObservationTimeout(long elapsedMilliseconds)
        {
            if (!awaitingProcessSince.HasValue || elapsedMilliseconds - awaitingProcessSince.Value < ProcessObservationTimeout)
                return false;

            awaitingProcessSince = null;
            return true;
        }
    }
}
