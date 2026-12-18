using System;

namespace CreateModuel
{
    internal static class TrialPeriod
    {
        internal static readonly DateTime LastValidDate = new DateTime(2027, 12, 30);

        internal static bool IsExpired(DateTime localTime)
        {
            return localTime.Date > LastValidDate;
        }
    }
}
