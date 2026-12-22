using System;
using System.Globalization;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Bucket key for messages grouped by calendar day: the day of the time
    /// as given, which for received times is the user's local day. ISO-8601
    /// (yyyy-MM-dd), so buckets sort lexically.
    /// </summary>
    public static class DateBucketFormatter
    {
        public const string UnknownDate = "(unknown date)";

        public static string Format(DateTimeOffset receivedAt)
        {
            if (receivedAt == DateTimeOffset.MinValue) return UnknownDate;
            return receivedAt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }
    }
}
