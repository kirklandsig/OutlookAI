using System;
using System.Globalization;
using System.Text.RegularExpressions;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>Calendar times and appointments as the model reads and writes them.</summary>
    internal static class CalendarJson
    {
        private static readonly Regex IsoTime = new Regex(
            @"^\d{4}-\d{2}-\d{2}(?<time>[T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})?)?$", RegexOptions.IgnoreCase);

        /// <summary>
        /// Local time from ISO-8601; without an offset it already is. With
        /// <paramref name="wholeDay"/> a date alone means the end of that day.
        /// </summary>
        public static DateTime Time(JObject args, string name, bool wholeDay = false)
        {
            var text = ((string)args[name] ?? "").Trim();
            var match = IsoTime.Match(text);
            DateTimeOffset time;
            if (!match.Success || !DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out time))
                throw Invalid(name + " must be a date or time like 2026-05-04 or 2026-05-04T14:00:00-04:00.");
            var local = DateTime.SpecifyKind(time.LocalDateTime, DateTimeKind.Unspecified);
            return wholeDay && !match.Groups["time"].Success ? local.AddDays(1) : local;
        }

        /// <summary>The date as written: an all-day event has no time zone.</summary>
        public static DateTime Date(JObject args, string name)
        {
            Time(args, name); // refuses what isn't a date
            return DateTime.ParseExact(((string)args[name]).Trim().Substring(0, 10), "yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        public static bool Has(JObject args, string name)
            => args[name] != null && args[name].Type != JTokenType.Null && (args[name].Type != JTokenType.String || ((string)args[name]).Trim().Length > 0);

        public static string Text(JObject args, string name) => Has(args, name) ? ((string)args[name]).Trim() : null;

        public static int Number(JObject args, string name, int fallback, int min, int max)
            => Has(args, name) ? Math.Max(min, Math.Min(max, args[name].Value<int>())) : fallback;

        public static bool Flag(JObject args, string name) => Has(args, name) && args[name].Value<bool>();

        public static MailAccessException Invalid(string message) => new MailAccessException("invalid_arguments", message);

        public static string Write(DateTime local)
            => new DateTimeOffset(DateTime.SpecifyKind(local, DateTimeKind.Local)).ToString("yyyy-MM-ddTHH:mmzzz", CultureInfo.InvariantCulture);

        // Models get weekdays wrong when they work them out themselves.
        public static string Day(DateTime date) => date.ToString("dddd", CultureInfo.InvariantCulture);

        /// <summary>Leaves out what is empty or the usual.</summary>
        public static JObject Write(Appointment a)
        {
            var json = new JObject();
            if (a.Id != null) json["id"] = a.Id;
            json["subject"] = a.Subject;
            WritePeriod(json, a.Start, a.End, a.AllDay);
            if (a.Location.Length > 0) json["location"] = a.Location;
            if (a.Organizer.Length > 0) json["organizer"] = a.Organizer;
            json["show_as"] = a.ShowAs;
            if (a.Response.Length > 0) json["response"] = a.Response;
            if (a.Categories.Length > 0) json["categories"] = a.Categories;
            if (a.Recurring) json["recurring"] = true;
            if (a.Private) json["private"] = true;
            if (a.Cancelled) json["cancelled"] = true;
            return json;
        }

        public static void WritePeriod(JObject json, DateTime start, DateTime end, bool allDay)
        {
            json["day"] = Day(start);
            if (allDay)
            {
                json["all_day"] = true;
                json["start"] = start.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                json["last_day"] = end.AddTicks(end > start ? -1 : 0).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                return;
            }
            json["start"] = Write(start);
            json["end"] = Write(end);
        }
    }
}
