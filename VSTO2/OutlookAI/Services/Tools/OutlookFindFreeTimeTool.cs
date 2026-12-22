using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>Tool: outlook_find_free_time. Works out the gaps here, so the model doesn't have to.</summary>
    public sealed class OutlookFindFreeTimeTool : IOutlookTool
    {
        private const int MaxSlots = 40;
        private const int MaxNotCounted = 30;

        public string Name => "outlook_find_free_time";

        internal Func<DateTime> Clock { get; set; } = () => DateTime.Now;

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            var args = ToolArgsJson.Parse(argsJson);
            var query = OutlookSearchCalendarTool.Query(args);
            query.Text = null;
            var now = NextQuarterHour(Clock());
            if (query.From < now) query.From = now;
            if (query.To <= query.From) throw CalendarJson.Invalid("That period is already over. Use a later date_to.");

            var length = TimeSpan.FromMinutes(CalendarJson.Number(args, "duration_minutes", 30, 5, 24 * 60));
            var dayStart = Hour(args, "day_start", 9);
            var dayEnd = Hour(args, "day_end", 17);
            if (dayEnd <= dayStart) throw CalendarJson.Invalid("day_end must be after day_start.");
            if (length > dayEnd - dayStart)
                throw CalendarJson.Invalid("No day is long enough: only " + Show(dayStart) + "-" + Show(dayEnd) + " is looked at. Use a shorter duration_minutes or other hours.");
            var weekends = CalendarJson.Flag(args, "include_weekends");
            if (!weekends && FreeTime.OnlyWeekend(query.From, query.To))
                throw CalendarJson.Invalid("That period is a weekend. Set include_weekends to look at it.");

            var result = surface.ReadCalendar(query, ct);
            var known = result.CutAt < query.To ? result.CutAt.Value : query.To;
            var slots = FreeTime.Find(result.Appointments, query.From, known, dayStart, dayEnd, weekends, length)
                .Take(MaxSlots + 1).ToList();
            var notCounted = result.Appointments.Where(a => a.TakesPlace && !a.TakesTime).ToList();
            var json = new JObject(
                new JProperty("calendar", result.Calendar),
                new JProperty("looked_at", (weekends ? "Every day " : "Monday to Friday ")
                    + Show(dayStart) + "-" + Show(dayEnd) + ", from " + CalendarJson.Write(query.From)),
                new JProperty("truncated", slots.Count > MaxSlots),
                new JProperty("free", new JArray(slots.Take(MaxSlots).Select(slot =>
                {
                    var free = new JObject();
                    CalendarJson.WritePeriod(free, slot.Start, slot.End, allDay: false);
                    free["minutes"] = (int)(slot.End - slot.Start).TotalMinutes;
                    return free;
                }))));
            if (notCounted.Count > 0)
            {
                json["not_counted_as_busy_total"] = notCounted.Count;
                json["not_counted_as_busy"] = new JArray(notCounted.OrderByDescending(a => a.AllDay).Take(MaxNotCounted).Select(CalendarJson.Write));
            }
            result.WriteTo(json);
            return Task.FromResult(json.ToString(Newtonsoft.Json.Formatting.None));
        }

        private static DateTime NextQuarterHour(DateTime time)
        {
            var quarter = TimeSpan.FromMinutes(15).Ticks;
            return new DateTime((time.Ticks + quarter - 1) / quarter * quarter);
        }

        private static TimeSpan Hour(JObject args, string name, int fallback)
        {
            var text = CalendarJson.Text(args, name);
            if (text == null) return TimeSpan.FromHours(fallback);
            if (text == "24:00") return TimeSpan.FromHours(24);
            DateTime time;
            if (!DateTime.TryParseExact(text, new[] { "H:mm", "HH:mm" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out time))
                throw CalendarJson.Invalid(name + " must be a time like 09:00.");
            return time.TimeOfDay;
        }

        private static string Show(TimeSpan time) => ((int)time.TotalHours).ToString("00") + ":" + time.Minutes.ToString("00");
    }
}
