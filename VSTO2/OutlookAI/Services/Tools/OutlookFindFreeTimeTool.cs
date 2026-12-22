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
            var weekends = CalendarJson.Flag(args, "include_weekends");

            var result = surface.ReadCalendar(query, ct);
            var slots = FreeTime.Find(result.Appointments, query.From, query.To, dayStart, dayEnd, weekends, length)
                .Take(MaxSlots + 1).ToList();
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
