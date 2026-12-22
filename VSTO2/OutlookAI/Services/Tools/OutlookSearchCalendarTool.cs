using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>Tool: outlook_search_calendar. The appointments of a period, read-only.</summary>
    public sealed class OutlookSearchCalendarTool : IOutlookTool
    {
        public string Name => "outlook_search_calendar";

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            var args = ToolArgsJson.Parse(argsJson);
            var query = Query(args);
            var max = CalendarJson.Number(args, "max_results", 50, 1, 200);
            var result = surface.ReadCalendar(query, ct);

            var shown = CalendarJson.Text(args, "sort_order") == "latest"
                ? result.Appointments.Reverse().Take(max) : result.Appointments.Take(max);
            var json = new JObject(
                new JProperty("calendar", result.Calendar),
                new JProperty("total", result.Appointments.Count),
                new JProperty("truncated", result.Appointments.Count > max),
                new JProperty("appointments", new JArray(shown.Select(CalendarJson.Write))));
            result.WriteTo(json);
            return Task.FromResult(json.ToString(Newtonsoft.Json.Formatting.None));
        }

        internal static CalendarQuery Query(JObject args)
        {
            var query = new CalendarQuery
            {
                From = CalendarJson.Time(args, "date_from"),
                To = CalendarJson.Time(args, "date_to", wholeDay: true),
                Text = CalendarJson.Text(args, "query"),
                OpenInOutlook = CalendarJson.Text(args, "calendar") == "open_in_outlook",
            };
            if (query.To <= query.From) throw CalendarJson.Invalid("date_to must be after date_from.");
            return query;
        }
    }
}
