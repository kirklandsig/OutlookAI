using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Tool: outlook_new_appointment. Opens a filled-in appointment window for
    /// the user to save. It writes nothing to the calendar itself.
    /// </summary>
    public sealed class OutlookNewAppointmentTool : IOutlookTool
    {
        private const int MaxOverlaps = 8;

        public string Name => "outlook_new_appointment";

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            var appointment = Parse(ToolArgsJson.Parse(argsJson));
            // Looked up first: the calendar may be slow, and the window comes to the front.
            var overlaps = Overlaps(appointment, surface, ct);
            surface.OpenNewAppointment(appointment, ct);

            var json = new JObject(new JProperty("opened", true), new JProperty("saved", false), new JProperty("subject", appointment.Subject));
            CalendarJson.WritePeriod(json, appointment.Start, appointment.End, appointment.AllDay);
            json["already_in_calendar_then"] = overlaps;
            json["next"] = "Tell the user the appointment is open but NOT in their calendar yet: they check it and press Save & Close. Mention anything already in the calendar then, above all what looks like the same event.";
            return Task.FromResult(json.ToString(Newtonsoft.Json.Formatting.None));
        }

        private static JToken Overlaps(NewAppointment appointment, IOutlookSurface surface, CancellationToken ct)
        {
            try
            {
                var there = surface.ReadCalendar(new CalendarQuery { From = appointment.Start, To = appointment.End }, ct);
                Func<Appointment, bool> same = a => string.Equals(a.Subject.Trim(), appointment.Subject, StringComparison.CurrentCultureIgnoreCase);
                var overlaps = there.Appointments.Where(a => a.TakesPlace || same(a))
                    .OrderByDescending(same).ThenByDescending(a => a.TakesTime).ToList();
                var json = new JObject(
                    new JProperty("total", overlaps.Count),
                    new JProperty("appointments", new JArray(overlaps.Take(MaxOverlaps).Select(CalendarJson.Write))));
                there.WriteTo(json);
                return json;
            }
            catch (MailAccessException ex) { return "unknown: " + ex.Message; }
        }

        internal static NewAppointment Parse(JObject args)
        {
            var subject = CalendarJson.Text(args, "subject");
            if (subject == null) throw CalendarJson.Invalid("subject is required.");
            var allDay = CalendarJson.Flag(args, "all_day");
            var start = allDay ? CalendarJson.Date(args, "start") : CalendarJson.Time(args, "start");

            DateTime end;
            if (CalendarJson.Has(args, "end")) end = allDay ? CalendarJson.Date(args, "end").AddDays(1) : CalendarJson.Time(args, "end");
            else end = allDay ? start.AddDays(1) : start.AddMinutes(CalendarJson.Number(args, "duration_minutes", 30, 1, 7 * 24 * 60));
            if (end <= start) throw CalendarJson.Invalid("end must be after start.");

            return new NewAppointment
            {
                Subject = subject,
                Start = start,
                End = end,
                AllDay = allDay,
                Location = CalendarJson.Text(args, "location"),
                Notes = CalendarJson.Text(args, "notes"),
                ShowAs = CalendarJson.Text(args, "show_as"),
                Category = CalendarJson.Text(args, "category"),
                ReminderMinutes = CalendarJson.Has(args, "reminder_minutes")
                    ? CalendarJson.Number(args, "reminder_minutes", 0, 0, 4 * 7 * 24 * 60) : (int?)null,
            };
        }
    }
}
