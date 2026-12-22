using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Services.Tools
{
    /// <summary>Tool: outlook_read_appointment. One appointment with its notes and attendees, read-only.</summary>
    public sealed class OutlookReadAppointmentTool : IOutlookTool
    {
        public string Name => "outlook_read_appointment";

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            var id = CalendarJson.Text(ToolArgsJson.Parse(argsJson), "appointment_id");
            if (id == null) throw CalendarJson.Invalid("appointment_id is required.");
            var detail = surface.ReadAppointment(id, ct);

            var json = CalendarJson.Write(detail.Appointment);
            if (detail.Appointment.Attendees.Length > 0) json["attendees"] = detail.Appointment.Attendees;
            json["reminder_minutes"] = detail.ReminderMinutes;
            json["notes"] = detail.Notes;
            if (detail.NotesTruncated) json["notes_truncated"] = true;
            return Task.FromResult(json.ToString(Newtonsoft.Json.Formatting.None));
        }
    }
}
