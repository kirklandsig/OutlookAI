using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>All calendar times are this computer's local time, as Outlook shows them.</summary>
    public sealed class CalendarQuery
    {
        public DateTime From { get; set; }
        /// <summary>Exclusive.</summary>
        public DateTime To { get; set; }
        /// <summary>Matched against subject, location, organizer and attendees; null for everything.</summary>
        public string Text { get; set; }
        /// <summary>The calendar open in Outlook instead of the user's own.</summary>
        public bool OpenInOutlook { get; set; }
    }

    public sealed class Appointment
    {
        public string Id { get; set; }
        public string Subject { get; set; } = "";
        public string Location { get; set; } = "";
        public string Organizer { get; set; } = "";
        /// <summary>Only read when a query looks for it, and for a single appointment.</summary>
        public string Attendees { get; set; } = "";
        public DateTime Start { get; set; }
        public DateTime End { get; set; }
        public bool AllDay { get; set; }
        /// <summary>free | tentative | busy | out_of_office | working_elsewhere</summary>
        public string ShowAs { get; set; } = "busy";
        /// <summary>The user's answer to an invitation: accepted | tentative | declined | not_answered; "" for their own.</summary>
        public string Response { get; set; } = "";
        public string Categories { get; set; } = "";
        public bool Recurring { get; set; }
        public bool Private { get; set; }
        public bool Cancelled { get; set; }

        /// <summary>The user can't take something else at that time.</summary>
        public bool TakesTime => !Cancelled && Response != "declined" && ShowAs != "free" && ShowAs != "working_elsewhere";
    }

    public sealed class AppointmentDetail
    {
        public Appointment Appointment { get; set; }
        public string Notes { get; set; } = "";
        public bool NotesTruncated { get; set; }
        public int? ReminderMinutes { get; set; }
    }

    public sealed class CalendarResult
    {
        public string Calendar { get; set; } = "";
        public IReadOnlyList<Appointment> Appointments { get; set; } = new Appointment[0];
        public int Unreadable { get; set; }
        public bool TimedOut { get; set; }
        public bool Interrupted { get; set; }

        public bool Complete => Unreadable == 0 && !TimedOut && !Interrupted;

        internal void WriteTo(JObject json)
        {
            json["complete"] = Complete;
            if (Complete) return;
            json["incomplete_reason"] = "Some appointments may be missing, so a time without one is not surely free: "
                + (TimedOut ? "the time limit was reached; ask for a shorter period."
                    : Interrupted ? "Outlook stopped reading the calendar partway; try again."
                    : Unreadable + (Unreadable == 1 ? " appointment" : " appointments") + " could not be read.");
        }
    }

    public sealed class NewAppointment
    {
        public string Subject { get; set; }
        public DateTime Start { get; set; }
        /// <summary>Exclusive: midnight after the last day of an all-day event.</summary>
        public DateTime End { get; set; }
        public bool AllDay { get; set; }
        public string Location { get; set; }
        public string Notes { get; set; }
        public string ShowAs { get; set; }
        public string Category { get; set; }
        /// <summary>Null keeps the reminder the user has set in Outlook.</summary>
        public int? ReminderMinutes { get; set; }
    }
}
