using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using OutlookAI.Diagnostics;

namespace OutlookAI.Services.Tools
{
    /// <summary>The Outlook calendar as the engine needs it. UI thread only; may throw whatever Outlook throws.</summary>
    internal interface ICalendarReader
    {
        /// <summary>Its name with the mailbox it is in, and whether it holds anything at all.</summary>
        string Describe(bool openInOutlook, out bool empty);

        /// <summary>
        /// Every appointment that touches the period, each occurrence of a series
        /// by itself, one per step; null for one that couldn't be read.
        /// </summary>
        IEnumerable<Appointment> Read(bool openInOutlook, DateTime from, DateTime to, bool withAttendees);
    }

    internal sealed class CalendarEngine
    {
        internal static readonly TimeSpan TimeLimit = TimeSpan.FromSeconds(30);

        private readonly UiSlices _ui;
        private readonly ICalendarReader _reader;

        public CalendarEngine(UiSlices ui, ICalendarReader reader)
        {
            _ui = ui;
            _reader = reader;
        }

        internal Func<DateTime> Clock { get; set; } = () => DateTime.UtcNow;

        public CalendarResult Read(CalendarQuery query, CancellationToken ct)
        {
            var clock = Stopwatch.StartNew();
            var found = new List<Appointment>();
            var result = new CalendarResult();
            try { _ui.Run(Steps(query, found, result), ct); }
            catch (Exception ex) when (!(ex is OperationCanceledException) && !(ex is MailAccessException))
            {
                throw new MailAccessException("calendar_unavailable", "Outlook could not open the calendar: " + ex.Message, ex);
            }
            result.Appointments = found.OrderBy(a => a.Start).ThenBy(a => a.End).ToList();
            // Counts and times only: no subjects or names.
            TraceLog.Write("calendar total_ms=" + clock.ElapsedMilliseconds + " days=" + (int)(query.To - query.From).TotalDays
                + " found=" + found.Count + " unreadable=" + result.Unreadable
                + " timed_out=" + result.TimedOut + " interrupted=" + result.Interrupted, "Calendar");
            return result;
        }

        private IEnumerable<bool> Steps(CalendarQuery query, List<Appointment> found, CalendarResult result)
        {
            bool empty;
            result.Calendar = _reader.Describe(query.OpenInOutlook, out empty);
            result.NothingVisible = empty && query.OpenInOutlook;
            yield return true;

            var words = (query.Text ?? "").Split(new[] { ' ', ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
            result.SearchedByAddress = query.Text != null && query.Text.Contains("@");
            var deadline = Clock() + TimeLimit;
            // A day more on each side, then exactly here: Outlook compares whole
            // minutes in its own time zone.
            using (var appointments = _reader.Read(query.OpenInOutlook, query.From.AddDays(-1), query.To.AddDays(1), words.Length > 0).GetEnumerator())
            {
                Appointment appointment;
                DateTime? reached = null;
                bool any = false;
                while (Next(appointments, any, result, out appointment))
                {
                    any = true;
                    if (appointment == null) result.Unreadable++;
                    else
                    {
                        reached = appointment.Start;
                        if (InPeriod(appointment, query) && Mentions(appointment, words)) found.Add(appointment);
                    }
                    if (Clock() >= deadline)
                    {
                        result.TimedOut = true;
                        break;
                    }
                    yield return true;
                }
                if (result.TimedOut || result.Interrupted) result.CutAt = reached ?? query.From;
            }
        }

        private static bool Next(IEnumerator<Appointment> appointments, bool any, CalendarResult result, out Appointment appointment)
        {
            appointment = null;
            try
            {
                if (!appointments.MoveNext()) return false;
                appointment = appointments.Current;
                return true;
            }
            catch (Exception ex) when (any && !(ex is OperationCanceledException))
            {
                TraceLog.Write("calendar interrupted: " + ex.GetType().Name + " 0x" + ex.HResult.ToString("X8"), "Calendar");
                result.Interrupted = true;
                return false;
            }
        }

        private static bool InPeriod(Appointment a, CalendarQuery query)
            => a.Start < query.To && (a.End > query.From || a.Start >= query.From);

        // Word by word: "Jane Smith" is "Smith, Jane" in many address books.
        private static bool Mentions(Appointment a, string[] words)
        {
            var text = string.Join("\n", a.Subject, a.Location, a.Organizer, a.Attendees);
            return words.All(word => text.IndexOf(word, StringComparison.CurrentCultureIgnoreCase) >= 0);
        }
    }
}
