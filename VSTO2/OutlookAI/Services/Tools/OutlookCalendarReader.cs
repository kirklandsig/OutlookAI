using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// The calendar through the Outlook object model. Reads, and opens a new
    /// appointment for the user to save; it never saves, sends or deletes.
    /// </summary>
    internal sealed class OutlookCalendarReader : ICalendarReader
    {
        private const int MaxNotesChars = 32 * 1024;
        private const string OccurrenceFormat = "yyyy-MM-ddTHH:mm";

        private readonly Outlook.Application _application;
        private readonly Outlook.Explorer _explorer;
        private readonly IdResolver _ids;

        public OutlookCalendarReader(Outlook.Application application, Outlook.Explorer explorer, IdResolver ids)
        {
            _application = application;
            _explorer = explorer;
            _ids = ids;
        }

        public string Describe(bool openInOutlook, out bool empty)
        {
            var folder = Folder(openInOutlook);
            Outlook.Items items = null;
            Outlook.Store store = null;
            try
            {
                items = folder.Items;
                empty = items.Count == 0;
                // A colleague's calendar is called "Calendar" as well.
                var name = folder.Name ?? "";
                try
                {
                    store = folder.Store;
                    return name + " in " + store.DisplayName;
                }
                catch (Exception) { return name + " (unknown mailbox)"; }
            }
            finally
            {
                OutlookMailReader.Release(store);
                OutlookMailReader.Release(items);
                OutlookMailReader.Release(folder);
            }
        }

        private Outlook.MAPIFolder Folder(bool openInOutlook)
        {
            if (!openInOutlook) return _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
            var open = (_explorer ?? _application.ActiveExplorer())?.CurrentFolder as Outlook.MAPIFolder;
            if (open == null || open.DefaultItemType != Outlook.OlItemType.olAppointmentItem)
                throw new MailAccessException("no_calendar_open",
                    "The folder open in Outlook is not a calendar. Ask the user to open that calendar in Outlook first, or use the default calendar.");
            return open;
        }

        public IEnumerable<Appointment> Read(bool openInOutlook, DateTime from, DateTime to, bool withAttendees)
        {
            Outlook.MAPIFolder folder = null;
            Outlook.Items all = null, inPeriod = null;
            try
            {
                folder = Folder(openInOutlook);
                var storeId = folder.StoreID;
                all = folder.Items;
                // Sorted by start first: without it Outlook doesn't expand series.
                all.Sort("[Start]", false);
                all.IncludeRecurrences = true;
                inPeriod = all.Restrict("[Start] < '" + FilterDate(to) + "' AND [End] > '" + FilterDate(from) + "'");

                // Count and foreach don't work here: a series may never end.
                for (var item = inPeriod.GetFirst(); item != null; item = inPeriod.GetNext())
                {
                    var appointment = item as Outlook.AppointmentItem;
                    if (appointment == null)
                    {
                        OutlookMailReader.Release(item);
                        continue;
                    }
                    yield return TryDescribe(appointment, storeId, withAttendees);
                }
            }
            finally
            {
                OutlookMailReader.Release(inPeriod);
                OutlookMailReader.Release(all);
                OutlookMailReader.Release(folder);
            }
        }

        // Year first: Windows reads it the same way in every region.
        internal static string FilterDate(DateTime date) => date.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);

        private Appointment TryDescribe(Outlook.AppointmentItem item, string storeId, bool withAttendees)
        {
            try
            {
                // A series that wasn't expanded: its own start says nothing about this period.
                if (item.RecurrenceState == Outlook.OlRecurrenceState.olApptMaster) return null;
                return Describe(item, storeId, withAttendees);
            }
            catch (Exception) { return null; }
            finally { OutlookMailReader.Release(item); }
        }

        private Appointment Describe(Outlook.AppointmentItem item, string storeId, bool withAttendees)
        {
            var start = item.Start;
            var recurring = item.IsRecurring;
            var meeting = item.MeetingStatus;
            return new Appointment
            {
                // Every occurrence of a series has the id of the series.
                Id = _ids.Shorten(item.EntryID, storeId) + (recurring ? "@" + start.ToString(OccurrenceFormat, CultureInfo.InvariantCulture) : ""),
                Subject = item.Subject ?? "",
                Location = item.Location ?? "",
                Organizer = item.Organizer ?? "",
                Attendees = withAttendees ? Attendees(item) : "",
                Start = start,
                End = item.End,
                AllDay = item.AllDayEvent,
                ShowAs = ShowAs(item.BusyStatus),
                Response = Response(item.ResponseStatus),
                Categories = item.Categories ?? "",
                Recurring = recurring,
                Private = item.Sensitivity == Outlook.OlSensitivity.olPrivate,
                Cancelled = meeting == Outlook.OlMeetingStatus.olMeetingCanceled || meeting == Outlook.OlMeetingStatus.olMeetingReceivedAndCanceled,
            };
        }

        private static string Attendees(Outlook.AppointmentItem item)
        {
            var optional = item.OptionalAttendees;
            return (item.RequiredAttendees ?? "") + (string.IsNullOrEmpty(optional) ? "" : "; " + optional);
        }

        public AppointmentDetail ReadDetail(string appointmentId)
        {
            var parts = (appointmentId ?? "").Split('@');
            MailItemId id;
            if (!_ids.TryResolve(parts[0], out id))
                throw new MailAccessException("appointment_not_found", "Unknown appointment_id. Use an id from outlook_search_calendar.");
            object opened = null;
            Outlook.AppointmentItem item = null;
            try
            {
                opened = _application.Session.GetItemFromID(id.EntryId, OutlookMailReader.Store(id.StoreId));
                item = opened as Outlook.AppointmentItem;
                if (item != null && parts.Length > 1) item = Occurrence(item, parts[1]);
                if (item == null) throw NotFound(null);

                var notes = item.Body ?? "";
                return new AppointmentDetail
                {
                    Appointment = Describe(item, id.StoreId, withAttendees: true),
                    Notes = notes.Length > MaxNotesChars ? notes.Substring(0, MaxNotesChars) : notes,
                    NotesTruncated = notes.Length > MaxNotesChars,
                    ReminderMinutes = item.ReminderSet ? item.ReminderMinutesBeforeStart : (int?)null,
                };
            }
            catch (COMException ex) { throw NotFound(ex); }
            finally
            {
                // A series that stays open gives out old copies of its occurrences.
                if (!ReferenceEquals(item, opened)) OutlookMailReader.Release(item);
                OutlookMailReader.Release(opened);
            }
        }

        private static MailAccessException NotFound(Exception inner)
            => new MailAccessException("appointment_not_found",
                "Outlook could not open that appointment; it may have been moved or deleted. Search the calendar again.", inner);

        private static Outlook.AppointmentItem Occurrence(Outlook.AppointmentItem series, string startText)
        {
            DateTime start;
            if (series.RecurrenceState != Outlook.OlRecurrenceState.olApptMaster
                || !DateTime.TryParseExact(startText, OccurrenceFormat, CultureInfo.InvariantCulture, DateTimeStyles.None, out start))
                return series;
            var pattern = series.GetRecurrencePattern();
            Outlook.Exceptions exceptions = null;
            try
            {
                try { return pattern.GetOccurrence(start); }
                catch (COMException) { /* an occurrence that was moved is only listed as an exception */ }
                exceptions = pattern.Exceptions;
                foreach (Outlook.Exception changed in exceptions)
                {
                    try
                    {
                        if (changed.Deleted) continue;
                        var occurrence = changed.AppointmentItem;
                        if (occurrence.Start == start) return occurrence;
                        OutlookMailReader.Release(occurrence);
                    }
                    finally { OutlookMailReader.Release(changed); }
                }
                return null;
            }
            finally
            {
                OutlookMailReader.Release(exceptions);
                OutlookMailReader.Release(pattern);
            }
        }

        /// <summary>Shows a filled-in appointment window. Nothing is in the calendar until the user saves it.</summary>
        public void OpenNew(NewAppointment appointment)
        {
            Outlook.AppointmentItem item = null;
            try
            {
                item = (Outlook.AppointmentItem)_application.CreateItem(Outlook.OlItemType.olAppointmentItem);
                Fill(item, appointment);
                item.Display(false);
            }
            catch (Exception ex)
            {
                try { item?.Close(Outlook.OlInspectorClose.olDiscard); }
                catch (COMException) { }
                throw new MailAccessException("appointment_not_opened", "Outlook did not open the appointment: " + ex.Message, ex);
            }
        }

        internal static void Fill(Outlook.AppointmentItem item, NewAppointment appointment)
        {
            item.Subject = appointment.Subject;
            if (appointment.AllDay) item.AllDayEvent = true;
            item.Start = appointment.Start;
            item.End = appointment.End;
            if (!string.IsNullOrEmpty(appointment.Location)) item.Location = appointment.Location;
            if (!string.IsNullOrEmpty(appointment.Notes)) item.Body = appointment.Notes;
            if (!string.IsNullOrEmpty(appointment.Category)) item.Categories = appointment.Category;
            if (!string.IsNullOrEmpty(appointment.ShowAs)) item.BusyStatus = BusyStatus(appointment.ShowAs);
            if (appointment.ReminderMinutes.HasValue)
            {
                item.ReminderSet = true;
                item.ReminderMinutesBeforeStart = appointment.ReminderMinutes.Value;
            }
        }

        private static string ShowAs(Outlook.OlBusyStatus status)
        {
            switch (status)
            {
                case Outlook.OlBusyStatus.olFree: return "free";
                case Outlook.OlBusyStatus.olTentative: return "tentative";
                case Outlook.OlBusyStatus.olOutOfOffice: return "out_of_office";
                case Outlook.OlBusyStatus.olWorkingElsewhere: return "working_elsewhere";
                default: return "busy";
            }
        }

        private static Outlook.OlBusyStatus BusyStatus(string showAs)
        {
            switch (showAs)
            {
                case "free": return Outlook.OlBusyStatus.olFree;
                case "tentative": return Outlook.OlBusyStatus.olTentative;
                case "out_of_office": return Outlook.OlBusyStatus.olOutOfOffice;
                case "working_elsewhere": return Outlook.OlBusyStatus.olWorkingElsewhere;
                default: return Outlook.OlBusyStatus.olBusy;
            }
        }

        private static string Response(Outlook.OlResponseStatus status)
        {
            switch (status)
            {
                case Outlook.OlResponseStatus.olResponseAccepted: return "accepted";
                case Outlook.OlResponseStatus.olResponseTentative: return "tentative";
                case Outlook.OlResponseStatus.olResponseDeclined: return "declined";
                case Outlook.OlResponseStatus.olResponseNotResponded: return "not_answered";
                default: return "";
            }
        }
    }
}
