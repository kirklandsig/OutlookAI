using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Moq;
using OutlookAI.Services;
using OutlookAI.Services.Tools;
using Xunit;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.Tests.Services.Tools
{
    /// <summary>The Outlook side of the calendar, against mocked Outlook objects.</summary>
    public class OutlookCalendarReaderTests
    {
        private static readonly DateTime Monday = new DateTime(2026, 5, 4);

        private readonly Mock<Outlook.Application> _app = new Mock<Outlook.Application>();
        private readonly Mock<Outlook.NameSpace> _session = new Mock<Outlook.NameSpace>();
        private readonly Mock<Outlook.Items> _items = new Mock<Outlook.Items>();
        private readonly List<string> _calls = new List<string>();
        private readonly IdResolver _ids = new IdResolver();

        public OutlookCalendarReaderTests()
        {
            _app.Setup(a => a.Session).Returns(_session.Object);
            var folder = Folder("Calendar", Outlook.OlItemType.olAppointmentItem);
            folder.Setup(f => f.Items).Returns(_items.Object);
            _session.Setup(s => s.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar)).Returns(folder.Object);
            _items.Setup(i => i.Sort(It.IsAny<string>(), It.IsAny<object>())).Callback((string by, object descending) => _calls.Add("sort " + by + " " + descending));
            _items.SetupSet(i => i.IncludeRecurrences = It.IsAny<bool>()).Callback((bool on) => _calls.Add("recurrences " + on));
        }

        private static Mock<Outlook.MAPIFolder> Folder(string name, Outlook.OlItemType holds, string mailbox = "me@example.com", int count = 1)
        {
            var folder = new Mock<Outlook.MAPIFolder>();
            folder.Setup(f => f.Store).Returns(Mock.Of<Outlook.Store>(s => s.DisplayName == mailbox));
            folder.Setup(f => f.Items).Returns(Mock.Of<Outlook.Items>(i => i.Count == count));
            folder.Setup(f => f.Name).Returns(name);
            folder.Setup(f => f.StoreID).Returns("store");
            folder.Setup(f => f.DefaultItemType).Returns(holds);
            return folder;
        }

        private static Mock<Outlook.AppointmentItem> Item(string subject, DateTime start, bool recurring = false)
        {
            var item = new Mock<Outlook.AppointmentItem>();
            item.Setup(i => i.EntryID).Returns("entry");
            item.Setup(i => i.Subject).Returns(subject);
            item.Setup(i => i.Start).Returns(start);
            item.Setup(i => i.End).Returns(start.AddHours(1));
            item.Setup(i => i.IsRecurring).Returns(recurring);
            if (recurring) item.Setup(i => i.RecurrenceState).Returns(Outlook.OlRecurrenceState.olApptOccurrence);
            item.Setup(i => i.BusyStatus).Returns(Outlook.OlBusyStatus.olBusy);
            return item;
        }

        private void Holds(params Mock<Outlook.AppointmentItem>[] items)
        {
            var found = new Mock<Outlook.Items>();
            var next = 0;
            found.Setup(i => i.GetFirst()).Returns(() => items.Length > 0 ? items[0].Object : null);
            found.Setup(i => i.GetNext()).Returns(() => ++next < items.Length ? items[next].Object : null);
            _items.Setup(i => i.Restrict(It.IsAny<string>())).Callback((string filter) => _calls.Add(filter)).Returns(found.Object);
        }

        private OutlookCalendarReader Reader(Outlook.Explorer explorer = null) => new OutlookCalendarReader(_app.Object, explorer, _ids);

        [Fact]
        public void Read_ExpandsSeries_InTheOrderOutlookNeeds()
        {
            Holds(Item("a", Monday));

            Reader().Read(false, Monday.AddHours(8.5), Monday.AddDays(1), false).ToList();

            Assert.Equal(new[]
            {
                "sort [Start] False",
                "recurrences True",
                "[Start] < '2026-05-05 00:00' AND [End] > '2026-05-04 08:30'",
            }, _calls);
        }

        [Fact]
        public void Read_DescribesEachAppointment()
        {
            var item = Item("Closing", Monday.AddHours(9));
            item.Setup(i => i.Location).Returns("Room 2");
            item.Setup(i => i.Organizer).Returns("Jane");
            item.Setup(i => i.RequiredAttendees).Returns("Bob");
            item.Setup(i => i.OptionalAttendees).Returns("Carol");
            item.Setup(i => i.BusyStatus).Returns(Outlook.OlBusyStatus.olOutOfOffice);
            item.Setup(i => i.ResponseStatus).Returns(Outlook.OlResponseStatus.olResponseDeclined);
            item.Setup(i => i.Sensitivity).Returns(Outlook.OlSensitivity.olPrivate);
            item.Setup(i => i.MeetingStatus).Returns(Outlook.OlMeetingStatus.olMeetingReceivedAndCanceled);
            Holds(item);

            var read = Reader().Read(false, Monday, Monday.AddDays(1), true).Single();

            Assert.Equal(new[] { "Closing", "Room 2", "Jane", "Bob; Carol", "out_of_office", "declined" },
                new[] { read.Subject, read.Location, read.Organizer, read.Attendees, read.ShowAs, read.Response });
            Assert.True(read.Private);
            Assert.True(read.Cancelled);
            Assert.Equal(_ids.Shorten("entry", "store"), read.Id);
        }

        [Fact]
        public void Read_OneThatFails_IsNull_AndTheRestFollow()
        {
            var broken = Item("x", Monday);
            broken.Setup(i => i.Start).Throws(new COMException("no permission"));
            Holds(broken, Item("b", Monday));

            var read = Reader().Read(false, Monday, Monday.AddDays(1), false).ToList();

            Assert.Null(read[0]);
            Assert.Equal("b", read[1].Subject);
        }

        [Fact]
        public void Read_ASeriesOutlookDidNotExpand_CountsAsUnreadable()
        {
            var series = Item("series", Monday, recurring: true);
            series.Setup(i => i.RecurrenceState).Returns(Outlook.OlRecurrenceState.olApptMaster);
            Holds(series);

            Assert.Null(Assert.Single(Reader().Read(false, Monday, Monday.AddDays(1), false)));
        }

        [Fact]
        public void Occurrences_HaveTheirOwnIds_AndAreReopenedByThem()
        {
            Holds(Item("standup", Monday.AddHours(9), recurring: true), Item("standup", Monday.AddDays(1).AddHours(9), recurring: true));
            var series = Item("series", new DateTime(2020, 1, 6, 9, 0, 0), recurring: true);
            series.Setup(i => i.RecurrenceState).Returns(Outlook.OlRecurrenceState.olApptMaster);
            var second = Item("standup Tuesday", Monday.AddDays(1).AddHours(9), recurring: true);
            var pattern = new Mock<Outlook.RecurrencePattern>();
            pattern.Setup(p => p.GetOccurrence(Monday.AddDays(1).AddHours(9))).Returns(second.Object);
            series.Setup(i => i.GetRecurrencePattern()).Returns(pattern.Object);
            _session.Setup(s => s.GetItemFromID("entry", "store")).Returns(series.Object);

            var ids = Reader().Read(false, Monday, Monday.AddDays(2), false).Select(a => a.Id).ToList();
            var detail = Reader().ReadDetail(ids[1]);

            Assert.Equal(2, ids.Distinct().Count());
            Assert.Equal("standup Tuesday", detail.Appointment.Subject);
            Assert.Equal(ids[1], detail.Appointment.Id);
        }

        [Fact]
        public void MovedOccurrence_IsFoundAmongTheExceptions()
        {
            var moved = Monday.AddDays(1).AddHours(15);
            var series = Item("series", new DateTime(2020, 1, 6, 9, 0, 0), recurring: true);
            series.Setup(i => i.RecurrenceState).Returns(Outlook.OlRecurrenceState.olApptMaster);
            var pattern = new Mock<Outlook.RecurrencePattern>();
            pattern.Setup(p => p.GetOccurrence(It.IsAny<DateTime>())).Throws(new COMException("not an occurrence"));
            var deleted = new Mock<Outlook.Exception>();
            deleted.Setup(e => e.Deleted).Returns(true);
            deleted.Setup(e => e.AppointmentItem).Throws(new COMException("deleted"));
            var changed = new Mock<Outlook.Exception>();
            changed.Setup(e => e.AppointmentItem).Returns(Item("moved one", moved, recurring: true).Object);
            var exceptions = new Mock<Outlook.Exceptions>();
            exceptions.Setup(e => e.GetEnumerator()).Returns(() => new[] { deleted.Object, changed.Object }.GetEnumerator());
            pattern.Setup(p => p.Exceptions).Returns(exceptions.Object);
            series.Setup(i => i.GetRecurrencePattern()).Returns(pattern.Object);
            _session.Setup(s => s.GetItemFromID("entry", "store")).Returns(series.Object);
            var id = _ids.Shorten("entry", "store");

            Assert.Equal("moved one", Reader().ReadDetail(id + "@2026-05-05T15:00").Appointment.Subject);
            Assert.Equal("appointment_not_found", Assert.Throws<MailAccessException>(() => Reader().ReadDetail(id + "@2026-05-06T15:00")).Code);
        }

        [Fact]
        public void ReadDetail_CutsLongNotes_AndRefusesUnknownIds()
        {
            var item = Item("a", Monday);
            item.Setup(i => i.Body).Returns(new string('x', 40000));
            item.Setup(i => i.ReminderSet).Returns(true);
            item.Setup(i => i.ReminderMinutesBeforeStart).Returns(15);
            _session.Setup(s => s.GetItemFromID("entry", "store")).Returns(item.Object);

            var detail = Reader().ReadDetail(_ids.Shorten("entry", "store"));

            Assert.Equal(32 * 1024, detail.Notes.Length);
            Assert.True(detail.NotesTruncated);
            Assert.Equal(15, detail.ReminderMinutes);
            Assert.Equal("appointment_not_found", Assert.Throws<MailAccessException>(() => Reader().ReadDetail("made-up")).Code);
        }

        [Fact]
        public void OpenCalendar_IsUsedOnlyIfItIsACalendar()
        {
            bool empty;
            var explorer = new Mock<Outlook.Explorer>();
            explorer.Setup(e => e.CurrentFolder).Returns(Folder("Inbox", Outlook.OlItemType.olMailItem).Object);
            Assert.Equal("no_calendar_open", Assert.Throws<MailAccessException>(() => Reader(explorer.Object).Describe(true, out empty)).Code);
            Assert.Equal("Calendar in me@example.com", Reader(explorer.Object).Describe(false, out empty));

            explorer.Setup(e => e.CurrentFolder).Returns(Folder("Calendar", Outlook.OlItemType.olAppointmentItem, "jane@example.com", 0).Object);
            Assert.Equal("Calendar in jane@example.com", Reader(explorer.Object).Describe(true, out empty));
            Assert.True(empty);
        }

        [Fact]
        public void OpenNew_FillsTheWindow_AndNeverSavesOrSends()
        {
            var item = new Mock<Outlook.AppointmentItem>();
            item.SetupAllProperties();
            _app.Setup(a => a.CreateItem(Outlook.OlItemType.olAppointmentItem)).Returns(item.Object);

            Reader().OpenNew(new NewAppointment
            {
                Subject = "Trip", Start = Monday, End = Monday.AddDays(2), AllDay = true,
                Location = "Albany", Notes = "Hotel", ShowAs = "out_of_office", Category = "Travel", ReminderMinutes = 60,
            });

            Assert.Equal("Trip", item.Object.Subject);
            Assert.True(item.Object.AllDayEvent);
            Assert.Equal(Monday, item.Object.Start);
            Assert.Equal(Monday.AddDays(2), item.Object.End);
            Assert.Equal(new[] { "Albany", "Hotel", "Travel" }, new[] { item.Object.Location, item.Object.Body, item.Object.Categories });
            Assert.Equal(Outlook.OlBusyStatus.olOutOfOffice, item.Object.BusyStatus);
            Assert.True(item.Object.ReminderSet);
            Assert.Equal(60, item.Object.ReminderMinutesBeforeStart);
            item.Verify(i => i.Display(false), Times.Once);
            item.Verify(i => i.Save(), Times.Never);
            item.Verify(i => i.Send(), Times.Never);
        }

        [Fact]
        public void OpenNew_ThatFails_LeavesNothingBehind()
        {
            var item = new Mock<Outlook.AppointmentItem>();
            item.Setup(i => i.Display(It.IsAny<object>())).Throws(new COMException("busy"));
            _app.Setup(a => a.CreateItem(Outlook.OlItemType.olAppointmentItem)).Returns(item.Object);

            var error = Assert.Throws<MailAccessException>(() => Reader().OpenNew(new NewAppointment { Subject = "a", Start = Monday, End = Monday.AddHours(1) }));

            Assert.Equal("appointment_not_opened", error.Code);
            item.Verify(i => i.Close(Outlook.OlInspectorClose.olDiscard), Times.Once);
        }

        [Fact]
        public void OneQuestion_OpensAtMostFiveWindows()
        {
            var item = new Mock<Outlook.AppointmentItem>();
            _app.Setup(a => a.CreateItem(Outlook.OlItemType.olAppointmentItem)).Returns(item.Object);
            var surface = new LiveOutlookSurface(_app.Object,
                new OutlookThreadMarshaller(new SynchronizationContext(), Thread.CurrentThread.ManagedThreadId),
                _ids, null, null, new MailFolderCache());
            var appointment = new NewAppointment { Subject = "a", Start = Monday, End = Monday.AddHours(1) };

            for (var i = 0; i < 5; i++) surface.OpenNewAppointment(appointment);
            Assert.Equal("too_many_windows", Assert.Throws<MailAccessException>(() => surface.OpenNewAppointment(appointment)).Code);
            item.Verify(i => i.Display(false), Times.Exactly(5));

            surface.BeginTurn();
            surface.OpenNewAppointment(appointment);
        }
    }
}
