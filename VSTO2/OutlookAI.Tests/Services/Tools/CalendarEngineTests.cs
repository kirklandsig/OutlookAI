using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using OutlookAI.Services;
using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    public class CalendarEngineTests
    {
        private static readonly DateTime Monday = new DateTime(2026, 5, 4);

        private static Appointment Item(string subject, DateTime start, double hours = 1)
            => new Appointment { Subject = subject, Start = start, End = start.AddHours(hours) };

        private static CalendarResult Read(FakeCalendar calendar, string text = null, Func<DateTime> clock = null, CancellationToken ct = default(CancellationToken), bool open = false)
        {
            var marshaller = new OutlookThreadMarshaller(new SynchronizationContext(), Thread.CurrentThread.ManagedThreadId);
            var engine = new CalendarEngine(new UiSlices(marshaller), calendar);
            if (clock != null) engine.Clock = clock;
            return engine.Read(new CalendarQuery { From = Monday, To = Monday.AddDays(1), Text = text, OpenInOutlook = open }, ct);
        }

        private static string[] Subjects(CalendarResult result) => result.Appointments.Select(a => a.Subject).ToArray();

        [Fact]
        public void KeepsWhatTouchesThePeriod_InOrder()
        {
            var result = Read(new FakeCalendar(
                Item("ends as it starts", Monday.AddHours(-1)),
                Item("overnight", Monday.AddHours(-2), 4),
                Item("late", Monday.AddHours(16)),
                Item("early", Monday.AddHours(8)),
                Item("reminder", Monday, 0),
                Item("next day", Monday.AddDays(1))));

            Assert.Equal(new[] { "overnight", "reminder", "early", "late" }, Subjects(result));
            Assert.True(result.Complete);
            Assert.Equal("Calendar in jane@example.com", result.Calendar);
        }

        [Fact]
        public void AsksOutlookForADayMoreOnEachSide_AndForAttendeesOnlyWhenSearching()
        {
            var calendar = new FakeCalendar(Item("a", Monday));

            Read(calendar);
            Assert.Equal(Monday.AddDays(-1), calendar.From);
            Assert.Equal(Monday.AddDays(2), calendar.To);
            Assert.False(calendar.WithAttendees);

            Read(calendar, "a");
            Assert.True(calendar.WithAttendees);
        }

        [Fact]
        public void Text_MatchesSubjectLocationOrganizerAndAttendees()
        {
            var bySubject = Item("Smith closing", Monday);
            var byPlace = Item("b", Monday); byPlace.Location = "SMITH building";
            var byOrganizer = Item("c", Monday); byOrganizer.Organizer = "Jane Smith";
            var byAttendee = Item("d", Monday); byAttendee.Attendees = "Bob; Al Smith";

            var result = Read(new FakeCalendar(bySubject, byPlace, byOrganizer, byAttendee, Item("other", Monday)), " smith ");

            Assert.Equal(4, result.Appointments.Count);
            Assert.DoesNotContain("other", Subjects(result));
        }

        [Fact]
        public void Text_FindsNamesWrittenTheOtherWayRound()
        {
            var lunch = Item("Lunch", Monday); lunch.Attendees = "Smith, Jane; Bob";

            Assert.Equal(new[] { "Lunch" }, Subjects(Read(new FakeCalendar(lunch, Item("Jane alone", Monday)), "jane smith")));
        }

        [Fact]
        public void Text_ThatIsAnAddress_IsNotACompleteSearch()
        {
            Assert.False(Read(new FakeCalendar(Item("a", Monday)), "jane@example.com").Complete);
            Assert.True(Read(new FakeCalendar(Item("a", Monday)), "jane").Complete);
        }

        [Fact]
        public void OpenCalendarWithNothingInIt_IsNotCalledEmpty()
        {
            Assert.True(Read(new FakeCalendar(), open: true).NothingVisible);
            Assert.False(Read(new FakeCalendar(), open: true).Complete);
            Assert.True(Read(new FakeCalendar()).Complete);
            Assert.True(Read(new FakeCalendar(Item("last year", Monday.AddYears(-1))), open: true).Complete);
        }

        [Fact]
        public void UnreadableAppointments_AreReported()
        {
            var result = Read(new FakeCalendar(Item("a", Monday), null, Item("b", Monday)));

            Assert.Equal(new[] { "a", "b" }, Subjects(result));
            Assert.Equal(1, result.Unreadable);
            Assert.False(result.Complete);
        }

        [Fact]
        public void FailurePartway_KeepsWhatWasRead_AndSaysSo()
        {
            var result = Read(new FakeCalendar(Item("a", Monday)) { FailsAtEnd = new COMException("offline") });

            Assert.Equal(new[] { "a" }, Subjects(result));
            Assert.True(result.Interrupted);
            Assert.False(result.Complete);
            Assert.Equal(Monday, result.CutAt);
        }

        [Fact]
        public void FailureAtTheStart_IsAnError_NotAnEmptyCalendar()
        {
            var error = Assert.Throws<MailAccessException>(() => Read(new FakeCalendar { FailsAtEnd = new COMException("offline") }));

            Assert.Equal("calendar_unavailable", error.Code);
        }

        [Fact]
        public void TimeLimit_StopsAndSaysSo()
        {
            var now = new DateTime(2026, 1, 1);
            var calendar = new FakeCalendar(Item("a", Monday), Item("b", Monday.AddHours(3)), Item("c", Monday.AddHours(5))) { OnRead = () => now += TimeSpan.FromSeconds(20) };

            var result = Read(calendar, clock: () => now);

            Assert.True(result.TimedOut);
            Assert.False(result.Complete);
            Assert.Equal(Monday.AddHours(3), result.CutAt);
            Assert.Equal(new[] { "a", "b" }, Subjects(result));
        }

        [Fact]
        public void Stop_EndsTheRead()
        {
            using (var cts = new CancellationTokenSource())
            {
                var calendar = new FakeCalendar(Item("a", Monday), Item("b", Monday)) { OnRead = cts.Cancel };
                Assert.ThrowsAny<OperationCanceledException>(() => Read(calendar, ct: cts.Token));
            }
        }

        private sealed class FakeCalendar : ICalendarReader
        {
            private readonly Appointment[] _items;

            public FakeCalendar(params Appointment[] items) { _items = items; }

            public Exception FailsAtEnd;
            public Action OnRead;
            public DateTime From, To;
            public bool WithAttendees;

            public string Describe(bool openInOutlook, out bool empty)
            {
                empty = _items.Length == 0;
                return "Calendar in jane@example.com";
            }

            public IEnumerable<Appointment> Read(bool openInOutlook, DateTime from, DateTime to, bool withAttendees)
            {
                From = from;
                To = to;
                WithAttendees = withAttendees;
                foreach (var item in _items)
                {
                    OnRead?.Invoke();
                    yield return item;
                }
                if (FailsAtEnd != null) throw FailsAtEnd;
            }
        }
    }
}
