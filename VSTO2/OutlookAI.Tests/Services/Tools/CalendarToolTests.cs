using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Services;
using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    public class CalendarToolTests
    {
        private static readonly DateTime Monday = new DateTime(2026, 5, 4);

        private readonly Surface _surface = new Surface();

        private async Task<JObject> Run(IOutlookTool tool, string args)
        {
            var json = await new ToolDispatcher(new[] { tool }, _surface).DispatchAsync(tool.Name, args.Replace('\'', '"'), CancellationToken.None);
            return ToolArgsJson.Parse(json);
        }

        private static string Local(DateTime time) => new DateTimeOffset(DateTime.SpecifyKind(time, DateTimeKind.Local)).ToString("yyyy-MM-ddTHH:mmzzz");

        // ---------- search ----------

        [Fact]
        public async Task Search_PassesThePeriodOn_WithTheLastDayIncluded()
        {
            await Run(new OutlookSearchCalendarTool(), "{'date_from':'2026-05-04','date_to':'2026-05-08','query':' Smith ','calendar':'open_in_outlook'}");

            Assert.Equal(Monday, _surface.Query.From);
            Assert.Equal(new DateTime(2026, 5, 9), _surface.Query.To);
            Assert.Equal("Smith", _surface.Query.Text);
            Assert.True(_surface.Query.OpenInOutlook);
        }

        [Theory]
        [InlineData("2026-05-04T13:30", 13, 30)]
        [InlineData("2026-05-04 13:30:15", 13, 30)]
        public async Task Times_WithoutAnOffset_AreLocal(string from, int hour, int minute)
        {
            await Run(new OutlookSearchCalendarTool(), "{'date_from':'" + from + "','date_to':'2026-05-04'}");

            Assert.Equal(Monday.AddHours(hour).AddMinutes(minute), _surface.Query.From.AddSeconds(-_surface.Query.From.Second));
        }

        [Fact]
        public async Task Times_WithAnOffset_AreConverted()
        {
            await Run(new OutlookSearchCalendarTool(), "{'date_from':'2026-05-04T13:30:00-07:00','date_to':'2026-05-06T00:00:00Z'}");

            Assert.Equal(TimeZoneInfo.ConvertTimeFromUtc(new DateTime(2026, 5, 4, 20, 30, 0), TimeZoneInfo.Local), _surface.Query.From);
            Assert.Equal(TimeZoneInfo.ConvertTimeFromUtc(new DateTime(2026, 5, 6), TimeZoneInfo.Local), _surface.Query.To);
        }

        [Theory]
        [InlineData("{'date_from':'05/04/2026','date_to':'2026-05-08'}")]
        [InlineData("{'date_from':'2026-13-04','date_to':'2026-05-08'}")]
        [InlineData("{'date_from':'tomorrow','date_to':'2026-05-08'}")]
        [InlineData("{'date_to':'2026-05-08'}")]
        [InlineData("{'date_from':'2026-05-08','date_to':'2026-05-04'}")]
        public async Task Search_UnclearPeriod_IsRefused(string args)
        {
            var json = await Run(new OutlookSearchCalendarTool(), args);

            Assert.Equal("invalid_arguments", (string)json["error"]["code"]);
            Assert.Null(_surface.Query);
        }

        [Fact]
        public async Task Search_WritesAppointments_WithTheWeekday_AndWithoutEmptyFields()
        {
            _surface.Result.Appointments = new[]
            {
                new Appointment { Id = "x1", Subject = "Closing", Start = Monday.AddHours(9), End = Monday.AddHours(10), Location = "Room 2", Recurring = true },
                new Appointment { Id = "x2", Subject = "Conference", Start = Monday, End = Monday.AddDays(2), AllDay = true, ShowAs = "free", Private = true },
            };

            var json = await Run(new OutlookSearchCalendarTool(), "{'date_from':'2026-05-04','date_to':'2026-05-08'}");

            var closing = (JObject)json["appointments"][0];
            Assert.Equal("x1", (string)closing["id"]);
            Assert.Equal("Monday", (string)closing["day"]);
            Assert.Equal(Local(Monday.AddHours(9)), (string)closing["start"]);
            Assert.Equal(Local(Monday.AddHours(10)), (string)closing["end"]);
            Assert.True((bool)closing["recurring"]);
            Assert.Null(closing["organizer"]);
            Assert.Null(closing["private"]);

            var conference = json["appointments"][1];
            Assert.Equal("2026-05-04", (string)conference["start"]);
            Assert.Equal("2026-05-05", (string)conference["last_day"]);
            Assert.Null(conference["end"]);
            Assert.True((bool)conference["private"]);
            Assert.True((bool)json["complete"]);
        }

        [Fact]
        public async Task Search_MaxResults_KeepsTheEndThatWasAskedFor()
        {
            _surface.Result.Appointments = Enumerable.Range(0, 5).Select(i => new Appointment { Subject = "a" + i, Start = Monday.AddDays(i), End = Monday.AddDays(i) }).ToList();

            var first = await Run(new OutlookSearchCalendarTool(), "{'date_from':'2026-05-04','date_to':'2026-05-08','max_results':2}");
            var last = await Run(new OutlookSearchCalendarTool(), "{'date_from':'2026-05-04','date_to':'2026-05-08','max_results':2,'sort_order':'latest'}");

            Assert.Equal(new[] { "a0", "a1" }, first["appointments"].Select(a => (string)a["subject"]));
            Assert.Equal(new[] { "a4", "a3" }, last["appointments"].Select(a => (string)a["subject"]));
            Assert.Equal(5, (int)first["total"]);
            Assert.True((bool)first["truncated"]);
        }

        [Fact]
        public async Task IncompleteCalendar_IsSaidToBeIncomplete()
        {
            _surface.Result.Unreadable = 2;

            var search = await Run(new OutlookSearchCalendarTool(), "{'date_from':'2026-05-04','date_to':'2026-05-08'}");
            var free = await Run(FreeTimeTool(Monday), "{'date_from':'2026-05-04','date_to':'2026-05-08','duration_minutes':30}");

            foreach (var json in new[] { search, free })
            {
                Assert.False((bool)json["complete"]);
                Assert.Contains("2 appointments could not be read", (string)json["incomplete_reason"]);
            }
        }

        // ---------- read ----------

        [Fact]
        public async Task Read_GivesNotesAndAttendees()
        {
            _surface.Detail = new AppointmentDetail
            {
                Appointment = new Appointment { Id = "x1", Subject = "Closing", Start = Monday, End = Monday.AddHours(1), Attendees = "Bob; Carol" },
                Notes = "Bring the deed",
                ReminderMinutes = 15,
            };

            var json = await Run(new OutlookReadAppointmentTool(), "{'appointment_id':'x1'}");

            Assert.Equal("Bob; Carol", (string)json["attendees"]);
            Assert.Equal("Bring the deed", (string)json["notes"]);
            Assert.Equal(15, (int)json["reminder_minutes"]);
            Assert.Equal("invalid_arguments", (string)(await Run(new OutlookReadAppointmentTool(), "{}"))["error"]["code"]);
        }

        // ---------- free time ----------

        private static OutlookFindFreeTimeTool FreeTimeTool(DateTime now) => new OutlookFindFreeTimeTool { Clock = () => now };

        [Fact]
        public async Task FreeTime_NeverOffersThePast()
        {
            var json = await Run(FreeTimeTool(Monday.AddHours(13).AddMinutes(7)), "{'date_from':'2026-05-04','date_to':'2026-05-04','duration_minutes':60}");

            var free = Assert.Single(json["free"]);
            Assert.Equal(Local(Monday.AddHours(13).AddMinutes(15)), (string)free["start"]);
            Assert.Equal(Local(Monday.AddHours(17)), (string)free["end"]);
            Assert.Equal(225, (int)free["minutes"]);

            var over = await Run(FreeTimeTool(Monday.AddDays(3)), "{'date_from':'2026-05-04','date_to':'2026-05-04','duration_minutes':60}");
            Assert.Equal("invalid_arguments", (string)over["error"]["code"]);
        }

        [Fact]
        public async Task FreeTime_TakesOtherHours_AndRefusesUnclearOnes()
        {
            var evening = await Run(FreeTimeTool(Monday), "{'date_from':'2026-05-04','date_to':'2026-05-04','duration_minutes':60,'day_start':'18:00','day_end':'24:00'}");
            var unclear = await Run(FreeTimeTool(Monday), "{'date_from':'2026-05-04','date_to':'2026-05-04','duration_minutes':60,'day_start':'9am'}");

            Assert.Equal(360, (int)Assert.Single(evening["free"])["minutes"]);
            Assert.Equal("invalid_arguments", (string)unclear["error"]["code"]);
        }

        [Fact]
        public async Task FreeTime_NamesWhatOutlookShowsAsFree()
        {
            _surface.Result.Appointments = new[]
            {
                new Appointment { Subject = "Gym", Start = Monday.AddHours(12), End = Monday.AddHours(13), ShowAs = "free" },
                new Appointment { Subject = "TRIAL", Start = Monday, End = Monday.AddDays(1), AllDay = true, ShowAs = "free" },
                new Appointment { Subject = "Off", Start = Monday, End = Monday.AddDays(1), AllDay = true, ShowAs = "free", Cancelled = true },
            };

            var json = await Run(FreeTimeTool(Monday), "{'date_from':'2026-05-04','date_to':'2026-05-04','duration_minutes':60}");

            Assert.Single(json["free"]);
            Assert.Equal(new[] { "TRIAL", "Gym" }, json["not_counted_as_busy"].Select(a => (string)a["subject"]));
            Assert.Equal(2, (int)json["not_counted_as_busy_total"]);
        }

        [Fact]
        public async Task FreeTime_OffersNothingPastWhereReadingStopped()
        {
            _surface.Result.TimedOut = true;
            _surface.Result.CutAt = Monday.AddHours(11);

            var json = await Run(FreeTimeTool(Monday), "{'date_from':'2026-05-04','date_to':'2026-05-08','duration_minutes':60}");

            Assert.Equal(Local(Monday.AddHours(11)), (string)Assert.Single(json["free"])["end"]);
            Assert.Contains(Local(Monday.AddHours(11)), (string)json["incomplete_reason"]);
        }

        [Theory]
        [InlineData("{'date_from':'2026-05-04','date_to':'2026-05-08','duration_minutes':1440}")]
        [InlineData("{'date_from':'2026-05-09','date_to':'2026-05-10','duration_minutes':60}")]
        public async Task FreeTime_ThatCouldNeverFit_IsAnError_NotAFullCalendar(string args)
        {
            Assert.Equal("invalid_arguments", (string)(await Run(FreeTimeTool(Monday), args))["error"]["code"]);
        }

        [Fact]
        public async Task FreeTime_LongPeriods_AreCutAndSaidToBe()
        {
            var json = await Run(FreeTimeTool(Monday), "{'date_from':'2026-05-04','date_to':'2026-12-31','duration_minutes':60}");

            Assert.Equal(40, json["free"].Count());
            Assert.True((bool)json["truncated"]);
        }

        // ---------- new appointment ----------

        [Fact]
        public async Task NewAppointment_OpensAWindow_AndSaysItIsNotSaved()
        {
            var json = await Run(new OutlookNewAppointmentTool(),
                "{'subject':' Webinar ','start':'2026-05-04T14:00','end':'2026-05-04T15:30','location':'Zoom','notes':'Link','show_as':'tentative','category':'Training','reminder_minutes':10}");

            var opened = Assert.Single(_surface.Opened);
            Assert.Equal("Webinar", opened.Subject);
            Assert.Equal(Monday.AddHours(14), opened.Start);
            Assert.Equal(Monday.AddHours(15.5), opened.End);
            Assert.Equal(new[] { "Zoom", "Link", "tentative", "Training" }, new[] { opened.Location, opened.Notes, opened.ShowAs, opened.Category });
            Assert.Equal(10, opened.ReminderMinutes);
            Assert.True((bool)json["opened"]);
            Assert.False((bool)json["saved"]);
            Assert.Contains("Save & Close", (string)json["next"]);
        }

        [Fact]
        public async Task NewAppointment_DefaultsToHalfAnHour_WithTheUsersOwnReminder()
        {
            await Run(new OutlookNewAppointmentTool(), "{'subject':'Call','start':'2026-05-04T14:00'}");

            Assert.Equal(Monday.AddHours(14.5), _surface.Opened.Single().End);
            Assert.Null(_surface.Opened.Single().ReminderMinutes);
        }

        [Theory]
        [InlineData("{'subject':'Trip','start':'2026-05-04','all_day':true}", 1)]
        [InlineData("{'subject':'Trip','start':'2026-05-04','end':'2026-05-06','all_day':true}", 3)]
        [InlineData("{'subject':'Trip','start':'2026-05-04T09:00','end':'2026-05-04T17:00','all_day':true}", 1)]
        [InlineData("{'subject':'Trip','start':'2026-05-04T00:00:00+14:00','end':'2026-05-04T23:59:00-12:00','all_day':true}", 1)]
        public async Task NewAppointment_AllDay_CoversWholeDays(string args, int days)
        {
            var json = await Run(new OutlookNewAppointmentTool(), args);

            var opened = _surface.Opened.Single();
            Assert.True(opened.AllDay);
            Assert.Equal(Monday, opened.Start);
            Assert.Equal(Monday.AddDays(days), opened.End);
            Assert.Equal(Monday.AddDays(days - 1).ToString("yyyy-MM-dd"), (string)json["last_day"]);
        }

        [Theory]
        [InlineData("{'start':'2026-05-04T14:00'}")]
        [InlineData("{'subject':'Call'}")]
        [InlineData("{'subject':'Call','start':'next Tuesday'}")]
        [InlineData("{'subject':'Call','start':'2026-05-04T14:00','end':'2026-05-04T13:00'}")]
        public async Task NewAppointment_Unclear_OpensNothing(string args)
        {
            var json = await Run(new OutlookNewAppointmentTool(), args);

            Assert.Equal("invalid_arguments", (string)json["error"]["code"]);
            Assert.Empty(_surface.Opened);
        }

        [Fact]
        public async Task NewAppointment_NamesWhatIsThereAlready()
        {
            _surface.Result.Appointments = new[]
            {
                new Appointment { Subject = "Lunch", Start = Monday.AddHours(14), End = Monday.AddHours(15) },
                new Appointment { Subject = "Holiday", Start = Monday, End = Monday.AddDays(1), AllDay = true, ShowAs = "free" },
                new Appointment { Subject = "webinar", Start = Monday.AddHours(14), End = Monday.AddHours(15), ShowAs = "free" },
            };

            var json = await Run(new OutlookNewAppointmentTool(), "{'subject':'Webinar','start':'2026-05-04T14:00'}");

            var there = json["already_in_calendar_then"];
            Assert.Equal(new[] { "webinar", "Lunch", "Holiday" }, there["appointments"].Select(a => (string)a["subject"]));
            Assert.Equal(3, (int)there["total"]);
            Assert.True((bool)there["complete"]);
        }

        [Fact]
        public async Task NewAppointment_SaysWhenTheListIsCutOrIncomplete()
        {
            _surface.Result.Appointments = Enumerable.Range(0, 12).Select(i => new Appointment { Subject = "a" + i, Start = Monday, End = Monday.AddDays(1) }).ToList();
            _surface.Result.Unreadable = 1;

            var there = (await Run(new OutlookNewAppointmentTool(), "{'subject':'Trip','start':'2026-05-04','all_day':true}"))["already_in_calendar_then"];

            Assert.Equal(8, there["appointments"].Count());
            Assert.Equal(12, (int)there["total"]);
            Assert.False((bool)there["complete"]);
        }

        [Fact]
        public async Task NewAppointment_OpensEvenIfTheCalendarCantBeRead()
        {
            _surface.ReadFails = new MailAccessException("calendar_unavailable", "offline");

            var json = await Run(new OutlookNewAppointmentTool(), "{'subject':'Webinar','start':'2026-05-04T14:00'}");

            Assert.Single(_surface.Opened);
            Assert.StartsWith("unknown", (string)json["already_in_calendar_then"]);
        }

        [Fact]
        public async Task EveryCalendarTool_IsBothOfferedAndRegistered()
        {
            var offered = ToolCatalogSchema.BuildResponsesToolsArray(includeWriteTools: false).Select(t => (string)t["name"]).ToList();
            var host = new OutlookToolHost(_surface, includeWriteTools: false);

            foreach (var name in new[] { "outlook_search_calendar", "outlook_read_appointment", "outlook_find_free_time", "outlook_new_appointment" })
            {
                Assert.Contains(name, offered);
                Assert.Contains("invalid_arguments", await host.DispatchAsync(name, "{}", CancellationToken.None));
            }
            Assert.Equal(16, offered.Count);
        }

        private sealed class Surface : MinimalSurface
        {
            public CalendarResult Result { get; } = new CalendarResult { Calendar = "Calendar" };
            public AppointmentDetail Detail { get; set; }
            public CalendarQuery Query { get; private set; }
            public Exception ReadFails { get; set; }
            public List<NewAppointment> Opened { get; } = new List<NewAppointment>();

            public override CalendarResult ReadCalendar(CalendarQuery query, CancellationToken ct = default(CancellationToken))
            {
                Query = query;
                if (ReadFails != null) throw ReadFails;
                return Result;
            }

            public override AppointmentDetail ReadAppointment(string appointmentId, CancellationToken ct = default(CancellationToken)) => Detail;

            public override void OpenNewAppointment(NewAppointment appointment, CancellationToken ct = default(CancellationToken)) => Opened.Add(appointment);
        }
    }
}
