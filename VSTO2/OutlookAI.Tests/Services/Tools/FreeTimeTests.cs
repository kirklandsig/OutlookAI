using System;
using System.Linq;
using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    public class FreeTimeTests
    {
        private static readonly DateTime Monday = new DateTime(2026, 5, 4);

        private static Appointment Busy(double from, double to, int day = 0, string showAs = "busy")
            => new Appointment { Start = Monday.AddDays(day).AddHours(from), End = Monday.AddDays(day).AddHours(to), ShowAs = showAs };

        private static string Find(Appointment[] appointments, int days = 1, int minutes = 30, bool weekends = false, double from = 0)
            => string.Join(" ", FreeTime.Find(appointments, Monday.AddHours(from), Monday.AddDays(days),
                    TimeSpan.FromHours(9), TimeSpan.FromHours(17), weekends, TimeSpan.FromMinutes(minutes))
                .Select(s => s.Start.ToString("ddHHmm") + "-" + s.End.ToString("HHmm")));

        [Fact]
        public void EmptyDay_IsFreeDuringWorkingHours()
            => Assert.Equal("040900-1700", Find(new Appointment[0]));

        [Fact]
        public void GapsBetweenAppointments()
            => Assert.Equal("041000-1200 041300-1700", Find(new[] { Busy(12, 13), Busy(8, 10) }));

        [Fact]
        public void OverlappingAndNestedAppointments_DontOpenAGap()
            => Assert.Equal("041500-1700", Find(new[] { Busy(9, 15), Busy(10, 11), Busy(14, 15) }));

        [Fact]
        public void GapsThatAreTooShort_AreLeftOut()
            => Assert.Equal("041100-1700", Find(new[] { Busy(9, 10), Busy(10.5, 11) }, minutes: 45));

        [Fact]
        public void GapOfExactlyTheLength_Counts()
            => Assert.Equal("041000-1030 041100-1700", Find(new[] { Busy(9, 10), Busy(10.5, 11) }));

        [Fact]
        public void AllDayAppointment_TakesTheDay()
            => Assert.Equal("050900-1700", Find(new[] { Busy(0, 24) }, days: 2));

        [Fact]
        public void WhatDoesntTakeTime_IsIgnored()
        {
            var cancelled = Busy(9, 17); cancelled.Cancelled = true;
            var declined = Busy(9, 17); declined.Response = "declined";

            Assert.Equal("040900-1700", Find(new[] { cancelled, declined, Busy(9, 17, showAs: "free"), Busy(9, 17, showAs: "working_elsewhere") }));
            Assert.Equal("", Find(new[] { Busy(9, 17, showAs: "tentative") }));
            Assert.Equal("", Find(new[] { Busy(9, 17, showAs: "out_of_office") }));
        }

        [Fact]
        public void Weekends_OnlyWhenAskedFor()
        {
            Assert.Equal(5, Find(new Appointment[0], days: 7).Split(' ').Length);
            Assert.Equal(7, Find(new Appointment[0], days: 7, weekends: true).Split(' ').Length);
        }

        [Fact]
        public void OnlyWeekend_IsTrueForSaturdayAndSunday()
        {
            Assert.True(FreeTime.OnlyWeekend(Monday.AddDays(5), Monday.AddDays(7)));
            Assert.False(FreeTime.OnlyWeekend(Monday.AddDays(5), Monday.AddDays(8)));
        }

        [Fact]
        public void StartsNoEarlierThanAsked()
            => Assert.Equal("041415-1700", Find(new Appointment[0], from: 14.25));
    }
}
