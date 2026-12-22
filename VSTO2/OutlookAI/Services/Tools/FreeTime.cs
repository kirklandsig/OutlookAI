using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Services.Tools
{
    internal struct FreeSlot
    {
        public DateTime Start;
        public DateTime End;
    }

    internal static class FreeTime
    {
        /// <summary>The gaps of at least that length between appointments, within the hours of each day.</summary>
        public static IEnumerable<FreeSlot> Find(IEnumerable<Appointment> appointments, DateTime from, DateTime to,
            TimeSpan dayStart, TimeSpan dayEnd, bool weekends, TimeSpan length)
        {
            var taken = appointments.Where(a => a.TakesTime && a.End > a.Start).OrderBy(a => a.Start).ToList();
            for (var day = from.Date; day < to; day = day.AddDays(1))
            {
                if (!weekends && (day.DayOfWeek == DayOfWeek.Saturday || day.DayOfWeek == DayOfWeek.Sunday)) continue;
                var free = Later(day + dayStart, from);
                var close = Earlier(day + dayEnd, to);
                foreach (var appointment in taken)
                {
                    if (appointment.End <= free) continue;
                    if (appointment.Start >= close) break;
                    if (appointment.Start - free >= length) yield return new FreeSlot { Start = free, End = appointment.Start };
                    free = appointment.End;
                }
                if (close - free >= length) yield return new FreeSlot { Start = free, End = close };
            }
        }

        public static bool OnlyWeekend(DateTime from, DateTime to)
        {
            for (var day = from.Date; day < to; day = day.AddDays(1))
                if (day.DayOfWeek != DayOfWeek.Saturday && day.DayOfWeek != DayOfWeek.Sunday) return false;
            return true;
        }

        private static DateTime Later(DateTime a, DateTime b) => a > b ? a : b;
        private static DateTime Earlier(DateTime a, DateTime b) => a < b ? a : b;
    }
}
