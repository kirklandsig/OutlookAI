# Calendar (design)

**Date:** 2026-12-22 · **Target release:** v2.5.0 · **Issue:** #16

## 1. Goal

The assistant answers questions about the user's calendar, finds free time,
and turns an email (a webinar, a closing, a meeting) into an appointment
without retyping. The user stays the only one who writes to the calendar.

## 2. Decisions

| Question | Decision |
|---|---|
| Can the model write to the calendar? | No. `outlook_new_appointment` opens a filled-in window (`Display`), never `Save` or `Send`. Always on, because it changes nothing. |
| Change, delete, invite, recurring? | Not offered. The user does that in Outlook. |
| Which calendar? | The user's own, or the one open in Outlook's main window (`calendar: "open_in_outlook"`). |
| Who works out gaps, weekdays, time zones? | The add-in, not the model: `outlook_find_free_time`, a `day` on every appointment, offsets converted by `CalendarJson`. |
| Private appointments? | Included and marked `private`. It is the user's own calendar. |
| How many windows? | At most 5 per question. |

## 3. Tools

- `outlook_search_calendar`: a period, optional text (every word in subject,
  place, organizer or attendees; not notes), earliest or latest first, up to
  200. Outlook lists attendees by name, so a search for an address is reported
  as incomplete.
- `outlook_read_appointment`: notes (32 KB), attendees, reminder.
- `outlook_find_free_time`: gaps of a length within the hours of the day
  (09:00-17:00, Monday to Friday unless asked), never in the past, up to 40.
  Tentative, busy and out of office take time; free, working elsewhere,
  cancelled and declined don't. Outlook shows new all-day events as free, so
  what is shown as free comes back in `not_counted_as_busy`. A length or period
  that can never fit is an error, not an empty list.
- `outlook_new_appointment`: returns `saved: false` and what is in the
  calendar at that time already. If the calendar can't be read the window
  opens anyway and the answer says the check failed.

## 4. Reading

`CalendarEngine` runs `ICalendarReader.Read` in short slices on the UI thread
(`UiSlices`, shared with `MailQueryEngine`) for at most 30 seconds.

- `Sort("[Start]")`, then `IncludeRecurrences = true`, then `Restrict`, then
  `GetFirst`/`GetNext`. In another order Outlook doesn't expand series, and
  `Count` is meaningless on an expanded list.
- Filter dates are written `yyyy-MM-dd HH:mm`, which Windows reads the same way
  in every region. The filter covers a day more on each side and the engine
  compares exactly.
- An occurrence has the EntryID of its series, so its id is `<id>@<start>`. It
  is reopened with `GetOccurrence`, or found among the exceptions if it was
  moved.
- Reading goes from early to late. If it stops partway, `CutAt` says where, and
  no free time is offered after it.
- A series that comes back unexpanded counts as unreadable.
- The result names the mailbox, because a colleague's calendar is called
  "Calendar" too. One opened in Outlook that holds nothing at all is reported
  as incomplete: with free/busy permission only, its items may be invisible.
- An all-day event keeps the date as written, whatever offset comes with it.
- An appointment that can't be read, a failure partway and the time limit all
  give `complete: false`: a time without an appointment is then not surely
  free. A calendar that can't be opened is an error, not an empty list.

## 5. Along with it

- The instructions of every question now carry the date, time and time zone.
  The user's own times go without an offset: today's is wrong across a
  daylight saving change.
- `outlook_aggregate_messages` takes several groupings and counts them in one
  pass; the `my_mailbox` scope leaves out shared mailboxes
  and archives.

## 6. Checked in real Outlook (2026-12-22, read-only, counts only)

About five years of a real calendar: the same 79 appointments as with Outlook's
regional date format, 19 of them from series, all reopened by id. The filled-in
window kept every field and was closed unsaved. A year takes under 2 seconds,
the slowest single step 0.7. Not checked: a colleague's calendar, RDS.
