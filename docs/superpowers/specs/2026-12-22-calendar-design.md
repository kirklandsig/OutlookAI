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

- `outlook_search_calendar`: a period, optional text (subject, place,
  organizer, attendees; not notes), earliest or latest first, up to 200.
- `outlook_read_appointment`: notes (32 KB), attendees, reminder.
- `outlook_find_free_time`: gaps of a length within the hours of the day
  (09:00-17:00, Monday to Friday unless asked), never in the past, up to 40.
  Tentative, busy and out of office take time; free, working elsewhere,
  cancelled and declined don't.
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
- An appointment that can't be read, a failure partway and the time limit all
  give `complete: false`: a time without an appointment is then not surely
  free. A calendar that can't be opened is an error, not an empty list.

## 5. Along with it

- The instructions of every question now carry the date, time and time zone.
- `outlook_aggregate_messages` takes several groupings and counts them in one
  pass; the `my_mailbox` scope leaves out shared mailboxes.
