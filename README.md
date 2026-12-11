# calendar-out-of-office

Schedules your Outlook automatic replies from your calendar: when you're on leave for a few days or more, or at a
conference, the reply goes on the evening before and off the morning you're back, with the dates filled in for you.
Teams shows you as Out of office for the same window, with the same message, without anything else to set. It never
touches a reply you set yourself, and by default writes nothing until you've seen it and said yes.

```
calendar-out-of-office plan
```

```
Mode: ask. Automatic replies now: disabled (off).

leave-2027-03-10: leave from Wednesday 10 March, back Monday 15 March (3 weekday(s) away)
  window    Tue 9 Mar 17:30 to Mon 15 Mar 08:00
  outside   everyone (the settings)
  internal  I'm on leave, back on Monday 15 March. For anything urgent, please contact Alex Example.
  external  I'm on leave and back on Monday 15 March; I'll reply to your message when I return.
  days      Wed 10: leave, Thu 11: leave, Fri 12: leave, Sat 13: weekend, Sun 14: weekend

leave-2027-03-10: to ask about: Tue 9 Mar 17:30 to Mon 15 Mar 08:00. `calendar-out-of-office apply leave-2027-03-10 --yes` schedules it.
Writing is possible (MailboxSettings.ReadWrite is in the sign-in).
```

## Install

Windows (x64) only; nothing else is needed.

1. Download `calendar-out-of-office-<version>-win-x64.zip` from [Releases](https://github.com/gareth-jones-zen/calendar-out-of-office/releases).
2. Unzip it to a folder that will stay put, such as `%LOCALAPPDATA%\Programs\calendar-out-of-office`.
3. `calendar-out-of-office config` creates the settings file; write your messages. `calendar-out-of-office sign-in` signs you in (once).
4. `calendar-out-of-office plan` shows each period and its messages; `calendar-out-of-office apply <id> --yes` schedules one
   (`--external-audience` chooses who outside gets it, for that period);
   `calendar-out-of-office autostart on` keeps watching (every 15 minutes, at logon and a minute after each unlock), asking
   about each new period and following changes to ones it has written.

**Permissions** (Microsoft's "Graph Command Line Tools" app; `sign-in` asks for them): Calendars.ReadWrite and
MailboxSettings.Read to read; **MailboxSettings.ReadWrite to schedule a reply**, and Presence.ReadWrite only for the
optional Teams status message. Your organisation may need to approve MailboxSettings.ReadWrite; until then `plan`,
`show` and `run` in ask mode work, and `plan` says a write isn't possible yet. **What's missing is said by kind**
(`plan`, `apply`, a failed status message, and `sign-in`, which ends with a line for each of the two optional
permissions): **not consented** (run `calendar-out-of-office sign-in` and accept the prompt), **needs an admin's
approval** (an admin-only permission, or one users here can't consent to: the line says to ask IT, naming the
permission and the app with its id), **the sign-in has expired**, or **refused by Graph** with the permission held.
A refusal at `sign-in` ("Approval required") no longer fails the sign-in; its summary line says what's missing.

### Upgrading from out-of-office (0.1.x)

The tool was called `out-of-office` until 0.2.0. It knows the reply it wrote only from its state file (fingerprints of
what it wrote, and the wording you approved), so move that file with it: unzip 0.2.0 to
`%LOCALAPPDATA%\Programs\calendar-out-of-office`, point `log_file` and `state_file` at the new names (or move the files),
and check `calendar-out-of-office show` and `plan` say the same as before. Review items keep their `source`; a queued
item's command still names the old exe, so run the new one. Then delete the old folder (and `out-of-office autostart
off` first, if it was on).

## How a period is found

Each day from today is one of: a working day, a weekend (any day not in `working_days`), a bank holiday, leave, a half
day, or a conference.

- **Leave:** your own entries (no one else invited) whose subject matches `leave.subjects` (by default starting
  "Holiday", "Annual leave", "On leave" or "Summer holidays"), covering at least `leave.min_hours` (6) of the day. One
  matching `leave.half_day` (by default "(half day)"), or covering fewer hours, is a **half day**.
- **Bank holiday:** your own entries in a `leave.bank_holiday_categories` category (default "Bank holiday") or whose
  subject matches `leave.bank_holiday_subjects` (by default starting "Bank holiday").
- **Conference:** an event whose subject matches `conference.subjects` (conference, summit, expo, exhibition, trade
  show, off-site, and any names you add), or one shown as *Working elsewhere*, covering at least `conference.min_hours`
  (6) or all day. `conference.ignore_subjects` leaves out what isn't being there: a reminder to book one ("Book
  XConf?"), another tool's own entries.
- The leave and conference rules are [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)'s
  `CalendarDays`, shared with [work-location](https://github.com/gareth-jones-zen/work-location), so the two agree.

**A period** is a run of days that aren't working days, holding leave, a half day or a conference: weekends and bank
holidays inside or at either end are part of it, so you're "back" on the first working day after. A bank holiday on
its own isn't a period (unless `bank_holiday.alone = true`). **A period needs `min_working_days` weekdays away**
(leave and conferences counted 1, joined bank holidays 1, half days 0.5): by default 3 for leave, 1 for a conference.
Leave and a conference together are one leave period, with the event's name available to the message.

**The window:** on at `window.on` (17:30) on the last working day before, off at `window.off` (08:00) on the day
you're back. A half day at the start puts it on at `window.half_day_at` (12:30) that day (afternoon off assumed); a
half day at the end takes it off at 12:30 that day (morning off assumed). The calendar can't say which half; the
preview shows the times.

**Scheduled, not switched on:** the reply is written once, as a schedule (`status: scheduled`, a start and an end), and
Exchange turns it on and off by itself, so the PC can be off for the whole of your leave. A mailbox has one automatic
reply, so **one period at a time**: the next is scheduled when the current one has finished.

## The messages

Two per kind of period, internal and external (`[leave]` and `[conference]`), plain text: paragraphs separated by a
blank line, lines within a paragraph joined. They're escaped and sent as HTML. **Placeholders:** `{return_day}`,
`{first_day}`, `{last_day}`, `{event}` (the conference's name, without a leading "At "), and any you define in
`[placeholders]` (who to contact, say). An unknown placeholder is an error when the settings are read. Dates follow
`date_format` ("dddd d MMMM": "Monday 15 March"). `external_audience` is `none`, `contactsOnly` or `all`: who outside
your organisation gets the external message, for every period of that kind unless one is chosen for a period (below).

## Who outside gets a reply, per period

The settings give each kind its audience; a particular period can have its own. Say your leave goes to everyone, but
for one week you'd rather only your contacts heard:

```
calendar-out-of-office apply leave-2027-03-10 --external-audience contactsOnly          # the preview
calendar-out-of-office apply leave-2027-03-10 --external-audience contactsOnly --yes    # schedules it, to your contacts only
```

```
leave-2027-03-10: leave from Wednesday 10 March, back Monday 15 March (3 weekday(s) away)
  window    Tue 9 Mar 17:30 to Mon 15 Mar 08:00
  outside   your contacts only (chosen for this period; the settings say everyone)
  ...
```

Or choose it ahead, before the reply is written (in act mode, which writes without asking, this is the only way):

```
calendar-out-of-office audience leave-2027-03-10 none       # no one outside gets a reply for this period
calendar-out-of-office audience leave-2027-03-10 default    # back to the settings
```

- **`audience` is local:** nothing is sent until the reply is written (`apply <id> --yes`, or act mode when it's due).
  In ask mode, the period's review item is raised again with the new audience on the next run.
- **The values** are Graph's: `none` (no one outside; `plan` shows the external message as "not sent"; the internal one
  is unaffected), `contactsOnly`, `all`, in any case.
- **A reply already written** is changed only by `apply <id> --external-audience <value> --yes` again: one write,
  previewed without `--yes`, sent once and settled by reading back like every write. `audience` on a written period
  changes nothing and prints that command.
- **It stays with the period:** a rewrite (the period longer, shorter or moved) keeps it. If the first day moves, the
  period's id changes (`leave-2027-03-10` becomes `leave-2027-03-09`), and the choice is carried to the new period when
  their days overlap; `plan` and the "changed" review item say so.
- **It's part of what calendar-out-of-office compares** to know the reply is still the one it wrote, so a reply
  written to your contacts only isn't mistaken for one you changed in Outlook.
- **It never approves anything:** act mode writes only messages approved by hand (`apply --yes` once), whoever they're
  going to.
- **Where it's shown:** `plan` (the audience and where it came from: the settings, chosen for this period, or carried
  over), the `proposed` review item (`audience`, `outside`, and the `apply` command with and without the flag:
  `command`, `command_audience`), and `show`.

## What it does on its own, and what it asks

| Situation | What happens |
|---|---|
| A new period, ask mode (the default) | **A question**: a review item with the window, both messages and the command; a notification if it starts within `notify_working_days` (5). Nothing is written until `apply <id> --yes` |
| A new period, act mode | **Written** `act_days_before` (7) days ahead, **if its messages have been approved** (applied once by hand). New or edited messages are asked about first |
| A period it wrote is longer, shorter or moved | **Rewritten, and you're told** (a review item). If you're already away, the start is kept and only the end moves |
| A period it wrote is no longer in the calendar | **Turned off, and you're told** |
| A reply you set yourself (in Outlook or Teams) is on | **Left alone**; raised once, and the next period waits. `clear --force --yes` turns it off |
| You change or turn off a reply it wrote | It's yours from then on: no more writes for that period |
| A write whose answer was lost (a 5xx, a timeout or a dropped connection after sending) | **Never sent again; settled by reading back**: recorded if it landed; if the mailbox still holds what was there, one more try on a later run, only after reading back again; otherwise a `failed` review item ("can't be confirmed": check your automatic replies) |
| Implausible (more than `max_days` weekdays) or its end not known yet | Not written; `plan` says why |

**Graph calls:** reads are retried (a throttle, a 5xx, a dropped connection). **The automatic-reply write is sent
once**, because a reply answers people: only a throttle (429) or a request that never connected is sent again. The Teams
status message is retried like a read, because setting the same message again notifies nobody.

**What it reads (0.9.0):** a run, `plan`, `apply` and `audience` read the calendar once (five weeks back to
`days_ahead` + `max_days` + 14 days on, a few pages of 250 events) and the automatic-reply setting once (again only to
read back a write). `plan` works out what a run would do from that same read (before 0.9.0 it read everything twice).
`show` and `clear` read only the setting and the state, never the calendar: whose the reply is needs nothing else.

**The done line (0.9.0):** each scheduled run that read the mailbox logs one line, `done: 686 events read; took 8.1s,
4 Graph requests`: how long the run took (with any settling and lock wait), the events its calendar read returned, and
the Graph requests it made (each calendar page, the setting, a write and its read-back; a retry inside one isn't
counted, the library logs those), added up over settling's tries. Counts only, never a subject or a message. A run
outside the `[schedule]` logs its own line instead; `plan`, `show` and `run --dry-run` log nothing.

**"took" is the run's time awake (0.9.2).** On 6 Dec 2026 a run frozen by a weekend's sleep logged `took 131746.5s, 4
Graph requests`: the stopwatch counted the hours asleep. The line is now timed with background-tools-lib's `AwakeClock`,
and a run the machine slept through says so on the end: `done: 679 events read; took 12.4s, 4 Graph requests, plus 35 h
31 min asleep`. The number after "took" keeps its place and format, and with no sleep the line is exactly as before. A
line with "asleep" in it is approximate (up to 15 s of each sleep counts as awake): leave it out of timings.

**A 401 gets one fresh token and one more send (0.9.2, the library's).** A token is checked and then used, and a run
suspended between the two (a laptop asleep for 35 hours mid-run) woke and sent one hours expired: `run failed: … Graph
401 … "Invalid token lifetime."`. Now the Graph client drops the held token, asks for a new one silently and sends the
same request once more, logged as `Graph 401 (InvalidAuthenticationToken: Invalid token lifetime.): token renewed,
sending again`. Once per call, for any method (a 401 is a refusal before any service sees the request); with no new
token to be had, or a 401 again, the first 401 fails the run as before. It never opens a browser, and **a write that
got a 5xx or lost its answer is still never sent again.** The client also refuses an address with a control character
in it before anything is sent.

**Notifications** only for something that needs you (a period to approve soon, your own reply in the way) or a failure
(the third in a row, or at once for a sign-in). Success is silent. Review items go to the queue named in `[review]`
(see [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)'s ReviewQueue).

**Just after a wake or logon (0.8.0), a network or sign-in failure is tried again quietly** (background-tools-lib's
Settle): after 15 seconds, then every 30, until it works or `settle_minutes` (default 5) have passed, and never later than three minutes into the run, so the last try and its notification finish inside the task's five-minute limit. Each try reads the
state afresh, so a write whose answer was lost is read back, never resent. Each held try is one log line
(`settle: held, not notified: ...`); only a failure still there after the window counts, and its log line and
notification add when it started ("also failing since 08:44, just after waking"). At any other time a failure counts at
once, as before. Graph throttling (a 429, or a 503 with a `Retry-After`) is held the same way (0.8.3): every tool runs
at once on a wake, and Graph's own tries now wait at most a minute for its `Retry-After`. From 0.8.4 at most three
Outlook requests are in flight at once across all the tools (background-tools-lib's cap; Exchange allows about four
per app per mailbox): the calendar view and the automatic-replies settings (`mailboxSettings`) wait for a slot, held
for the call alone (a wait over 5 seconds is logged; after 2 minutes the call goes ahead anyway); the Teams status
message isn't capped. **A run that sleeps partway through its retries isn't failed for it (0.9.1):** the three minutes
are time awake, as Task Scheduler's limit is (background-tools-lib's `SettleOptions.ForRun` and `AwakeClock`), and a
failure after a wake during the retries is settled from that wake (`settle: the machine slept during the retries and
woke at 19:30:41; settling run again from then`); before, a run that slept 85 minutes in a 15-second wait was taken for
one about to be stopped, and a passing "no such host" on waking was notified. The state file is replaced with a retry if
another program has it open for a moment, and a replace that still fails names the file.

**The state file** holds fingerprints and times of what was written, which messages were approved, and the audience
chosen for a period (the value and the period's first and last days, dropped once it's over): never the messages.

## Pause and the outbound guard

Every change to your automatic reply goes through one write door
([background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)'s WriteDoor): **the pause first, then,
for a reply being scheduled, the outbound guard on its text.** Reading the calendar, planning, proposing and review
items carry on whatever the door says.

**Who's writing.** A scheduled run's writes are unattended: act mode scheduling a reply, a reply rewritten because its
period changed, a reply turned off because its period went. `apply <id> --yes` and `clear --yes` are yours, by hand.

**The pause** (`right-hand pause`, which writes the file named by `pause_file`):

| Pause | A run (unattended) | `apply --yes`, `clear --yes` (by hand) |
|---|---|---|
| None | Writes as usual | Writes as usual |
| Soft (the default), over all tools or `calendar-out-of-office` | **Held: nothing written** | Goes, with a line saying so ("...: this goes because you ran it by hand.") |
| Hard (`--hard`) | Held | **Refused: exit 2, nothing written** ("`right-hand resume` first") |
| The pause file is there but won't read | Held | Refused, exit 2 (fail closed) |

- **A reply already scheduled stays scheduled**: a pause never undoes a write. A period that changes or goes while
  paused isn't followed: the run says so and raises a `paused` review item for that period ("Out of office: paused, so
  the reply for your leave (longer now) wasn't rewritten"), once per pause.
- **Held writes are counted once** in the door's `pause/held` item ("calendar-out-of-office: 1 automatic reply held
  while paused"), not once per run: which ones were counted is kept in the state file (`paused_held`), by period id.
- **When the pause ends, nothing is replayed:** the next run works out what's true then and does that (writes the reply
  for the period as it is now, or turns off one whose period has gone), and the `paused` item goes once it's written.
- `plan` and `run --dry-run` say when a run would be held; `apply` without `--yes` shows the pause's line too.

**The outbound guard** (`outbound-guard-kit.toml`, any organisation's layer and your own `outbound-guard.toml`, beside
the settings file) checks exactly what would be sent, before anything is written:

- **The internal message** (and, with `[teams] status_message`, a conference's Teams status message) as going to your
  organisation (`org_domains`): need-to-know terms, personnel markers, secrets, drafts, and the personal data set to
  `all`.
- **The external message**, when anyone outside gets it (`external_audience` isn't `none`), as going outside: all of
  that, plus phone numbers, dates of birth and internal host names. With no `org_domains`, both are checked as outside.
- **Anything found holds the write.** By hand: exit 2, nothing written, each finding shown with its match masked and
  the flag that sends past it. `--allow-term "<alias>"` (a need-to-know term, by the alias it's shown as) or
  `--allow <id>` (`personal-data-1`, `secret-1`, `draft`...), each repeatable and only with `--yes`, override that
  finding for that write; it's then a line in the activity journal (`journal_file`: `what = "override"`, the alias or
  id, a SHA-256 of what was sent). `apply <id>` without `--yes` shows what the guard would hold.
- **Unattended, a finding is never overridden:** the write is skipped and an `outbound/held` review item raised (one
  per message, the same message held again is the same item).
- **It fails closed:** a tier that won't read, or no kit tier at all, holds every reply (turning one off sends no text,
  so it isn't held by the guard). `calendar-out-of-office config` writes the kit's tier beside a settings file that has
  none; in a right-hand folder the kit keeps it.
- **No term in what it prints:** the messages and conference names in `plan`, `show`, `apply`'s preview, review items,
  notifications and the log show each need-to-know term as `[alias]`. The state file holds no message text at all.

`calendar-out-of-office capabilities` prints `pause` and `outbound-guard`, for `right-hand pause status`.

## Commands

| Command | What it does |
|---|---|
| `plan` | Each period: why, the window, both messages, the days; then what a run would do, and whether a write is possible. Reads only, the calendar once |
| `show` | Your automatic replies now, and what calendar-out-of-office last wrote. Reads only the setting, not the calendar (0.9.0) |
| `apply <id> [--external-audience none\|contactsOnly\|all] [--allow-term ALIAS]... [--allow ID]... [--yes]` | Schedule one period's reply, to the audience chosen (kept for that period). Without `--yes`, shows it, with what the pause and the guard would say, and changes nothing. `--allow-term` / `--allow` send past one guard finding, by hand |
| `audience <id> none\|contactsOnly\|all\|default` | Choose who outside gets a period's reply ahead of time, or go back to the settings. Local only; for a reply already written, says so and prints the `apply` command that would rewrite it |
| `clear [--yes] [--force]` | Turn off the reply it wrote; `--force` turns off one it didn't. Reads the setting, not the calendar (0.9.0) |
| `run [--dry-run]` | What the scheduled task does |
| `autostart on\|off\|restart\|status` | The scheduled task, from `[schedule]` (every 15 minutes, at logon, and a minute after unlocking, by default); `status` says when the settings have changed since it was registered; a change Task Scheduler refuses, or another copy's task, is one line and exit 1 (0.8.2), with "Run `autostart on` again in a minute." where trying again may help |
| `sign-in` | Sign in, asking for the permissions it needs |
| `config` | Create the settings file if it's missing, and say where it is; write the outbound guard's kit tier beside it if there isn't one |
| `capabilities` | What this version honours: `pause` and `outbound-guard` |

Exit codes: 0 done; 1 failed; 2 settings, arguments or sign-in (including a write without the permission), or a write
held at the door (paused hard, a pause file that won't read, or an outbound guard finding): nothing written.

## Settings

`calendar-out-of-office config` writes a starting file (`%APPDATA%\calendar-out-of-office\config.toml`, or `--config`). Every key:

```toml
# base = "base-config.toml"     # settings shared with other tools (login_hint, tenant, msal_cache, time_zone, [paths])
time_zone = "GMT Standard Time"
log_file = "%LOCALAPPDATA%/calendar-out-of-office/calendar-out-of-office.log"
state_file = "%LOCALAPPDATA%/calendar-out-of-office/state.json"
enabled = true
mode = "ask"                    # ask | act
days_ahead = 42                 # how far ahead it looks; if not set, calendar_months_ahead
# calendar_months_ahead = 3     # how far ahead, in calendar months (today to the same date N months on), usually
                                # shared from a base file with other calendar tools; days_ahead wins; default 42 days
act_days_before = 7             # act mode: how early a period is written
working_days = ["mon", "tue", "wed", "thu", "fri"]
date_format = "dddd d MMMM"
max_days = 30                   # weekdays away; longer is refused as implausible
notify = true
settle_minutes = 5              # optional (0.8.0; top level, usually from the base file): how long after a wake or logon a failure is retried quietly; 0 to 60, 0 off
notify_working_days = 5         # ask mode: a notification when a period to approve starts this soon
pause_file = "%EA_LOCAL%/pause.json"   # optional, usually from the base: right-hand pause's file; not set: never paused
org_domains = ["example.com"]   # optional, usually from the base: your organisation's email domains, for the outbound
                                # guard (the internal message is checked as going to them); not set: both as outside
journal_file = "%EA_LOCAL%/journal.jsonl"   # optional, usually from the base: an override made by hand is a line in it

[schedule]                      # when the task runs: background-tools-lib's shared keys (its README, "[schedule]")
every_minutes = 15
at_logon = true
after_unlock_minutes = 1        # 0: no run after unlocking
# hours, days, end_date         # a run outside them does nothing
# (before 0.4.0, every_minutes and after_unlock_minutes were top-level settings: they still work, logged as
#  deprecated, but not together with [schedule])

[window]
on = "17:30"
off = "08:00"
half_day_at = "12:30"

[leave]
min_working_days = 3
subjects = '^\s*(holiday\b|annual leave|on leave|summer holidays?)'
categories = []
half_day = '\(half day\)'
min_hours = 6
bank_holiday_subjects = '^\s*bank holiday\b'
bank_holiday_categories = ["Bank holiday"]
external_audience = "all"
internal = '''
I'm on leave, back on {return_day}. For anything urgent, please contact {cover}.
'''
external = '''
I'm on leave and back on {return_day}; I'll reply to your message when I return.
'''

[bank_holiday]
alone = false                   # a bank holiday on its own is a period

[conference]
min_working_days = 1
subjects = '\b(conference|summit|expo|exhibition|trade show|off-?site)\b'
show_as_signals = ["workingElsewhere"]
min_hours = 6
ignore_subjects = '^\s*(book|register)\b|\?\s*$'
action = "reply"                # reply | status (a Teams status message only) | both
external_audience = "contactsOnly"
internal = "I'm at {event} until {last_day}; back on {return_day}."
external = "I'm at {event} until {last_day}; I'll reply when I can."

[placeholders]
cover = "Alex Example"

[teams]
status_message = false          # with conference.action "status" or "both": a Teams status message until the reply ends
conference_status = "At {event} until {last_day}"

# [review]
# file = "%LOCALAPPDATA%/review/pending.json"
# source = "calendar-out-of-office"
```

**Teams:** while a scheduled reply is on, Teams shows you as Out of office with the internal message; nothing more is
needed for leave. Graph can't set Out of office presence itself, and calendar-out-of-office never sets a preferred presence.
The optional status message is for a conference you'd rather show as a note than as Out of office.

### [leave]

`subjects`, `categories`, `min_hours`, `half_day`, `bank_holiday_subjects` and `bank_holiday_categories` are
background-tools-lib's shared leave settings (0.5.0 on): see its README, "`[leave]`: the shared leave settings". With
`base = "base-config.toml"`, a base file's `[leave]` can hold them once for every tool that reads leave (this tool,
calendar-work-location, meeting-preps); keep a `[leave]` here for this tool's own keys (`min_working_days`,
`external_audience`, `internal`, `external`). `[bank_holiday]`'s older `subjects` and `categories` (before 0.5.0) are
still read, the same as `leave.bank_holiday_subjects` and `leave.bank_holiday_categories`, and a run logs that they've
moved; giving both is an error. `[bank_holiday] alone` stays where it is.

## Not verified against a real mailbox yet

The write path is tested against a fake mailbox. Not yet confirmed with Exchange: how it rewrites the messages' HTML
(compared as plain text, so it shouldn't matter), whether a schedule already running accepts a new end with the start
left out, and whether `setStatusMessage` accepts `/me` (it uses `/users/{id}`).

## Building

.NET 11 (see `global.json`), with the shared libraries from
[background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib) checked out beside this repo:

```
dotnet test -c Release
dotnet publish src/OutOfOffice.Console -c Release -r win-x64 -o out    # Native AOT
```

A tag `vX.Y.Z` builds a release (`.github/workflows/release.yml`), against the library commit pinned there.
