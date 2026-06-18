# Outlook ICS Sync for Mac

Does your work run exclusively Office 365?

Does your personal calendar often bleed into work hours,
but your coworkers keep booking over your personal time?

Will your workplace not give you access to keys for better automation
tools for your calendar?

And importantly - do you use a Mac?

This script set is for you then!

In short, this set of scripts:

- Lets you sync your personal ICS calendar feed (I use Fastmail, but Google may have something similar)
  to your work calendar using only your work machine.
- Lets you automatically create scheduled blocks like a Lunch Break.
- Lets you filter out certain events you don't want synced to your work calendar.
- Lets you add buffer time to events, so you stop people booking over that travel time to the doctor!

And yeah, sorry, I vibe-coded it. I'd feel bad, but this isn't the sort of project I
want to dedicate a real work day to - but AI for throwaway code? Perfect match really.

> ⚠️ **This entire project (code + docs) was written by AI**, specifically
> GitHub Copilot CLI driving Claude, in collaboration with one human who
> reviewed and steered the work. Treat it accordingly: read the source before
> running it against your real calendar, and lean toward dry-runs first.

Periodically pulls one or more ICS calendar subscriptions (e.g. Fastmail) and
mirrors each event into a chosen **Outlook for Mac** calendar as a Busy /
Private block. Coworkers see the time as unavailable; the original event title
is **never** copied across. No API keys, no Microsoft Graph, no admin approval
— it drives the already-signed-in Outlook for Mac via AppleScript.

---

## ⚠️ Requires Legacy Outlook for Mac

Microsoft's "New Outlook" rewrite has **deliberately crippled** AppleScript
support: it doesn't expose your Exchange account at all and silently creates
any scripted event in a local "On My Computer" folder that does **not** sync
to Exchange. This tool will appear to work but coworkers will see nothing.

**You must use Legacy Outlook for this script to function.**

### How to switch to Legacy Outlook

1. Open Microsoft Outlook.
2. In the top-right of the Outlook window, find the **"New Outlook"** toggle
   and turn it **OFF**.
   - If you don't see a toggle, try the menu: **Help → Revert to Legacy Outlook**
     (or **Outlook → Revert to Legacy Outlook** on some versions).
3. Outlook will relaunch into the classic UI.
4. Verify by running `npm run calendars` (see below) — your Exchange calendars
   should appear with `account_type: exchange account`.

Microsoft will eventually remove the Legacy toggle. When that happens this
approach stops working and you'll need to migrate to Microsoft Graph or an
Apple Calendar / EventKit bridge.

---

## Requirements

- macOS with **Legacy** Microsoft Outlook for Mac, signed in to your work account.
- **Node.js 26+** (uses the now-stable built-in `node:sqlite`). A `.nvmrc` is
  included; if you use `fnm` or `nvm` just run `fnm use` / `nvm use` here.
- One-time grant of Automation permission for `node` (or its parent shell) to
  control "Microsoft Outlook" — macOS prompts on first run.

## Install

```bash
git clone https://github.com/PhalanxHead/outlook-mac-ics-sync.git ~/.local/share/outlook-mac-ics-sync
cd ~/.local/share/outlook-mac-ics-sync
npm install
```

## Configure

```bash
cp config.example.yaml config.yaml
chmod 600 config.yaml             # contains your private ICS URL(s)
$EDITOR config.yaml
```

`config.example.yaml` has inline comments for every field. The two values you
**must** set per calendar entry are:

- `icsUrl`: the ICS subscription URL (Fastmail, Google, etc.).
- `calendarId`: the numeric ID of the Outlook calendar to write to — find it
  with `npm run calendars` (next step).

Each `calendars:` entry is an independent sync job. Add as many as you like;
they're tracked separately in `state.db` so the same UID appearing in two
feeds will not collide.

## Find your Outlook calendar ID

```bash
npm run calendars
```

Example output:

```
calendarId   account_type       account_name                   calendar_name
─────────────────────────────────────────────────────────────────────────────
13           class              (none)                         Calendar
125          exchange account   you@your-company.com           Calendar
```

Put `125` (or whichever Exchange calendar you want to write to) into the
`calendarId:` field in your config.

## Run

```bash
npm run sync:dry      # preview - touches nothing in Outlook or the DB
npm run sync          # do it for real
npm run diagnose      # show which Outlook calendar each tracked event lives in
```

### Using a non-default config

Every script accepts `--config <path>` (or `-c <path>`) to load a YAML file
other than `./config.yaml`. Useful for keeping a separate "work" vs "personal"
setup, or for staging changes before you commit them:

```bash
node sync.mjs     --config ~/configs/work.yaml --dry-run
node cleanup.mjs  --config ~/configs/work.yaml
node diagnose.mjs --config ~/configs/work.yaml
```

The state database location is taken from the config's top-level `statePath:`
field (relative paths resolve against the config file's directory; `~/` is
expanded). When omitted it defaults to `state.db` next to `sync.mjs`. `cleanup`
and `diagnose` honour the same setting so they always touch the right DB.

After you're happy, enable scheduled syncing (every 30 minutes by default).
The repo ships an `example.plist` template — substitute its placeholders and
drop the result into `~/Library/LaunchAgents/`:

```bash
# Run from inside the repo dir.
# DEV_ID = the reverse-DNS leaf identifying you. Defaults to your GitHub
# handle (if set in git) or your local username. Override as you like —
# the only requirement is that you don't squat on a namespace someone
# else controls (no com.apple.*, no com.microsoft.*).
DEV_ID="$(git config github.user || echo $(whoami))"
LABEL="io.github.$DEV_ID.outlook-mac-ics-sync"
sed "s|__INSTALL_DIR__|$PWD|g; s|__LABEL__|$LABEL|g" example.plist \
  > "$HOME/Library/LaunchAgents/$LABEL.plist"
launchctl load "$HOME/Library/LaunchAgents/$LABEL.plist"
```

That registers the job with `launchd` and (because `RunAtLoad` is true) fires
it once immediately. Subsequent runs happen every `StartInterval` seconds
(1800 = 30 min) and on every login.

The label is what shows up in `launchctl list`, Console.app filters, and
`log show --predicate 'subsystem == "<label>"'`.

To unload:
```bash
DEV_ID="$(git config github.user || echo $(whoami))"   # same value you used above
launchctl unload "$HOME/Library/LaunchAgents/io.github.$DEV_ID.outlook-mac-ics-sync.plist"
```

`unload` deregisters the job until next login (or next `load`); it does not
delete the plist file. To uninstall fully, `rm` the file as well.

Edit `StartInterval` in the installed plist to change the cadence — then
`unload` + `load` to apply (launchd only re-reads at load time).

## Multiple calendars

`config.yaml` supports a list. Example: sync your Fastmail personal calendar
AND your kids' school calendar into your work Outlook:

```yaml
dryRun: false
calendars:
  - name: personal-fastmail
    icsUrl: "https://...fastmail..."
    calendarId: 125
    subjectTemplate: "Personal: busy"
    showAs: busy
    private: true

  - name: kids-school
    icsUrl: "https://school.example/feed.ics"
    calendarId: 125
    subjectTemplate: "Family"
    showAs: tentative
    private: true
```

Each `name` must be unique — it's used as the `job_id` in `state.db`.

## Recurring "routine" blocks (no ICS feed needed)

For things like blocking out a weekday lunch hour, a focus block, every-second-
Tuesday all-hands, or any fixed weekly / N-weekly schedule, use the `routines:`
section instead of (or alongside) `calendars:`. Each routine generates one
event per matching day within its window — no ICS feed required.

```yaml
routines:
  - name: lunch-block
    calendarId: 125
    subjectTemplate: "Lunch (OOO)"
    showAs: outofoffice
    private: false
    syncWindowDaysFuture: 60
    schedule:
      days: weekdays            # or [mon, tue, fri] / [1,2,5] / weekends / daily
      startTime: "12:30"
      endTime:   "13:30"

  - name: biweekly-allhands
    calendarId: 125
    subjectTemplate: "All-hands (OOO)"
    showAs: outofoffice
    private: false
    syncWindowDaysFuture: 90
    schedule:
      days: [tue]
      allDay: true              # omit startTime/endTime when allDay
      intervalWeeks: 2          # every second week
      anchorDate: "2026-06-09"  # any date in an "on" week

  - name: friday-focus
    calendarId: 125
    subjectTemplate: "Focus block"
    showAs: busy
    private: true
    schedule:
      days: [fri]
      startTime: "14:00"
      endTime:   "17:00"
```

Schedule fields:

| Field           | Required?           | Notes |
|-----------------|---------------------|-------|
| `days`          | always              | Mix of names, ISO numbers, or `weekdays`/`weekends`/`daily` |
| `startTime`/`endTime` | when not all-day | `"HH:MM"` in Mac local time; `endTime` after `startTime` |
| `allDay`        | optional (`false`)  | When `true`, omit `startTime`/`endTime`; event is a 24h block |
| `intervalWeeks` | optional (`1`)      | `2` = biweekly, `3` = every third week, etc. |
| `anchorDate`    | required if `intervalWeeks > 1` | `YYYY-MM-DD`. Any date in an "on" week — ISO Mon–Sun week parity is computed in Mac local time. |

Routine `name`s share the namespace with ICS jobs — must be unique across
the entire file. Routines respect the same `respectUserEdits` protection:
move or extend a specific day's event in Outlook and future syncs leave it
alone.

**Heads up:** If you delete a single routine event in Outlook, it'll come
back on the next sync because the schedule still demands it. To skip a
specific day either change the schedule, or just leave the event in Outlook
and edit it (the script will then leave it alone going forward). To remove
a routine entirely, drop the entry from `routines:` and run `npm run sync`
once — it'll clean up everything tracked under that `name`.

## Inspecting state

After each run, the script prints a per-job summary line followed by a
`console.table` of every event it touched, e.g.:

```
[test-ics] done. created=0 updated=1 deleted=1 skipped=1 userEdited=0 releasedToUser=0 failed=0

[test-ics] per-event detail:
┌─────────┬──────────┬────────────────────────────┬──────────────────┬───────────────┐
│ (index) │ action   │ when                       │ subject          │ uid           │
├─────────┼──────────┼────────────────────────────┼──────────────────┼───────────────┤
│ 0       │ 'UPDATE' │ 'Sat, 20 June 21:00–21:30' │ 'Personal: busy' │ 'fake-1@test' │
│ 1       │ 'DELETE' │ 'Wed, 24 June 18:00–19:00' │ 'Personal: busy' │ 'fake-3@test' │
│ 2       │ 'skip'   │ 'Mon, 22 June 12:00–13:00' │ 'Personal: busy' │ 'fake-2@test' │
└─────────┴──────────┴────────────────────────────┴──────────────────┴───────────────┘
```

Action values:

| Action       | Meaning |
|--------------|---------|
| `CREATE`     | New event written to Outlook. |
| `UPDATE`     | Existing event's time or subject changed in the source; pushed the update. |
| `DELETE`     | Source removed this event; deleted from Outlook too. |
| `RELEASE (deleted in Outlook)`     | You deleted the event in Outlook — we forgot about it and won't re-create it on this run (but see Routines caveat). |
| `RELEASE (source gone, user edited)` | Source removed it but you'd edited it — we left it in Outlook and forgot it. |
| `user-edited` | You edited the event manually in Outlook; we left it alone. |
| `skip`       | No change needed. |
| `filtered (weekend/skip-day)` | Skipped by job `filter.skipDays`. |
| `filtered (outside work-hours)` | Skipped by job `filter.workHours`. |
| `filtered (summary matches /.../)` | Skipped by job `filter.skipSummariesMatching`; the matching regex is shown. |
| `FAILED`     | AppleScript or Outlook returned an error. Check `sync.log`. |

Tables are on by default; pass `--no-table` (e.g. when running from `launchd`
or cron and you don't want huge log lines) to suppress them. Only the one-line
summary + any error rows go to `sync.log` either way — the table is printed to
the console only.

For deeper inspection:

```bash
sqlite3 ~/.local/share/outlook-mac-ics-sync/state.db \
  "SELECT job_id, uid, source_start_iso, pushed_subject FROM events ORDER BY job_id, source_start_iso"

sqlite3 ~/.local/share/outlook-mac-ics-sync/state.db "SELECT * FROM meta"
```

Logs:

- `sync.log` — per-run activity log.
- `launchd.out.log` / `launchd.err.log` — what the scheduler captured.

## Resetting / starting over

```bash
npm run cleanup       # deletes every tracked event from Outlook + wipes state.db
```

`cleanup.mjs` is schema-agnostic — it works whether the DB is the current
multi-job schema or an older single-job one.

## Filtering out non-work events

Your personal feed probably has weekend brunches and 9pm dinners that don't
belong on your work calendar. Add a per-job `filter:` block to drop them
before they're ever pushed to Outlook:

```yaml
calendars:
  - name: personal-fastmail
    icsUrl: "https://..."
    calendarId: 125
    # ... other fields ...
    filter:
      # Drop events whose start lands on these weekdays. Same syntax as
      # routines.schedule.days (mon/tue/.../sun, ISO numbers, weekdays,
      # weekends, daily). Most common: "weekends".
      skipDays: weekends

      # Drop events whose start time-of-day is outside this window.
      # All-day events are NOT affected by workHours — an "OOO sick day"
      # all-day event is meaningful regardless of clock time.
      workHours:
        start: "08:00"
        end:   "20:00"

      # Drop events whose SUMMARY (title) matches any of these regexes.
      # Each entry is a JS regex source; "(?i)" / "(?im)" inline flags are
      # accepted. Handy for one-off reminders that aren't really busy time.
      skipSummariesMatching:
        - "(?i)pay day"
        - "(?i)rent due"
```

All three fields are optional and independent — set just one if that's all you
need. All times are interpreted in your Mac's local timezone, so a UTC ICS
entry at `20:00Z` correctly becomes `06:00 Saturday` in Melbourne and gets
filtered as a weekend event.

Filtered events show up in the end-of-run table with action
`filtered (weekend/skip-day)`, `filtered (outside work-hours)`, or
`filtered (summary matches /your-pattern/)` so you can verify what's being
dropped. They never reach `state.db` or Outlook.

Routines aren't affected by `filter:` — they're already explicit schedules,
so if you don't want weekend lunches, just don't include weekend days in the
routine's `schedule.days`.

## Buffer time (travel / prep padding)

Sometimes you need more than just the meeting blocked out — e.g. a doctor's
appointment needs ~1 hour of travel on each side so coworkers can't book you
the minute it ends. Configure this **per job** in `config.yaml`, with optional
**per-summary regex overrides**:

```yaml
calendars:
  - name: personal-fastmail
    icsUrl: "https://..."
    calendarId: 125
    # ... other fields ...
    buffer:
      defaultBeforeMinutes: 0   # applied to every event in this feed
      defaultAfterMinutes: 0
      rules:
        # First matching rule wins. `match` is a JS regex on the ICS SUMMARY.
        # You can prefix with `(?i)` for case-insensitive (auto-translated to
        # JS flags), or set `matchFlags: "i"` explicitly.
        - match: "(?i)doctor|dentist|gp|specialist"
          beforeMinutes: 60
          afterMinutes: 60
          subjectTemplate: "Personal: busy (incl. travel)"
        - match: "flight|airport"
          matchFlags: "i"
          beforeMinutes: 120
          afterMinutes: 30
```

The buffer is applied **before** the event is written to Outlook — so an ICS
event at `14:00–14:30` matched by a 60/60 rule lands in Outlook as `13:00–15:30`.
Changing the buffer config triggers an update on next sync (subject to the
manual-edit protection below).

## Respecting your manual edits

By default (`respectUserEdits: true` per job), the script will **not** clobber
events you've edited by hand in Outlook. On every would-be update or delete it
asks Outlook for the event's current state and compares it to what the script
last wrote (start time, end time, all-day flag, subject — captured as a single
"fingerprint" string stored in `state.db`).

- **Fingerprint matches** → safe; update / delete proceeds.
- **Fingerprint differs** → you touched it. Two cases:
  - **Update path**: skip the update. Logged as `userEdited`. The script keeps
    trying on future runs in case the ICS source shifts again, but never
    overwrites — until you delete the event or run `npm run cleanup`.
  - **Delete path** (ICS removed the event): the Outlook event is left in
    place and the script forgets about it. Logged as `releasedToUser`. You now
    fully own that event.

Run output now includes both counters:

```
[personal-fastmail] done. created=0 updated=1 deleted=0 skipped=12 userEdited=2 releasedToUser=1 failed=0
```

Set `respectUserEdits: false` on a job if you never want to hand-edit those
events and prefer always-overwrite behaviour.

## How it works (briefly)

- Fetch ICS → parse with `node-ical` → expand recurring events per occurrence
  (`UID::YYYY-MM-DD`) within the configured window.
- Per event: apply buffer rules → compute the **pushed fingerprint** (local
  wall-clock start, end, all-day flag, subject).
- For each desired event:
  - Not in `state.db`? → AppleScript: create in Outlook, store
    `(job_id, uid) → outlook_id, pushed_fingerprint, pushed_subject`.
  - In `state.db` with different fingerprint?
    - If `respectUserEdits`: read live state from Outlook; if it no longer
      matches the stored fingerprint, the user edited it → skip.
    - Otherwise → update Outlook, store new fingerprint.
  - Else → skip.
- For each tracked event no longer in the ICS feed (within the window):
  - If `respectUserEdits` and the live state no longer matches the stored
    fingerprint → release to user (leave Outlook event, drop from DB).
  - Otherwise → delete from Outlook, drop from DB.
- Events created carry the marker (default `[ics-sync]`) in their body so they
  can be identified later.

## Timezones

Everything is anchored to **your Mac's current local timezone**. There is no
per-job or per-routine timezone override — that keeps the model simple, and
matches what almost everyone actually wants:

- **ICS events with `Z` or `TZID`**: `node-ical` parses the absolute moment,
  then the script writes it to Outlook in your Mac's local wall-clock for that
  moment. A meeting at `10:30 UTC` from a Fastmail feed lands at `20:30` if
  your Mac is in Melbourne, `12:30` if it's in Berlin. Correct in both places.
- **ICS events with "floating" times** (no `Z`, no `TZID`): treated as your
  Mac's local time. Same as Apple Calendar and Outlook do.
- **Routines**: `startTime` / `endTime` are always your Mac's local time. If
  you travel and your Mac TZ changes, lunch shifts with you — it's still
  "12:30 wherever I am right now", not "12:30 Melbourne forever".

**The one gotcha — changing your Mac's timezone between sync runs:** the
script stores a fingerprint of each event's local wall-clock (start, end,
all-day flag, subject) so it can detect manual edits. If you change Mac TZ,
every existing event's live wall-clock will differ from the stored one, so
they'll all be flagged as `userEdited` on the next sync and skipped. Recovery:

```bash
npm run cleanup   # remove everything tracked + wipe state.db
npm run sync      # repopulate from the source(s)
```

Easy to spot from the logs (`userEdited=<lots>`); a one-off cost when you
re-locate.

## Caveats

- Runs only while your Mac is awake and Outlook is installed.
- AppleScript Automation permission must be granted; macOS may re-prompt the
  first time `launchd` (rather than your terminal) invokes the script.
- See the **Timezones** section above for how times are interpreted and the
  one gotcha (changing Mac TZ between syncs).
- Outlook for Mac does not always honour edits to recurring-event *series* via
  AppleScript; we sidestep that by always expanding to individual events.
- Microsoft will eventually remove Legacy Outlook. This tool will need to be
  retargeted at Apple Calendar / EventKit or Microsoft Graph when that happens.

## File map

```
sync.mjs              main sync script (multi-job)
list-calendars.mjs    discover Outlook calendar IDs
diagnose.mjs          show where tracked events actually live
cleanup.mjs           delete all tracked events + wipe state.db
outlook-mac-ics-sync  launchd wrapper (pins Homebrew Node, fronts sync.mjs)
example.plist         LaunchAgent template (placeholder paths/label)
config.example.yaml   commented template
config.yaml           your config (not committed; gitignored)
state.db              SQLite tracking DB (auto-created; gitignored)
sync.log              append-only run log (gitignored)
.gitignore            keeps secrets / state / node_modules out of git
.nvmrc                pins Node version (26)
LICENSE               GNU GPL v3 (or later) — see License section below
tests/                vitest unit tests for the pure helpers
```

## Testing

Pure logic (CLI parsing, config/path resolution, validators, regex matching,
routine expansion, fingerprint generation, buffer rules) is covered by a
[vitest](https://vitest.dev) suite. The AppleScript bridge and ICS HTTP
fetching aren't tested — they only break against real Outlook / network and
a unit test of `execFileSync` mocks would test the mock, not the code.

```bash
npm test          # one-shot
npm run test:watch
```

90 tests in ~half a second. Add to `tests/` if you change a pure helper.

## License

Copyright © 2026 Luka Hedt.

Released under the **GNU General Public License, version 3 or later**
(`GPL-3.0-or-later`). See [`LICENSE`](LICENSE) for the full text.

In short: you're free to use, modify, and redistribute this code, but any
distributed derivative must also be GPL-licensed and ship its source.
