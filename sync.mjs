#!/usr/bin/env node
// SPDX-License-Identifier: GPL-3.0-or-later
// Sync one or more ICS subscriptions into Outlook for Mac via AppleScript.
// Each entry in config.yaml `calendars:` is an independent job, tracked
// separately in state.db (events keyed by (job_id, uid)). `routines:` work
// the same way but the desired set comes from a recurring rule in YAML
// instead of an ICS feed.
//
// File layout (top -> bottom):
//   - CLI flags, logging, config load
//   - Per-job validation + defaults
//   - Buffer/subject rule matching
//   - SQLite state (events + meta)
//   - AppleScript bridge (escaping, date marshalling, create/update/delete)
//   - ICS parse + recurrence expansion + per-job filters
//   - Routine expansion (synthetic recurring events from YAML)
//   - Sync engine (reconcile desired vs. state.db, respect user edits)
//   - Entry point

import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { appendFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { DatabaseSync } from "node:sqlite";
import ical from "node-ical";
import {
  parseSharedArgs,
  resolveConfigPath,
  loadConfigFile,
  resolveStatePath,
  validateStatePath,
} from "./lib.mjs";

const execFileP = promisify(execFile);
const HERE = dirname(fileURLToPath(import.meta.url));
const LOG_PATH = resolve(HERE, "sync.log");

// Friendlier than the default "node" in ps / Activity Monitor.
process.title = "outlook-mac-ics-sync";

// Module-level state initialised by main() before any side-effectful work.
// Defaults are safe for `import` (e.g. from tests) — no CLI parsing happens
// until you actually call main().
let args = new Set();
let CLI_CONFIG = null;
let CONFIG_YAML = resolve(HERE, "config.yaml");
let DRY_RUN_FLAG = false;
let VERBOSE = false;
let SHOW_TABLE = true;
let DB_PATH = null;

/**
 * @typedef {Object} Job
 * Normalised job config (post-applyDefaults). Drives one sync pass against
 * one Outlook calendar; identified by `name` (which is also `job_id` in DB).
 * @property {string} name
 * @property {string} [icsUrl]            ICS jobs only.
 * @property {number|null} calendarId
 * @property {string|null} calendarName
 * @property {string|null} accountName
 * @property {string} subjectTemplate
 * @property {string} showAs              busy | tentative | free | outofoffice | workingelsewhere
 * @property {boolean} private
 * @property {number|false} [reminderMinutes]  N minutes before start, or
 *   false to suppress the reminder. Omit to let Outlook apply its user default.
 * @property {number} syncWindowDaysPast
 * @property {number} syncWindowDaysFuture
 * @property {string} marker
 * @property {boolean} respectUserEdits
 * @property {{defaultBeforeMinutes:number,defaultAfterMinutes:number,rules:BufferRule[]}} buffer
 * @property {FilterSpec|null} filter
 * @property {Object|null} schedule       Routines only.
 *
 * @typedef {Object} FilterSpec
 * Drop-events ruleset applied after recurrence expansion but before anything
 * touches Outlook. All fields are optional and AND-composed (an event must
 * pass every configured check to survive). Reasons are surfaced in the
 * end-of-run per-event table.
 * @property {*} [skipDays]                       parseScheduleDays input.
 * @property {{start:string, end:string}} [workHours]  HH:MM bounds, local time.
 * @property {string[]} [skipSummariesMatching]   Regex strings; an event is
 *   dropped if its summary matches any one of them. Supports `(?i)` etc.
 *
 * @typedef {Object} BufferRule
 * @property {string} match               Regex source (may include leading "(?flags)").
 * @property {string} [matchFlags]
 * @property {number} [beforeMinutes]
 * @property {number} [afterMinutes]
 * @property {string} [subjectTemplate]
 * @property {string} [showAs]            Per-rule free/busy override (same
 *   accepted values as job-level showAs). Falls back to job default.
 *
 * @typedef {Object} SourceEvent
 * One concrete occurrence after ICS expansion or routine generation.
 * @property {string} uid
 * @property {string} summary
 * @property {Date} start
 * @property {Date} end
 * @property {boolean} allDay
 *
 * @typedef {Object} PushedEvent
 * What we actually write to Outlook (buffer applied, subject templated).
 * @property {string} uid
 * @property {string} summary             Original ICS summary, retained for logging.
 * @property {boolean} allDay
 * @property {Date} start
 * @property {Date} end
 * @property {string} subject
 * @property {string} showAs              Resolved per-event (rule may override job).
 * @property {number} bufferBefore
 * @property {number} bufferAfter
 */

/**
 * Append a line to sync.log and (unless DEBUG without --verbose) stdout.
 * @param {"DEBUG"|"INFO"|"WARN"|"ERROR"|"FATAL"} level
 * @param {string} msg
 */
function log(level, msg) {
  const line = `${new Date().toISOString()} [${level}] ${msg}`;
  if (VERBOSE || level !== "DEBUG") console.log(line);
  try { appendFileSync(LOG_PATH, line + "\n"); } catch {}
}

/**
 * Validate a `reminderMinutes` value. Accepted shapes:
 *   undefined / null  → use Outlook's user default (validator returns null)
 *   false             → explicit "no reminder"
 *   integer ≥ 0       → minutes before event start
 * @param {*} v
 * @param {string} path  Dotted path for the error message.
 * @returns {string|null} Error message, or null if the value is acceptable.
 */
function validateReminderMinutes(v, path) {
  if (v == null || v === false) return null;
  if (Number.isInteger(v) && v >= 0) return null;
  return `${path}: must be a non-negative integer, false, or omitted (got ${JSON.stringify(v)})`;
}

/**
 * Build the AppleScript property fragment for reminder settings, suitable to
 * splice into a `with properties { ... }` block. Returns "" when the user
 * didn't specify anything, so Outlook applies its own default.
 * @param {number|false|null|undefined} reminderMinutes
 * @returns {string} e.g. ", has reminder:true, reminder time:30" or "".
 */
function buildReminderProps(reminderMinutes) {
  if (reminderMinutes == null) return "";
  if (reminderMinutes === false) return ", has reminder:false";
  return `, has reminder:true, reminder time:${reminderMinutes}`;
}

// --- Config load & validation -----------------------------------------------

/**
 * Read and parse the active config file.
 * @returns {Object|null} Parsed config, or null if the file doesn't exist.
 */
function loadConfig() {
  return loadConfigFile(CONFIG_YAML);
}

/**
 * Validate one entry from `calendars:`. Collects all problems instead of
 * throwing on the first so the user sees them in one shot.
 * @param {Object} j   Raw job from YAML (pre-defaults).
 * @param {number} idx Position in the calendars array (for error paths).
 * @returns {string[]} Error messages; empty when the job is well-formed.
 */
function validateJob(j, idx) {
  const errs = [];
  if (!j.name) errs.push(`calendars[${idx}].name is required`);
  if (!/^[a-zA-Z0-9_-]+$/.test(j.name || "")) errs.push(`calendars[${idx}].name must match [a-zA-Z0-9_-]+`);
  if (!j.icsUrl || /your-fastmail-ics/.test(j.icsUrl)) errs.push(`calendars[${idx}].icsUrl is not set`);
  if (!j.calendarId && !j.calendarName) errs.push(`calendars[${idx}]: set calendarId (preferred) or calendarName`);
  if (j.filter != null) {
    if (typeof j.filter !== "object") {
      errs.push(`calendars[${idx}].filter must be an object`);
    } else {
      if (j.filter.skipDays != null) {
        try { parseScheduleDays(j.filter.skipDays); }
        catch (e) { errs.push(`calendars[${idx}].filter.skipDays: ${e.message}`); }
      }
      if (j.filter.workHours != null) {
        const wh = j.filter.workHours;
        if (typeof wh !== "object") {
          errs.push(`calendars[${idx}].filter.workHours must be an object with start and end (HH:MM)`);
        } else {
          let sm = null, em = null;
          try { const [h, m] = parseHHMM(wh.start, `calendars[${idx}].filter.workHours.start`); sm = h * 60 + m; }
          catch (e) { errs.push(e.message); }
          try { const [h, m] = parseHHMM(wh.end,   `calendars[${idx}].filter.workHours.end`);   em = h * 60 + m; }
          catch (e) { errs.push(e.message); }
          if (sm != null && em != null && em <= sm) {
            errs.push(`calendars[${idx}].filter.workHours: end (${wh.end}) must be after start (${wh.start})`);
          }
        }
      }
      if (j.filter.skipSummariesMatching != null) {
        const ss = j.filter.skipSummariesMatching;
        if (!Array.isArray(ss)) {
          errs.push(`calendars[${idx}].filter.skipSummariesMatching must be a list of regex strings`);
        } else {
          ss.forEach((pat, pi) => {
            if (typeof pat !== "string" || pat.length === 0) {
              errs.push(`calendars[${idx}].filter.skipSummariesMatching[${pi}]: must be a non-empty string`);
              return;
            }
            try { compileMatch(pat); }
            catch (e) { errs.push(`calendars[${idx}].filter.skipSummariesMatching[${pi}]: invalid regex ${JSON.stringify(pat)}: ${e.message}`); }
          });
        }
      }
    }
  }
  const remErr = validateReminderMinutes(j.reminderMinutes, `calendars[${idx}].reminderMinutes`);
  if (remErr) errs.push(remErr);
  return errs;
}

/**
 * Same shape as {@link validateJob} but for `routines:` (no ICS, schedule required).
 * @param {Object} r
 * @param {number} idx
 * @returns {string[]}
 */
function validateRoutine(r, idx) {
  const errs = [];
  if (!r.name) errs.push(`routines[${idx}].name is required`);
  if (!/^[a-zA-Z0-9_-]+$/.test(r.name || "")) errs.push(`routines[${idx}].name must match [a-zA-Z0-9_-]+`);
  if (!r.calendarId && !r.calendarName) errs.push(`routines[${idx}]: set calendarId (preferred) or calendarName`);
  if (!r.schedule || typeof r.schedule !== "object") {
    errs.push(`routines[${idx}].schedule is required (with days; plus startTime/endTime OR allDay:true)`);
  } else {
    const s = r.schedule;
    try { parseScheduleDays(s.days); }
    catch (e) { errs.push(`routines[${idx}].schedule.days: ${e.message}`); }

    if (s.allDay === true) {
      if (s.startTime != null || s.endTime != null) {
        errs.push(`routines[${idx}].schedule: when allDay:true, do not set startTime/endTime`);
      }
    } else {
      try { parseHHMM(s.startTime, `routines[${idx}].schedule.startTime`); }
      catch (e) { errs.push(e.message); }
      try { parseHHMM(s.endTime, `routines[${idx}].schedule.endTime`); }
      catch (e) { errs.push(e.message); }
    }

    if (s.intervalWeeks != null) {
      const n = Number(s.intervalWeeks);
      if (!Number.isInteger(n) || n < 1) {
        errs.push(`routines[${idx}].schedule.intervalWeeks: must be a positive integer`);
      } else if (n > 1 && !s.anchorDate) {
        errs.push(`routines[${idx}].schedule.anchorDate: required when intervalWeeks > 1 (any date in an "on" week, e.g. "2026-01-06")`);
      }
    }
    if (s.anchorDate != null && !/^\d{4}-\d{2}-\d{2}$/.test(String(s.anchorDate))) {
      errs.push(`routines[${idx}].schedule.anchorDate: expected "YYYY-MM-DD", got ${JSON.stringify(s.anchorDate)}`);
    }
  }
  const remErr = validateReminderMinutes(r.reminderMinutes, `routines[${idx}].reminderMinutes`);
  if (remErr) errs.push(remErr);
  return errs;
}

/**
 * Fill in every option a sync pass needs so the rest of the code never has to
 * `?? someDefault` again. Pure: returns a fresh object, mutates nothing.
 * @param {Object} j Raw job from YAML.
 * @returns {Job}
 */
function applyDefaults(j) {
  const buf = j.buffer ?? {};
  return {
    name: j.name,
    icsUrl: j.icsUrl,
    calendarId: j.calendarId ?? null,
    calendarName: j.calendarName ?? null,
    accountName: j.accountName ?? null,
    subjectTemplate: j.subjectTemplate ?? "Personal: busy",
    showAs: j.showAs ?? "busy",
    private: j.private ?? true,
    reminderMinutes: j.reminderMinutes,
    syncWindowDaysPast: j.syncWindowDaysPast ?? 1,
    syncWindowDaysFuture: j.syncWindowDaysFuture ?? 60,
    marker: j.marker ?? "[ics-sync]",
    respectUserEdits: j.respectUserEdits ?? true,
    buffer: {
      defaultBeforeMinutes: buf.defaultBeforeMinutes ?? 0,
      defaultAfterMinutes:  buf.defaultAfterMinutes  ?? 0,
      rules: Array.isArray(buf.rules) ? buf.rules : [],
    },
    filter: j.filter ?? null,
    schedule: j.schedule ?? null,
  };
}

// --- Buffer / subject rule matching -----------------------------------------

/**
 * Compile a regex source that may carry a leading inline-flag group like
 * `(?i)` — common in Perl/Python/grep but not legal JS — by stripping it and
 * promoting those characters to RegExp flags.
 * @param {string} pattern
 * @param {string} [explicitFlags]
 * @returns {RegExp}
 */
function compileMatch(pattern, explicitFlags) {
  // Allow a leading inline-flag group like "(?i)" or "(?im)" which is a common
  // habit from Perl/Python/grep but isn't valid JS regex syntax. Strip it and
  // promote those chars to RegExp flags.
  let body = String(pattern);
  let flags = String(explicitFlags ?? "");
  const m = body.match(/^\(\?([a-z]+)\)/);
  if (m) {
    body = body.slice(m[0].length);
    for (const ch of m[1]) if (!flags.includes(ch)) flags += ch;
  }
  return new RegExp(body, flags);
}

/**
 * Pick the first matching buffer rule for `srcSummary`, falling back to the
 * job defaults. A rule may override `subjectTemplate` and `showAs` so e.g.
 * "Doctor" events can show as Out-of-Office without flipping the whole job.
 * @param {Job} job
 * @param {string} srcSummary  Original ICS summary line.
 * @returns {{before:number,after:number,subject:string,showAs:string}}
 */
function bufferFor(job, srcSummary) {
  let before = job.buffer.defaultBeforeMinutes;
  let after  = job.buffer.defaultAfterMinutes;
  let subject = job.subjectTemplate;
  let showAs = job.showAs;
  const summary = String(srcSummary ?? "");
  for (const rule of job.buffer.rules) {
    if (!rule || !rule.match) continue;
    let re;
    try { re = compileMatch(rule.match, rule.matchFlags); }
    catch (e) {
      log("WARN", `[${job.name}] invalid buffer rule regex ${JSON.stringify(rule.match)}: ${e.message}`);
      continue;
    }
    if (re.test(summary)) {
      if (typeof rule.beforeMinutes === "number") before = rule.beforeMinutes;
      if (typeof rule.afterMinutes  === "number") after  = rule.afterMinutes;
      if (typeof rule.subjectTemplate === "string" && rule.subjectTemplate.length) subject = rule.subjectTemplate;
      if (typeof rule.showAs === "string" && rule.showAs.length) showAs = rule.showAs;
      break;
    }
  }
  return { before, after, subject, showAs };
}

/**
 * Apply the matched buffer to a source event, returning the *pushed* shape
 * (what we'll actually write to Outlook, with widened start/end).
 * @param {SourceEvent} ev
 * @param {Job} job
 * @returns {PushedEvent}
 */
function applyBuffer(ev, job) {
  const { before, after, subject, showAs } = bufferFor(job, ev.summary);
  return {
    uid: ev.uid,
    summary: ev.summary,
    allDay: ev.allDay,
    start: new Date(ev.start.getTime() - before * 60_000),
    end:   new Date(ev.end.getTime()   + after  * 60_000),
    subject,
    showAs,
    bufferBefore: before,
    bufferAfter: after,
  };
}

// --- SQLite state ------------------------------------------------------------
//
// Two tables:
//   events — one row per (job_id, source uid) we've ever pushed. Stores the
//            Outlook event id, the source times we used, and a fingerprint of
//            what we last pushed so we can detect user edits.
//   meta   — k/v scratch (currently just `last_sync`).
//
// Uses node:sqlite (Node 22+ builtin) so there are no native deps to install.

/**
 * Open (or create) state.db with WAL mode and ensure schema. Idempotent.
 * @returns {import("node:sqlite").DatabaseSync}
 */
function openDb() {
  const db = new DatabaseSync(DB_PATH);
  db.exec(`
    PRAGMA journal_mode = WAL;
    PRAGMA synchronous = NORMAL;
    CREATE TABLE IF NOT EXISTS events (
      job_id              TEXT NOT NULL,
      uid                 TEXT NOT NULL,
      outlook_id          TEXT NOT NULL,
      source_start_iso    TEXT NOT NULL,
      source_end_iso      TEXT NOT NULL,
      source_summary      TEXT NOT NULL DEFAULT '',
      pushed_subject      TEXT NOT NULL,
      pushed_fingerprint  TEXT NOT NULL,
      updated_at          TEXT NOT NULL,
      PRIMARY KEY (job_id, uid)
    );
    CREATE INDEX IF NOT EXISTS idx_events_start ON events(source_start_iso);
    CREATE TABLE IF NOT EXISTS meta (
      key   TEXT PRIMARY KEY,
      value TEXT NOT NULL
    );
  `);
  // Forward-compat: add source_summary to pre-existing DBs that didn't have it.
  try { db.exec(`ALTER TABLE events ADD COLUMN source_summary TEXT NOT NULL DEFAULT ''`); } catch { /* already exists */ }
  return db;
}

// --- AppleScript bridge -----------------------------------------------------
//
// AppleScript is the only stable IPC into Legacy Outlook for Mac. We build the
// script as a string, shell out via osascript, and parse stdout. Every value
// that comes from JS or user config goes through escapeAS() first.

/**
 * Escape a string for embedding inside an AppleScript double-quoted literal.
 * Does NOT handle newlines — feed it single-line values only.
 * @param {*} s
 * @returns {string}
 */
function escapeAS(s) {
  return String(s ?? "").replace(/\\/g, "\\\\").replace(/"/g, '\\"');
}

// Prepended to every script that needs to build or format dates. Defined once
// here so the snippets below stay readable.
const AS_HELPERS = `
on buildDate(y, mo, d, h, mi, s)
    set theDate to current date
    set day of theDate to 1
    set year of theDate to y
    set month of theDate to mo
    set day of theDate to d
    set time of theDate to (h * hours) + (mi * minutes) + s
    return theDate
end buildDate

on pad2(n)
    set t to (n as integer) as text
    if (count of t) < 2 then set t to "0" & t
    return t
end pad2

on fmtDate(d)
    set y to (year of d) as integer
    set mo to (month of d) as integer
    set dy to (day of d) as integer
    set hh to (hours of d) as integer
    set mm to (minutes of d) as integer
    set ss to (seconds of d) as integer
    return (y as text) & my pad2(mo) & my pad2(dy) & "T" & my pad2(hh) & my pad2(mm) & my pad2(ss)
end fmtDate
`;

/**
 * Build an AppleScript expression that resolves to a `date` for `dt`,
 * interpreted as local wall-clock (AppleScript dates have no timezone).
 * @param {Date} dt
 * @returns {string}
 */
function applescriptDate(dt) {
  const Y = dt.getFullYear();
  const M = dt.getMonth() + 1;
  const D = dt.getDate();
  const h = dt.getHours();
  const m = dt.getMinutes();
  const s = dt.getSeconds();
  return `(my buildDate(${Y}, ${M}, ${D}, ${h}, ${m}, ${s}))`;
}

/**
 * Build the AppleScript fragment that selects the job's target calendar.
 * Prefer calendarId (numeric, stable); names like "Calendar" are ambiguous
 * across multiple accounts.
 * @param {Job} job
 * @returns {string}
 */
function calendarClause(job) {
  if (job.calendarId) {
    return `(first calendar whose id is ${job.calendarId})`;
  }
  const cal = escapeAS(job.calendarName);
  if (job.accountName) {
    return `calendar "${cal}" of exchange account "${escapeAS(job.accountName)}"`;
  }
  return `calendar "${cal}"`;
}

/**
 * Map a YAML `showAs` value onto the AppleScript keyword Outlook expects.
 * Unknown values fall back to "busy".
 * @param {string} showAs
 * @returns {"free"|"tentative"|"busy"|"out of office"|"working elsewhere"}
 */
function freeBusyKeyword(showAs) {
  switch ((showAs || "busy").toLowerCase()) {
    case "free": return "free";
    case "tentative": return "tentative";
    case "outofoffice":
    case "out_of_office":
    case "oof": return "out of office";
    case "workingelsewhere":
    case "working_elsewhere": return "working elsewhere";
    default: return "busy";
  }
}

/**
 * Shell out to osascript and return trimmed stdout. OSA_BIN env override
 * exists for tests; 8 MiB buffer is overkill but cheap.
 * @param {string} script
 * @returns {Promise<string>}
 */
async function runOsa(script) {
  const bin = process.env.OSA_BIN || "/usr/bin/osascript";
  const { stdout } = await execFileP(bin, ["-e", script], { maxBuffer: 8 * 1024 * 1024 });
  return stdout.trim();
}

/**
 * Pipe-joined snapshot of the four fields we manage: start|end|allDay|subject.
 * Stored in state.db so we can compare against the live event next sync and
 * detect manual edits. Format matches AppleScript `fmtDate` (see AS_HELPERS).
 * @param {Date} start
 * @param {Date} end
 * @param {boolean} allDay
 * @param {string} subject
 * @returns {string}
 */
function localFingerprint(start, end, allDay, subject) {
  const pad = (n) => String(n).padStart(2, "0");
  const f = (d) =>
    `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}T` +
    `${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
  return `${f(start)}|${f(end)}|${allDay ? "1" : "0"}|${subject}`;
}

// Sentinel returned by readLiveFingerprint when the event is gone from
// Outlook (user deleted it, or it was never created in a dry-run path).
const LIVE_MISSING = "__MISSING__";

/**
 * Read the four fingerprinted fields off the live Outlook event, formatted
 * identically to {@link localFingerprint} so string equality is meaningful.
 * @param {string} outlookId
 * @returns {Promise<string>} Fingerprint, or {@link LIVE_MISSING} if gone.
 */
async function readLiveFingerprint(outlookId) {
  const script = `${AS_HELPERS}
tell application "Microsoft Outlook"
    try
        set e to first calendar event whose id is ${outlookId}
    on error
        return "${LIVE_MISSING}"
    end try
    set subj to subject of e
    -- Don't rename to st/en: 'st' collides with Outlook's dictionary (street).
    set theStart to start time of e
    set theEnd to end time of e
    set ad to all day flag of e
    if ad then
        set adTxt to "1"
    else
        set adTxt to "0"
    end if
    return (my fmtDate(theStart)) & "|" & (my fmtDate(theEnd)) & "|" & adTxt & "|" & subj
end tell`;
  return await runOsa(script);
}

/**
 * Create one calendar event in the job's target calendar. The body carries
 * the marker + job + source uid so the event is greppable later in Outlook.
 * @param {Job} job
 * @param {PushedEvent} pushed
 * @param {string} srcUid    Original ICS uid (or routine synthetic uid).
 * @param {boolean} dryRun
 * @returns {Promise<string|null>} Outlook id of the new event, or null on dry-run.
 */
async function createEvent(job, pushed, srcUid, dryRun) {
  const subj = escapeAS(pushed.subject);
  const body = escapeAS(`${job.marker} job=${job.name} uid=${srcUid}`);
  const start = applescriptDate(pushed.start);
  const end = applescriptDate(pushed.end);
  const fb = freeBusyKeyword(pushed.showAs);
  const priv = job.private ? "true" : "false";
  const allDay = pushed.allDay ? "true" : "false";

  const script = `${AS_HELPERS}
tell application "Microsoft Outlook"
    set newEvent to make new calendar event at ${calendarClause(job)} with properties {subject:"${subj}", content:"${body}", start time:${start}, end time:${end}, all day flag:${allDay}, free busy status:${fb}, is private:${priv}${buildReminderProps(job.reminderMinutes)}}
    return id of newEvent
end tell`;
  if (dryRun) {
    log("INFO", `[${job.name}] DRY: would CREATE ${srcUid} ${pushed.start.toISOString()} -> ${pushed.end.toISOString()} (+${pushed.bufferBefore}/-${pushed.bufferAfter}m buf)`);
    return null;
  }
  return await runOsa(script);
}

/**
 * Overwrite subject/start/end/allDay on an existing event. Deliberately does
 * NOT touch body/free-busy/private — they don't drift in practice and
 * rewriting them would clobber any user tweaks to those fields.
 * @param {Job} job
 * @param {string} outlookId
 * @param {PushedEvent} pushed
 * @param {boolean} dryRun
 * @returns {Promise<void>}
 */
async function updateEvent(job, outlookId, pushed, dryRun) {
  const subj = escapeAS(pushed.subject);
  const start = applescriptDate(pushed.start);
  const end = applescriptDate(pushed.end);
  const allDay = pushed.allDay ? "true" : "false";
  const script = `${AS_HELPERS}
tell application "Microsoft Outlook"
    set theEvent to first calendar event whose id is ${outlookId}
    set subject of theEvent to "${subj}"
    set start time of theEvent to ${start}
    set end time of theEvent to ${end}
    set all day flag of theEvent to ${allDay}
end tell`;
  if (dryRun) {
    log("INFO", `[${job.name}] DRY: would UPDATE (id=${outlookId}) -> ${pushed.start.toISOString()}..${pushed.end.toISOString()}`);
    return;
  }
  await runOsa(script);
}

/**
 * Best-effort delete: if the event is already gone, the AppleScript `try`
 * swallows it.
 * @param {string} outlookId
 * @param {boolean} dryRun
 * @returns {Promise<void>}
 */
async function deleteEvent(outlookId, dryRun) {
  const script = `tell application "Microsoft Outlook"
    try
        delete (first calendar event whose id is ${outlookId})
    end try
end tell`;
  if (dryRun) {
    log("INFO", `DRY: would DELETE id=${outlookId}`);
    return;
  }
  await runOsa(script);
}

// --- ICS parsing & filtering ------------------------------------------------

function inWindow(date, daysPast, daysFuture) {
  const now = Date.now();
  const past = now - daysPast * 86400_000;
  const future = now + daysFuture * 86400_000;
  const t = date.getTime();
  return t >= past && t <= future;
}

/**
 * Flatten VEVENTs from node-ical into concrete occurrences inside the sync
 * window. Recurrence handling:
 *   - `rrule.between()` generates raw occurrences
 *   - `exdate` removes cancelled ones
 *   - `recurrences[isoDay]` replaces individual occurrences with their override
 * Each occurrence gets a synthetic uid `<baseUid>::YYYY-MM-DD` so the state
 * table tracks it independently of its siblings.
 * @param {Object} parsed   Output of `ical.sync.parseICS`.
 * @param {number} daysPast
 * @param {number} daysFuture
 * @returns {SourceEvent[]}
 */
function expandRecurringInWindow(parsed, daysPast, daysFuture) {
  const events = [];
  const now = Date.now();
  const windowStart = new Date(now - daysPast * 86400_000);
  const windowEnd = new Date(now + daysFuture * 86400_000);

  for (const k of Object.keys(parsed)) {
    const v = parsed[k];
    if (v.type !== "VEVENT") continue;
    const baseUid = v.uid;
    const baseSummary = v.summary || "";
    const allDay = v.datetype === "date";

    if (!v.rrule) {
      if (!(v.start instanceof Date) || !(v.end instanceof Date)) continue;
      events.push({ uid: baseUid, summary: baseSummary, start: v.start, end: v.end, allDay });
      continue;
    }

    const duration = v.end.getTime() - v.start.getTime();
    const occurrences = v.rrule.between(windowStart, windowEnd, true);
    const exdates = v.exdate ? Object.values(v.exdate).map((d) => +new Date(d)) : [];
    const overrides = v.recurrences || {};

    for (const occ of occurrences) {
      const occKey = occ.toISOString().slice(0, 10);
      if (overrides[occKey]) {
        const o = overrides[occKey];
        events.push({
          uid: `${baseUid}::${occKey}`,
          summary: o.summary || baseSummary,
          start: o.start,
          end: o.end,
          allDay: o.datetype === "date",
        });
        continue;
      }
      if (exdates.includes(+occ)) continue;
      events.push({
        uid: `${baseUid}::${occKey}`,
        summary: baseSummary,
        start: occ,
        end: new Date(+occ + duration),
        allDay,
      });
    }
  }
  return events;
}

/**
 * Fetch the ICS feed body. Follows redirects (Fastmail bounces through a CDN);
 * no auth header — the URL itself is the credential.
 * @param {string} url
 * @returns {Promise<string>}
 */
async function fetchIcs(url) {
  const res = await fetch(url, { redirect: "follow" });
  if (!res.ok) throw new Error(`HTTP ${res.status} fetching ICS`);
  return await res.text();
}

/**
 * Fetch the feed, expand recurrences, then drop events that fail the job's
 * filter rules (skipDays / workHours / skipSummariesMatching).
 * @param {Job} cfg
 * @returns {Promise<{desired: Map<string,SourceEvent>, filteredOut: {ev:SourceEvent, reason:string}[]}>}
 */
async function loadIcsDesired(cfg) {
  log("INFO", `[${cfg.name}] fetching ICS (window: -${cfg.syncWindowDaysPast}d to +${cfg.syncWindowDaysFuture}d, respectUserEdits=${cfg.respectUserEdits})`);
  const text = await fetchIcs(cfg.icsUrl);
  const parsed = ical.sync.parseICS(text);
  const expanded = expandRecurringInWindow(parsed, cfg.syncWindowDaysPast, cfg.syncWindowDaysFuture);
  const desired = new Map();
  const filteredOut = [];
  const filter = cfg.filter;
  const skipDays = filter?.skipDays != null ? new Set(parseScheduleDays(filter.skipDays)) : null;
  let whStart = null, whEnd = null;
  if (filter?.workHours != null) {
    const [sh, sm] = parseHHMM(filter.workHours.start, `${cfg.name}.filter.workHours.start`);
    const [eh, em] = parseHHMM(filter.workHours.end,   `${cfg.name}.filter.workHours.end`);
    whStart = sh * 60 + sm;
    whEnd   = eh * 60 + em;
  }
  const skipSummaryREs = Array.isArray(filter?.skipSummariesMatching)
    ? filter.skipSummariesMatching.map(p => ({ src: p, re: compileMatch(p) }))
    : [];

  for (const ev of expanded) {
    if (!inWindow(ev.start, cfg.syncWindowDaysPast, cfg.syncWindowDaysFuture)) continue;

    let reason = null;
    if (skipDays) {
      const iso = ((ev.start.getDay() + 6) % 7) + 1; // 1=Mon..7=Sun
      if (skipDays.has(iso)) reason = "weekend/skip-day";
    }
    if (!reason && whStart != null && !ev.allDay) {
      const minOfDay = ev.start.getHours() * 60 + ev.start.getMinutes();
      if (minOfDay < whStart || minOfDay >= whEnd) reason = "outside work-hours";
    }
    if (!reason && skipSummaryREs.length) {
      const summary = ev.summary ?? "";
      const hit = skipSummaryREs.find(r => r.re.test(summary));
      if (hit) reason = `summary matches /${hit.src}/`;
    }
    if (reason) { filteredOut.push({ ev, reason }); continue; }

    desired.set(ev.uid, ev);
  }
  if (filteredOut.length) {
    log("INFO", `[${cfg.name}] filtered out ${filteredOut.length} event(s) by job filter`);
  }
  return { desired, filteredOut };
}

// --- Routine expansion ------------------------------------------------------
//
// A "routine" is a recurring event defined entirely in config.yaml — no ICS
// feed. We generate occurrences inside the sync window from `schedule.days`
// plus startTime/endTime (or allDay:true), optionally every Nth week anchored
// at `anchorDate`.

const DAY_NAME_TO_ISO = { mon:1, tue:2, wed:3, thu:4, fri:5, sat:6, sun:7 };

/**
 * Normalise any mix of weekday names, numbers, and aliases ("weekdays",
 * "weekends", "daily", "all") into a sorted array of ISO weekday numbers
 * (1=Mon..7=Sun).
 * @param {*} raw
 * @returns {number[]}
 */
function parseScheduleDays(raw) {
  if (raw == null) throw new Error("schedule.days is required");
  let list = Array.isArray(raw) ? raw : [raw];
  const out = new Set();
  for (const item of list) {
    if (typeof item === "number") {
      if (item < 1 || item > 7) throw new Error(`schedule.days: number ${item} must be 1..7 (Mon..Sun)`);
      out.add(item);
      continue;
    }
    const s = String(item).toLowerCase().trim();
    if (s === "weekdays") { for (const n of [1,2,3,4,5]) out.add(n); continue; }
    if (s === "weekends") { for (const n of [6,7])       out.add(n); continue; }
    if (s === "daily" || s === "all") { for (const n of [1,2,3,4,5,6,7]) out.add(n); continue; }
    const key = s.slice(0, 3);
    if (!(key in DAY_NAME_TO_ISO)) throw new Error(`schedule.days: unknown day ${JSON.stringify(item)}`);
    out.add(DAY_NAME_TO_ISO[key]);
  }
  return [...out].sort();
}

/**
 * Parse "HH:MM" 24h time.
 * @param {string} s
 * @param {string} field  YAML path, used only in error messages.
 * @returns {[number, number]} [hours, minutes]
 */
function parseHHMM(s, field) {
  const m = String(s ?? "").match(/^(\d{1,2}):(\d{2})$/);
  if (!m) throw new Error(`${field}: expected "HH:MM", got ${JSON.stringify(s)}`);
  const h = parseInt(m[1], 10), mi = parseInt(m[2], 10);
  if (h < 0 || h > 23 || mi < 0 || mi > 59) throw new Error(`${field}: out of range`);
  return [h, mi];
}

function pad2(n) { return String(n).padStart(2, "0"); }

/**
 * Walk each day in the sync window and emit a synthetic event for matching
 * days. For `intervalWeeks > 1`, weeks are counted off the Monday of
 * `schedule.anchorDate`.
 * @param {Job} cfg
 * @returns {SourceEvent[]}
 */
function expandRoutineInWindow(cfg) {
  const sched = cfg.schedule;
  const days = parseScheduleDays(sched.days);
  const allDay = sched.allDay === true;
  let sh = 0, sm = 0, eh = 0, em = 0;
  if (!allDay) {
    [sh, sm] = parseHHMM(sched.startTime, `${cfg.name}.schedule.startTime`);
    [eh, em] = parseHHMM(sched.endTime,   `${cfg.name}.schedule.endTime`);
    const startMin = sh * 60 + sm;
    const endMin   = eh * 60 + em;
    if (endMin <= startMin) {
      throw new Error(`[${cfg.name}] schedule.endTime must be after startTime (got ${sched.startTime}–${sched.endTime})`);
    }
  }

  const intervalWeeks = sched.intervalWeeks ? Math.floor(Number(sched.intervalWeeks)) : 1;
  let anchorMondayMs = null;
  if (intervalWeeks > 1) {
    const m = String(sched.anchorDate).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    const aDate = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    anchorMondayMs = mondayOfWeek(aDate).getTime();
  }

  const now = Date.now();
  const winStart = new Date(now - cfg.syncWindowDaysPast   * 86400_000);
  const winEnd   = new Date(now + cfg.syncWindowDaysFuture * 86400_000);
  const events = [];

  const cursor = new Date(winStart.getFullYear(), winStart.getMonth(), winStart.getDate());
  const stop   = new Date(winEnd.getFullYear(),   winEnd.getMonth(),   winEnd.getDate());
  while (cursor <= stop) {
    // JS getDay(): 0=Sun..6=Sat; convert to ISO 1=Mon..7=Sun
    const iso = ((cursor.getDay() + 6) % 7) + 1;
    if (days.includes(iso)) {
      let include = true;
      if (intervalWeeks > 1) {
        const cursorMondayMs = mondayOfWeek(cursor).getTime();
        const weeksDiff = Math.round((cursorMondayMs - anchorMondayMs) / (7 * 86400_000));
        include = (((weeksDiff % intervalWeeks) + intervalWeeks) % intervalWeeks) === 0;
      }
      if (include) {
        const dayKey = `${cursor.getFullYear()}-${pad2(cursor.getMonth() + 1)}-${pad2(cursor.getDate())}`;
        let startDt, endDt;
        if (allDay) {
          startDt = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate(), 0, 0, 0);
          endDt   = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate() + 1, 0, 0, 0);
        } else {
          startDt = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate(), sh, sm, 0);
          endDt   = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate(), eh, em, 0);
        }
        events.push({
          uid: `routine::${cfg.name}::${dayKey}`,
          summary: cfg.subjectTemplate,
          start: startDt,
          end: endDt,
          allDay,
        });
      }
    }
    cursor.setDate(cursor.getDate() + 1);
  }
  return events;
}

/**
 * Monday (midnight local) of the ISO week containing `d`.
 * @param {Date} d
 * @returns {Date}
 */
function mondayOfWeek(d) {
  const iso = ((d.getDay() + 6) % 7) + 1; // 1=Mon..7=Sun
  const monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() - (iso - 1));
  return monday;
}

/**
 * Counterpart to {@link loadIcsDesired} for routines: synthesises the desired
 * set from YAML. Routines have no "filtered out" concept.
 * @param {Job} cfg
 * @returns {{desired: Map<string,SourceEvent>, filteredOut: never[]}}
 */
function loadRoutineDesired(cfg) {
  log("INFO", `[${cfg.name}] generating routine (window: -${cfg.syncWindowDaysPast}d to +${cfg.syncWindowDaysFuture}d, respectUserEdits=${cfg.respectUserEdits})`);
  const expanded = expandRoutineInWindow(cfg);
  const desired = new Map();
  for (const ev of expanded) {
    if (!inWindow(ev.start, cfg.syncWindowDaysPast, cfg.syncWindowDaysFuture)) continue;
    desired.set(ev.uid, ev);
  }
  return { desired, filteredOut: [] };
}

// --- Sync engine ------------------------------------------------------------
//
// Reconciles the `desired` set (from ICS or routine) against state.db.
// For each desired uid:
//   - not in DB           -> CREATE in Outlook, insert row
//   - in DB, fp unchanged -> skip
//   - in DB, fp changed   -> UPDATE (unless respectUserEdits & user touched it)
// Then walks state.db rows not present in `desired` and DELETEs them (with
// the same user-edit guard).

/**
 * Reconcile the `desired` set (from ICS or routine) against state.db.
 *
 * For each desired uid:
 *   - not in DB           -> CREATE in Outlook, insert row
 *   - in DB, fp unchanged -> skip
 *   - in DB, fp changed   -> UPDATE (unless respectUserEdits and user touched it)
 *
 * Then walk state.db rows not present in `desired` and DELETE them (with the
 * same user-edit guard).
 *
 * @param {Job} cfg
 * @param {{desired: Map<string,SourceEvent>, filteredOut?: {ev:SourceEvent,reason:string}[]}} source
 * @param {import("node:sqlite").DatabaseSync} db
 * @param {boolean} dryRun
 * @returns {Promise<number>} Number of failed operations (0 == clean run).
 */
async function syncDesired(cfg, source, db, dryRun) {
  const { desired, filteredOut = [] } = source;
  log("INFO", `[${cfg.name}] desired events in window: ${desired.size}`);

  const stmtGet = db.prepare(
    `SELECT outlook_id, pushed_fingerprint, pushed_subject, source_start_iso, source_end_iso, source_summary
       FROM events WHERE job_id = ? AND uid = ?`
  );
  const stmtUpsert = db.prepare(`
    INSERT INTO events (job_id, uid, outlook_id, source_start_iso, source_end_iso, source_summary, pushed_subject, pushed_fingerprint, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(job_id, uid) DO UPDATE SET
      outlook_id         = excluded.outlook_id,
      source_start_iso   = excluded.source_start_iso,
      source_end_iso     = excluded.source_end_iso,
      source_summary     = excluded.source_summary,
      pushed_subject     = excluded.pushed_subject,
      pushed_fingerprint = excluded.pushed_fingerprint,
      updated_at         = excluded.updated_at
  `);
  const stmtDelete    = db.prepare(`DELETE FROM events WHERE job_id = ? AND uid = ?`);
  const stmtAllForJob = db.prepare(
    `SELECT uid, outlook_id, pushed_fingerprint, pushed_subject, source_start_iso, source_end_iso, source_summary
       FROM events WHERE job_id = ?`
  );

  let created = 0, updated = 0, deleted = 0, skipped = 0,
      userEdited = 0, releasedToUser = 0, failed = 0;
  const rows = [];   // per-event rows for the final console.table
  const now = () => new Date().toISOString();

  const fmtWhen = (start, end, allDay) => {
    const opts = { weekday: "short", month: "short", day: "2-digit" };
    const dayPart = start.toLocaleDateString(undefined, opts);
    if (allDay) return `${dayPart} (all-day)`;
    const t = (d) => d.toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit", hour12: false });
    return `${dayPart} ${t(start)}–${t(end)}`;
  };
  const shortUid = (u) => (u.length > 18 ? "…" + u.slice(-15) : u);
  const pushRow = (action, when, source, outlook, uid) =>
    rows.push({ action, when, source, outlook, uid: shortUid(uid) });

  // Phase 1: for each desired event, create / update / skip.
  for (const [uid, srcEv] of desired) {
    const pushed = applyBuffer(srcEv, cfg);
    const newFp  = localFingerprint(pushed.start, pushed.end, pushed.allDay, pushed.subject);
    const existing = stmtGet.get(cfg.name, uid);
    const when = fmtWhen(srcEv.start, srcEv.end, srcEv.allDay);
    const sourceSummary = srcEv.summary ?? "";

    try {
      if (!existing) {
        const id = await createEvent(cfg, pushed, uid, dryRun);
        if (!dryRun) {
          stmtUpsert.run(
            cfg.name, uid, String(id),
            srcEv.start.toISOString(), srcEv.end.toISOString(),
            sourceSummary, pushed.subject, newFp, now()
          );
        }
        created++;
        pushRow("CREATE", when, sourceSummary, pushed.subject, uid);
        continue;
      }

      if (existing.pushed_fingerprint === newFp) {
        skipped++;
        pushRow("skip", when, sourceSummary, pushed.subject, uid);
        continue;
      }

      if (cfg.respectUserEdits) {
        const live = dryRun ? existing.pushed_fingerprint : await readLiveFingerprint(existing.outlook_id);
        if (live === LIVE_MISSING) {
          // User deleted the event in Outlook. Respect that — do NOT recreate.
          // Drop from DB so we stop checking; user can recover via `npm run cleanup`.
          log("INFO", `[${cfg.name}] RELEASE uid=${uid}: Outlook event missing (user deleted); forgetting it`);
          if (!dryRun) stmtDelete.run(cfg.name, uid);
          releasedToUser++;
          pushRow("RELEASE (deleted in Outlook)", when, sourceSummary, pushed.subject, uid);
          continue;
        }
        if (live !== existing.pushed_fingerprint) {
          log("INFO", `[${cfg.name}] SKIP uid=${uid}: event manually edited in Outlook (live≠last-pushed)`);
          userEdited++;
          pushRow("user-edited", when, sourceSummary, pushed.subject, uid);
          continue;
        }
      }

      await updateEvent(cfg, existing.outlook_id, pushed, dryRun);
      if (!dryRun) {
        stmtUpsert.run(
          cfg.name, uid, existing.outlook_id,
          srcEv.start.toISOString(), srcEv.end.toISOString(),
          sourceSummary, pushed.subject, newFp, now()
        );
      }
      updated++;
      pushRow("UPDATE", when, sourceSummary, pushed.subject, uid);
    } catch (err) {
      log("ERROR", `[${cfg.name}] failed for uid=${uid}: ${err.message}`);
      failed++;
      pushRow("FAILED", when, sourceSummary, pushed.subject, uid);
    }
  }

  // Phase 2: anything in state.db that's no longer desired -> delete (or
  // release, if the user has edited it since we last pushed).
  for (const row of stmtAllForJob.all(cfg.name)) {
    if (desired.has(row.uid)) continue;
    const start = new Date(row.source_start_iso);
    const end   = new Date(row.source_end_iso);
    // outside window: just forget about it, don't touch Outlook
    if (!inWindow(start, cfg.syncWindowDaysPast, cfg.syncWindowDaysFuture)) {
      if (!dryRun) stmtDelete.run(cfg.name, row.uid);
      continue;
    }
    const when = fmtWhen(start, end, false);
    const sourceSummary = row.source_summary ?? "";
    try {
      if (cfg.respectUserEdits) {
        const live = dryRun ? row.pushed_fingerprint : await readLiveFingerprint(row.outlook_id);
        if (live === LIVE_MISSING) {
          if (!dryRun) stmtDelete.run(cfg.name, row.uid);
          continue;
        }
        if (live !== row.pushed_fingerprint) {
          log("INFO", `[${cfg.name}] RELEASE uid=${row.uid}: source removed it but user edited; leaving Outlook event in place and forgetting it`);
          if (!dryRun) stmtDelete.run(cfg.name, row.uid);
          releasedToUser++;
          pushRow("RELEASE (source gone, user edited)", when, sourceSummary, row.pushed_subject, row.uid);
          continue;
        }
      }
      await deleteEvent(row.outlook_id, dryRun);
      if (!dryRun) stmtDelete.run(cfg.name, row.uid);
      deleted++;
      pushRow("DELETE", when, sourceSummary, row.pushed_subject, row.uid);
    } catch (err) {
      log("ERROR", `[${cfg.name}] failed to delete uid=${row.uid}: ${err.message}`);
      failed++;
      pushRow("FAILED (delete)", when, sourceSummary, row.pushed_subject, row.uid);
    }
  }

  log("INFO", `[${cfg.name}] done. created=${created} updated=${updated} deleted=${deleted} skipped=${skipped} userEdited=${userEdited} releasedToUser=${releasedToUser} failed=${failed}${dryRun ? " (dry-run)" : ""}`);

  for (const f of filteredOut) {
    pushRow(`filtered (${f.reason})`, fmtWhen(f.ev.start, f.ev.end, f.ev.allDay),
            f.ev.summary ?? "", "—", f.ev.uid);
  }

  if (rows.length > 0 && SHOW_TABLE) {
    // Order rows for readability: action groups first (creates/updates/etc. before skips), then by time.
    const order = { CREATE: 0, UPDATE: 1, DELETE: 2, "RELEASE (deleted in Outlook)": 3,
                    "RELEASE (source gone, user edited)": 3, "user-edited": 4,
                    FAILED: 5, "FAILED (delete)": 5, skip: 9 };
    const sorted = [...rows].sort((a, b) => {
      const fa = a.action.startsWith("filtered") ? 8 : (order[a.action] ?? 6);
      const fb = b.action.startsWith("filtered") ? 8 : (order[b.action] ?? 6);
      if (fa !== fb) return fa - fb;
      return a.when.localeCompare(b.when);
    });
    console.log(`\n[${cfg.name}] per-event detail:`);
    console.table(sorted);
  }
  return failed;
}

// --- Job runners + entry point ----------------------------------------------

/**
 * Run one ICS-feed job end to end: defaults -> fetch -> expand -> reconcile.
 * @param {Object} job   Raw job (pre-defaults).
 * @param {import("node:sqlite").DatabaseSync} db
 * @param {boolean} dryRun
 * @returns {Promise<number>} Failure count from {@link syncDesired}.
 */
async function runIcsJob(job, db, dryRun) {
  const cfg = applyDefaults(job);
  const desired = await loadIcsDesired(cfg);
  return await syncDesired(cfg, desired, db, dryRun);
}

/**
 * Run one routine job end to end: defaults -> expand -> reconcile.
 * @param {Object} job
 * @param {import("node:sqlite").DatabaseSync} db
 * @param {boolean} dryRun
 * @returns {Promise<number>}
 */
async function runRoutineJob(job, db, dryRun) {
  const cfg = applyDefaults(job);
  const desired = loadRoutineDesired(cfg);
  return await syncDesired(cfg, desired, db, dryRun);
}

async function main() {
  // Late-bound CLI parse so importing sync.mjs (e.g. from tests) is side-effect-free.
  try {
    const parsed = parseSharedArgs(process.argv.slice(2));
    args = parsed.flags;
    CLI_CONFIG = parsed.configPath;
  } catch (e) { console.error(e.message); process.exit(2); }
  CONFIG_YAML = resolveConfigPath(CLI_CONFIG, HERE);
  DRY_RUN_FLAG = args.has("--dry-run");
  VERBOSE = args.has("--verbose") || args.has("-v");
  SHOW_TABLE = !args.has("--no-table");

  const config = loadConfig();
  if (!config) {
    console.error(`No config found at ${CONFIG_YAML}.`);
    if (CLI_CONFIG) {
      console.error(`(Path was supplied via --config.)`);
    } else {
      console.error(`Copy config.example.yaml -> config.yaml in ${HERE}, or pass --config <path>.`);
    }
    process.exit(2);
  }
  const dryRun = DRY_RUN_FLAG || !!config.dryRun;
  const calJobs = Array.isArray(config.calendars) ? config.calendars : [];
  const routines = Array.isArray(config.routines)  ? config.routines  : [];
  if (calJobs.length === 0 && routines.length === 0) {
    console.error(`config: must define at least one entry under 'calendars:' or 'routines:'.`);
    process.exit(2);
  }

  const errs = [];
  const stateErr = validateStatePath(config.statePath);
  if (stateErr) errs.push(stateErr);
  const seenNames = new Set();
  calJobs.forEach((j, i) => {
    errs.push(...validateJob(j, i));
    if (j.name) {
      if (seenNames.has(j.name)) errs.push(`calendars[${i}].name '${j.name}' is duplicated`);
      seenNames.add(j.name);
    }
  });
  routines.forEach((r, i) => {
    errs.push(...validateRoutine(r, i));
    if (r.name) {
      if (seenNames.has(r.name)) errs.push(`routines[${i}].name '${r.name}' collides with another job name`);
      seenNames.add(r.name);
    }
  });
  if (errs.length) {
    console.error("Configuration problems:");
    for (const e of errs) console.error("  - " + e);
    process.exit(2);
  }

  DB_PATH = resolveStatePath(config, CONFIG_YAML, HERE);
  log("INFO", `config=${CONFIG_YAML} state=${DB_PATH}`);
  const db = openDb();
  const stmtMetaSet = db.prepare(`INSERT INTO meta(key, value) VALUES(?, ?)
                                  ON CONFLICT(key) DO UPDATE SET value = excluded.value`);

  let totalFailed = 0;
  for (const job of calJobs) {
    try {
      totalFailed += await runIcsJob(job, db, dryRun);
    } catch (err) {
      log("ERROR", `[${job.name}] job aborted: ${err.message}`);
      totalFailed++;
    }
  }
  for (const routine of routines) {
    try {
      totalFailed += await runRoutineJob(routine, db, dryRun);
    } catch (err) {
      log("ERROR", `[${routine.name}] routine aborted: ${err.message}`);
      totalFailed++;
    }
  }

  if (!dryRun) stmtMetaSet.run("last_sync", new Date().toISOString());
  db.close();

  if (totalFailed > 0) process.exit(1);
}

// Only auto-run when invoked directly (e.g. `node sync.mjs`). Importers (tests)
// get the exports below without firing main().
if (import.meta.url === pathToFileURL(process.argv[1] ?? "").href) {
  main().catch((err) => {
    log("FATAL", err.stack || err.message);
    process.exit(1);
  });
}

// Exports for tests. Pure helpers only — anything that touches Outlook,
// the network, or the DB stays internal so importers can't accidentally
// trigger real side effects.
export {
  compileMatch,
  escapeAS,
  validateJob,
  validateRoutine,
  validateReminderMinutes,
  buildReminderProps,
  applyDefaults,
  bufferFor,
  applyBuffer,
  localFingerprint,
  parseScheduleDays,
  parseHHMM,
  expandRoutineInWindow,
  mondayOfWeek,
  inWindow,
};
