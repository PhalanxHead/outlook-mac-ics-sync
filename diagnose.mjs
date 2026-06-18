#!/usr/bin/env node
// SPDX-License-Identifier: GPL-3.0-or-later
// Diagnose where synced events actually landed (per job).
// Reads state.db, asks Outlook for each event's calendar + account, tallies.
//
// Pass `--config <path>` to inspect a non-default config's state.db.
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { DatabaseSync } from "node:sqlite";
import {
  parseSharedArgs,
  resolveConfigPath,
  loadConfigFile,
  resolveStatePath,
} from "./lib.mjs";

const execFileP = promisify(execFile);
const HERE = dirname(fileURLToPath(import.meta.url));
let CLI_PARSE;
try { CLI_PARSE = parseSharedArgs(process.argv.slice(2)); }
catch (e) { console.error(e.message); process.exit(2); }
const { configPath: CLI_CONFIG } = CLI_PARSE;
const CONFIG_YAML = resolveConfigPath(CLI_CONFIG, HERE);
const DB_PATH = resolveStatePath(loadConfigFile(CONFIG_YAML), CONFIG_YAML, HERE);

const db = new DatabaseSync(DB_PATH);
const cols = db.prepare(`PRAGMA table_info(events)`).all().map(r => r.name);
const hasJobId   = cols.includes("job_id");
const startCol   = cols.includes("source_start_iso") ? "source_start_iso" : "start_iso";
const select = hasJobId
  ? `SELECT job_id, uid, outlook_id, ${startCol} AS start_iso FROM events ORDER BY job_id, ${startCol}`
  : `SELECT 'default' AS job_id, uid, outlook_id, ${startCol} AS start_iso FROM events ORDER BY ${startCol}`;
const rows = db.prepare(select).all();
if (rows.length === 0) {
  console.log(`state.db at ${DB_PATH} is empty.`);
  process.exit(0);
}
console.log(`Inspecting ${rows.length} event(s) from ${DB_PATH}${hasJobId ? "" : " (legacy schema)"}...\n`);

const tally = new Map(); // "<job>\t<account :: calendar>" -> count
let missing = 0;

for (const row of rows) {
  const script = `
tell application "Microsoft Outlook"
    try
        set e to first calendar event whose id is ${row.outlook_id}
        set cal to calendar of e
        set calName to name of cal
        set acctName to "(local)"
        try
            set acctName to name of (account of e)
        end try
        return acctName & " :: " & calName
    on error
        return "MISSING"
    end try
end tell`;
  try {
    const { stdout } = await execFileP("/usr/bin/osascript", ["-e", script]);
    const where = stdout.trim();
    if (where === "MISSING") missing++;
    else {
      const key = `${row.job_id}\t${where}`;
      tally.set(key, (tally.get(key) ?? 0) + 1);
    }
  } catch {
    missing++;
  }
}

console.log("Events by job  ::  account :: calendar:");
for (const [key, count] of [...tally.entries()].sort((a, b) => b[1] - a[1])) {
  const [job, where] = key.split("\t");
  console.log(`  ${count.toString().padStart(4)}  [${job}]  ${where}`);
}
if (missing) console.log(`  ${missing.toString().padStart(4)}  (no longer exists / not found)`);

