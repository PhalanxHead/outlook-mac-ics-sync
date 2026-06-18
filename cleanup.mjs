#!/usr/bin/env node
// SPDX-License-Identifier: GPL-3.0-or-later
// Delete every event currently tracked in state.db from Outlook, then wipe the DB.
// Schema-agnostic: works for both the legacy single-job schema (no job_id column)
// and the current multi-job schema. Use when you want a clean slate.
//
// Pass `--config <path>` to operate on a non-default config's state.db.

import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { unlinkSync, existsSync } from "node:fs";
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
// loadConfigFile returns null when the file is missing; in that case
// resolveStatePath falls back to <scriptDir>/state.db so we still operate on
// the same DB the matching `sync` invocation would have used.
const DB_PATH = resolveStatePath(loadConfigFile(CONFIG_YAML), CONFIG_YAML, HERE);

if (!existsSync(DB_PATH)) {
  console.log(`No state.db at ${DB_PATH} — nothing to do.`);
  process.exit(0);
}

const db = new DatabaseSync(DB_PATH);
const cols = db.prepare(`PRAGMA table_info(events)`).all().map(r => r.name);
const hasJobId = cols.includes("job_id");
const select = hasJobId
  ? `SELECT job_id, uid, outlook_id FROM events`
  : `SELECT 'default' AS job_id, uid, outlook_id FROM events`;
const rows = db.prepare(select).all();

console.log(`Found ${rows.length} tracked event(s) in state.db (schema: ${hasJobId ? "multi-job" : "legacy"}).`);
if (rows.length === 0) {
  db.close();
  for (const ext of ["", "-wal", "-shm"]) {
    const p = DB_PATH + ext;
    if (existsSync(p)) unlinkSync(p);
  }
  console.log("Wiped state.db.");
  process.exit(0);
}

console.log("Deleting from Outlook...");
let ok = 0, fail = 0, gone = 0;
for (const row of rows) {
  const script = `tell application "Microsoft Outlook"
    try
        set e to first calendar event whose id is ${row.outlook_id}
        delete e
        return "ok"
    on error errMsg number errNum
        -- -1719 / -1728: Outlook can't find an event with that id (already gone).
        if errNum is -1719 or errNum is -1728 then
            return "gone"
        end if
        return "ERR: " & errMsg
    end try
end tell`;
  try {
    const { stdout } = await execFileP("/usr/bin/osascript", ["-e", script]);
    const result = stdout.trim();
    if (result === "ok") ok++;
    else if (result === "gone") gone++;
    else { console.error(`  [${row.job_id}] ${row.uid}: ${result}`); fail++; }
  } catch (err) {
    console.error(`  [${row.job_id}] ${row.uid}: ${err.message}`);
    fail++;
  }
}

db.close();
console.log(`\nDeleted from Outlook:        ${ok}`);
console.log(`Already gone (skipped):      ${gone}`);
console.log(`Failed:                      ${fail}`);

if (fail === 0) {
  for (const ext of ["", "-wal", "-shm"]) {
    const p = DB_PATH + ext;
    if (existsSync(p)) unlinkSync(p);
  }
  console.log("\nWiped state.db. Safe to re-run sync.");
} else {
  console.log("\nLeft state.db in place because some deletes failed. Inspect, fix, and re-run.");
  process.exit(1);
}
