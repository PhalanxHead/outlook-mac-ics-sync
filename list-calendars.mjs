#!/usr/bin/env node
// SPDX-License-Identifier: GPL-3.0-or-later
// Lists every Outlook calendar with its ID and owning account, so you can
// pick the right one for `calendarId:` in config.yaml.
import { execFileSync } from "node:child_process";

const script = `
tell application "Microsoft Outlook"
    set output to ""
    repeat with c in calendars
        set calName to "?"
        set calId to "?"
        set acctName to "(none)"
        set acctType to "(unknown)"
        try
            set calName to name of c
        end try
        try
            set calId to id of c as text
        end try
        try
            set theAcct to account of c
            try
                set acctName to name of theAcct
            end try
            try
                set acctType to class of theAcct as text
            end try
        end try
        set output to output & calId & "|" & acctType & "|" & acctName & "|" & calName & linefeed
    end repeat
    return output
end tell
`;

try {
  const out = execFileSync("/usr/bin/osascript", ["-e", script], { encoding: "utf8" }).trim();
  if (!out) {
    console.error("Outlook returned no calendars.");
    process.exit(1);
  }
  const rows = out.split("\n").map(l => l.split("|"));
  const header = ["calendarId", "account_type", "account_name", "calendar_name"];
  const widths = header.map((h, i) => Math.max(h.length, ...rows.map(r => (r[i] ?? "").length)));
  const fmt = (parts) => parts.map((p, i) => (p ?? "").padEnd(widths[i])).join("   ");
  console.log("\nCopy a `calendarId` value below into your config.yaml.\n");
  console.log(fmt(header));
  console.log(widths.map(w => "─".repeat(w)).join("───"));
  for (const r of rows) console.log(fmt(r));
  console.log();
  const anyExchange = rows.some(r => r[1] === "exchange account");
  if (anyExchange) {
    console.log("✓ Exchange calendars are visible — you're on Legacy Outlook (good).");
  } else {
    console.log("⚠ No exchange accounts visible — you may be on \"New Outlook\".");
    console.log("  This tool requires Legacy Outlook. See README for the toggle.");
  }
} catch (err) {
  console.error("Failed to query Outlook. Is Outlook running?");
  console.error(err.message);
  process.exit(1);
}


