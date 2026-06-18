// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect } from "vitest";
import { localFingerprint, applyBuffer, bufferFor, applyDefaults } from "../sync.mjs";

describe("localFingerprint", () => {
  it("encodes start|end|allDay|subject as YYYYMMDDTHHMMSS components", () => {
    const start = new Date(2026, 5, 15, 12, 0, 0);
    const end   = new Date(2026, 5, 15, 13, 30, 0);
    expect(localFingerprint(start, end, false, "Lunch"))
      .toBe("20260615T120000|20260615T133000|0|Lunch");
  });

  it("flips the all-day bit", () => {
    const d = new Date(2026, 5, 15, 0, 0, 0);
    expect(localFingerprint(d, d, true, "x")).toMatch(/\|1\|x$/);
    expect(localFingerprint(d, d, false, "x")).toMatch(/\|0\|x$/);
  });

  it("preserves the subject verbatim (no escaping at this layer)", () => {
    const d = new Date(2026, 5, 15, 9, 0, 0);
    expect(localFingerprint(d, d, false, 'has "quotes" & |pipes|'))
      .toContain('has "quotes" & |pipes|');
  });

  it("changes whenever any tracked field changes — i.e. detects edits", () => {
    const s = new Date(2026, 5, 15, 12, 0, 0);
    const e = new Date(2026, 5, 15, 13, 0, 0);
    const base = localFingerprint(s, e, false, "Lunch");
    expect(localFingerprint(new Date(s.getTime() + 60_000), e, false, "Lunch")).not.toBe(base);
    expect(localFingerprint(s, new Date(e.getTime() + 60_000), false, "Lunch")).not.toBe(base);
    expect(localFingerprint(s, e, true, "Lunch")).not.toBe(base);
    expect(localFingerprint(s, e, false, "Lunch ")).not.toBe(base);
  });
});

describe("bufferFor / applyBuffer", () => {
  const job = applyDefaults({
    name: "x", icsUrl: "https://x", calendarId: 1,
    subjectTemplate: "Personal: busy",
    showAs: "busy",
    buffer: {
      defaultBeforeMinutes: 0, defaultAfterMinutes: 0,
      rules: [
        { match: "(?i)lunch", beforeMinutes: 5, afterMinutes: 10, subjectTemplate: "🥗 Lunch" },
        { match: "^Travel:", beforeMinutes: 30, afterMinutes: 30 },
        { match: "(?i)doctor|dentist", beforeMinutes: 60, afterMinutes: 60, showAs: "outofoffice" },
      ],
    },
  });

  it("returns job defaults when nothing matches", () => {
    expect(bufferFor(job, "boring meeting")).toEqual({
      before: 0, after: 0, subject: "Personal: busy", showAs: "busy",
    });
  });

  it("picks the first matching rule and applies overrides", () => {
    expect(bufferFor(job, "Team Lunch")).toEqual({
      before: 5, after: 10, subject: "🥗 Lunch", showAs: "busy",
    });
  });

  it("stops at the first match (doesn't merge later rules)", () => {
    expect(bufferFor(job, "Travel: airport")).toEqual({
      before: 30, after: 30, subject: "Personal: busy", showAs: "busy",
    });
  });

  it("treats null/undefined summary as empty string", () => {
    expect(bufferFor(job, null).subject).toBe("Personal: busy");
    expect(bufferFor(job, undefined).subject).toBe("Personal: busy");
  });

  it("applies a per-rule showAs override", () => {
    expect(bufferFor(job, "Doctor visit")).toEqual({
      before: 60, after: 60, subject: "Personal: busy", showAs: "outofoffice",
    });
  });

  it("leaves showAs at job default when a matching rule doesn't set it", () => {
    expect(bufferFor(job, "Team Lunch").showAs).toBe("busy");
  });

  it("applyBuffer widens start/end by the matched buffer", () => {
    const ev = {
      uid: "u1", summary: "Team Lunch", allDay: false,
      start: new Date(2026, 5, 15, 12, 0, 0),
      end:   new Date(2026, 5, 15, 13, 0, 0),
    };
    const pushed = applyBuffer(ev, job);
    expect(pushed.start.getTime()).toBe(ev.start.getTime() - 5 * 60_000);
    expect(pushed.end.getTime()).toBe(ev.end.getTime()   + 10 * 60_000);
    expect(pushed.subject).toBe("🥗 Lunch");
    expect(pushed.showAs).toBe("busy");
    expect(pushed.bufferBefore).toBe(5);
    expect(pushed.bufferAfter).toBe(10);
    expect(pushed.summary).toBe("Team Lunch");  // original retained
  });

  it("applyBuffer carries a rule-overridden showAs onto the PushedEvent", () => {
    const ev = {
      uid: "u2", summary: "Dentist", allDay: false,
      start: new Date(2026, 5, 15, 10, 0, 0),
      end:   new Date(2026, 5, 15, 10, 30, 0),
    };
    const pushed = applyBuffer(ev, job);
    expect(pushed.showAs).toBe("outofoffice");
  });
});
