// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect } from "vitest";
import { validateJob, validateRoutine, applyDefaults } from "../sync.mjs";

const goodJob = () => ({
  name: "my-cal",
  icsUrl: "https://example.com/cal.ics",
  calendarId: 42,
});

describe("validateJob", () => {
  it("accepts a minimal well-formed job", () => {
    expect(validateJob(goodJob(), 0)).toEqual([]);
  });

  it("rejects a missing name", () => {
    const j = goodJob(); delete j.name;
    expect(validateJob(j, 0).join("|")).toMatch(/name is required/);
  });

  it("rejects names with disallowed characters", () => {
    expect(validateJob({ ...goodJob(), name: "has spaces" }, 0).join("|"))
      .toMatch(/must match \[a-zA-Z0-9_-\]/);
  });

  it("rejects the placeholder icsUrl from the example config", () => {
    expect(validateJob({ ...goodJob(), icsUrl: "https://your-fastmail-ics/x" }, 0).join("|"))
      .toMatch(/icsUrl is not set/);
  });

  it("rejects when neither calendarId nor calendarName is set", () => {
    const j = goodJob(); delete j.calendarId;
    expect(validateJob(j, 0).join("|")).toMatch(/calendarId.*or calendarName/);
  });

  describe("filter.skipSummariesMatching", () => {
    it("accepts a list of valid regex strings", () => {
      const j = { ...goodJob(), filter: { skipSummariesMatching: ["(?i)pay day", "rent"] } };
      expect(validateJob(j, 0)).toEqual([]);
    });

    it("rejects a non-array value", () => {
      const j = { ...goodJob(), filter: { skipSummariesMatching: "pay day" } };
      expect(validateJob(j, 0).join("|")).toMatch(/must be a list of regex strings/);
    });

    it("rejects an empty-string entry", () => {
      const j = { ...goodJob(), filter: { skipSummariesMatching: [""] } };
      expect(validateJob(j, 0).join("|")).toMatch(/must be a non-empty string/);
    });

    it("rejects a non-string entry with the array index in the path", () => {
      const j = { ...goodJob(), filter: { skipSummariesMatching: ["ok", 123] } };
      expect(validateJob(j, 0).join("|"))
        .toMatch(/skipSummariesMatching\[1\].*must be a non-empty string/);
    });

    it("rejects an entry that fails to compile as a regex", () => {
      const j = { ...goodJob(), filter: { skipSummariesMatching: ["(unclosed"] } };
      expect(validateJob(j, 0).join("|"))
        .toMatch(/skipSummariesMatching\[0\]: invalid regex/);
    });
  });

  describe("filter.workHours", () => {
    it("rejects end <= start", () => {
      const j = { ...goodJob(), filter: { workHours: { start: "17:00", end: "09:00" } } };
      expect(validateJob(j, 0).join("|")).toMatch(/end .* must be after start/);
    });

    it("rejects malformed HH:MM", () => {
      const j = { ...goodJob(), filter: { workHours: { start: "9am", end: "5pm" } } };
      expect(validateJob(j, 0).join("|")).toMatch(/expected "HH:MM"/);
    });

    it("accepts a well-formed range", () => {
      const j = { ...goodJob(), filter: { workHours: { start: "09:00", end: "17:00" } } };
      expect(validateJob(j, 0)).toEqual([]);
    });
  });
});

describe("validateRoutine", () => {
  const goodRoutine = () => ({
    name: "lunch",
    calendarId: 42,
    schedule: { days: "weekdays", startTime: "12:00", endTime: "13:00" },
  });

  it("accepts a minimal well-formed routine", () => {
    expect(validateRoutine(goodRoutine(), 0)).toEqual([]);
  });

  it("rejects start/end time when allDay is true", () => {
    const r = { ...goodRoutine(), schedule: { days: "mon", allDay: true, startTime: "09:00" } };
    expect(validateRoutine(r, 0).join("|")).toMatch(/do not set startTime\/endTime/);
  });

  it("requires anchorDate when intervalWeeks > 1", () => {
    const r = goodRoutine();
    r.schedule.intervalWeeks = 2;
    expect(validateRoutine(r, 0).join("|")).toMatch(/anchorDate.*required/);
  });

  it("rejects malformed anchorDate", () => {
    const r = goodRoutine();
    r.schedule.intervalWeeks = 2;
    r.schedule.anchorDate = "Jan 6, 2026";
    expect(validateRoutine(r, 0).join("|")).toMatch(/expected "YYYY-MM-DD"/);
  });

  it("rejects intervalWeeks that isn't a positive integer", () => {
    const r = goodRoutine(); r.schedule.intervalWeeks = 0;
    expect(validateRoutine(r, 0).join("|")).toMatch(/positive integer/);
  });
});

describe("applyDefaults", () => {
  it("fills in every option with documented defaults", () => {
    const out = applyDefaults({ name: "x", icsUrl: "https://x", calendarId: 1 });
    expect(out.showAs).toBe("busy");
    expect(out.private).toBe(true);
    expect(out.respectUserEdits).toBe(true);
    expect(out.syncWindowDaysPast).toBe(1);
    expect(out.syncWindowDaysFuture).toBe(60);
    expect(out.marker).toBe("[ics-sync]");
    expect(out.subjectTemplate).toBe("Personal: busy");
    expect(out.buffer).toEqual({ defaultBeforeMinutes: 0, defaultAfterMinutes: 0, rules: [] });
    expect(out.filter).toBeNull();
    expect(out.schedule).toBeNull();
  });

  it("does not mutate its input", () => {
    const input = { name: "x", icsUrl: "https://x", calendarId: 1 };
    const before = JSON.stringify(input);
    applyDefaults(input);
    expect(JSON.stringify(input)).toBe(before);
  });

  it("preserves explicit values over defaults", () => {
    const out = applyDefaults({
      name: "x", icsUrl: "https://x", calendarId: 1,
      showAs: "tentative", private: false, respectUserEdits: false,
      syncWindowDaysFuture: 7, marker: "[my-marker]",
    });
    expect(out.showAs).toBe("tentative");
    expect(out.private).toBe(false);
    expect(out.respectUserEdits).toBe(false);
    expect(out.syncWindowDaysFuture).toBe(7);
    expect(out.marker).toBe("[my-marker]");
  });
});
