// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect } from "vitest";
import {
  validateReminderMinutes,
  buildReminderProps,
  validateJob,
  validateRoutine,
} from "../sync.mjs";

describe("validateReminderMinutes", () => {
  it("accepts omitted (undefined → Outlook default)", () => {
    expect(validateReminderMinutes(undefined, "x")).toBeNull();
  });

  it("accepts null (→ Outlook default)", () => {
    expect(validateReminderMinutes(null, "x")).toBeNull();
  });

  it("accepts false (→ explicitly off)", () => {
    expect(validateReminderMinutes(false, "x")).toBeNull();
  });

  it("accepts 0 (remind at start)", () => {
    expect(validateReminderMinutes(0, "x")).toBeNull();
  });

  it("accepts positive integers", () => {
    expect(validateReminderMinutes(15, "x")).toBeNull();
    expect(validateReminderMinutes(480, "x")).toBeNull();
  });

  it("rejects negatives", () => {
    expect(validateReminderMinutes(-5, "x")).toMatch(/non-negative integer/);
  });

  it("rejects non-integers", () => {
    expect(validateReminderMinutes(15.5, "x")).toMatch(/non-negative integer/);
  });

  it("rejects strings", () => {
    expect(validateReminderMinutes("15", "x")).toMatch(/non-negative integer/);
  });

  it("rejects true (boolean truthy is not a sensible duration)", () => {
    expect(validateReminderMinutes(true, "x")).toMatch(/non-negative integer/);
  });

  it("includes the path in the error", () => {
    expect(validateReminderMinutes("nope", "routines[2].reminderMinutes"))
      .toMatch(/^routines\[2\]\.reminderMinutes:/);
  });
});

describe("buildReminderProps", () => {
  it("returns empty string when omitted (lets Outlook apply its default)", () => {
    expect(buildReminderProps(undefined)).toBe("");
    expect(buildReminderProps(null)).toBe("");
  });

  it("emits has reminder:false when explicitly disabled", () => {
    expect(buildReminderProps(false)).toBe(", has reminder:false");
  });

  it("emits both flag and minutes for a numeric value", () => {
    expect(buildReminderProps(30)).toBe(", has reminder:true, reminder time:30");
  });

  it("handles 0 as 'remind at start' rather than 'no reminder'", () => {
    // Outlook treats reminder time:0 as "fires at event start" — distinct from
    // has reminder:false. The fragment reflects that distinction.
    expect(buildReminderProps(0)).toBe(", has reminder:true, reminder time:0");
  });

  it("handles 480 (4pm the day before an all-day event)", () => {
    expect(buildReminderProps(480)).toBe(", has reminder:true, reminder time:480");
  });

  it("starts with a leading comma so it can be appended inside an existing { ... }", () => {
    // Caller splices this into "with properties { ..., is private:true${frag}}"
    expect(buildReminderProps(15).startsWith(",")).toBe(true);
  });
});

describe("validateJob / validateRoutine integration", () => {
  const goodJob = () => ({
    name: "j", icsUrl: "https://example.com/cal.ics", calendarId: 1,
  });
  const goodRoutine = () => ({
    name: "r", calendarId: 1,
    schedule: { days: "weekdays", startTime: "12:00", endTime: "13:00" },
  });

  it("validateJob surfaces a reminderMinutes error", () => {
    expect(validateJob({ ...goodJob(), reminderMinutes: -1 }, 3).join("|"))
      .toMatch(/^calendars\[3\]\.reminderMinutes:/);
  });

  it("validateRoutine surfaces a reminderMinutes error", () => {
    expect(validateRoutine({ ...goodRoutine(), reminderMinutes: "soon" }, 7).join("|"))
      .toMatch(/^routines\[7\]\.reminderMinutes:/);
  });

  it("validateJob accepts false / number / undefined", () => {
    for (const v of [undefined, false, 0, 15, 480]) {
      expect(validateJob({ ...goodJob(), reminderMinutes: v }, 0)).toEqual([]);
    }
  });
});
