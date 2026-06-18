// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect, beforeEach, afterEach, vi } from "vitest";
import {
  expandRoutineInWindow,
  parseScheduleDays,
  parseHHMM,
  mondayOfWeek,
  inWindow,
} from "../sync.mjs";

// Anchor the clock to a known Monday so day-of-week assertions are stable
// regardless of when the test runs. 2026-06-15 is a Monday.
beforeEach(() => vi.useFakeTimers().setSystemTime(new Date(2026, 5, 15, 9, 0, 0)));
afterEach(() => vi.useRealTimers());

describe("parseScheduleDays", () => {
  it("expands 'weekdays' to Mon..Fri (ISO 1..5)", () => {
    expect(parseScheduleDays("weekdays")).toEqual([1, 2, 3, 4, 5]);
  });

  it("expands 'weekends' to Sat,Sun", () => {
    expect(parseScheduleDays("weekends")).toEqual([6, 7]);
  });

  it("accepts day-name strings (case-insensitive, 3-char prefix)", () => {
    expect(parseScheduleDays(["Mon", "Wednesday", "fri"])).toEqual([1, 3, 5]);
  });

  it("accepts ISO numbers 1..7", () => {
    expect(parseScheduleDays([1, 3, 7])).toEqual([1, 3, 7]);
  });

  it("deduplicates and sorts", () => {
    expect(parseScheduleDays(["mon", "mon", 3, "tue"])).toEqual([1, 2, 3]);
  });

  it("rejects unknown day names", () => {
    expect(() => parseScheduleDays(["funday"])).toThrow(/unknown day/);
  });

  it("rejects out-of-range numbers", () => {
    expect(() => parseScheduleDays([0])).toThrow(/1\.\.7/);
    expect(() => parseScheduleDays([8])).toThrow(/1\.\.7/);
  });
});

describe("parseHHMM", () => {
  it("parses HH:MM into [h, m]", () => {
    expect(parseHHMM("09:30", "test")).toEqual([9, 30]);
    expect(parseHHMM("23:59", "test")).toEqual([23, 59]);
  });

  it("rejects out-of-range values", () => {
    expect(() => parseHHMM("24:00", "test")).toThrow(/out of range/);
    expect(() => parseHHMM("12:60", "test")).toThrow(/out of range/);
  });

  it("rejects garbage input with the field name", () => {
    expect(() => parseHHMM("9am", "routines[0].startTime"))
      .toThrow(/routines\[0\].startTime.*expected "HH:MM"/);
  });
});

describe("mondayOfWeek", () => {
  it("returns the same date when given a Monday", () => {
    const mon = new Date(2026, 5, 15); // Mon
    expect(mondayOfWeek(mon).toDateString()).toBe(mon.toDateString());
  });

  it("walks back to the prior Monday from a Sunday", () => {
    const sun = new Date(2026, 5, 21);
    expect(mondayOfWeek(sun).toDateString()).toBe(new Date(2026, 5, 15).toDateString());
  });

  it("walks back from a Wednesday", () => {
    const wed = new Date(2026, 5, 17);
    expect(mondayOfWeek(wed).toDateString()).toBe(new Date(2026, 5, 15).toDateString());
  });
});

describe("inWindow", () => {
  it("returns true for now", () => {
    expect(inWindow(new Date(), 1, 1)).toBe(true);
  });

  it("returns false beyond the future bound", () => {
    const tooFar = new Date(Date.now() + 10 * 86_400_000);
    expect(inWindow(tooFar, 1, 7)).toBe(false);
  });

  it("returns false before the past bound", () => {
    const tooFar = new Date(Date.now() - 10 * 86_400_000);
    expect(inWindow(tooFar, 1, 7)).toBe(false);
  });
});

describe("expandRoutineInWindow", () => {
  // Helper: fully-defaulted cfg shape that expandRoutineInWindow expects.
  const cfg = (over = {}) => ({
    name: "lunch",
    subjectTemplate: "Lunch",
    syncWindowDaysPast: 0,
    syncWindowDaysFuture: 6,           // a 7-day window starting today
    schedule: { days: "weekdays", startTime: "12:00", endTime: "13:00" },
    ...over,
  });

  it("emits one event per matching weekday in the window", () => {
    // Mon 15th through Sun 21st → 5 weekday events (Mon..Fri).
    const evs = expandRoutineInWindow(cfg());
    expect(evs.length).toBe(5);
    expect(evs.every((e) => e.allDay === false)).toBe(true);
    expect(evs[0].start.getHours()).toBe(12);
    expect(evs[0].end.getHours()).toBe(13);
  });

  it("uses synthetic uid prefixed with routine::<name>::YYYY-MM-DD", () => {
    const evs = expandRoutineInWindow(cfg());
    expect(evs[0].uid).toBe("routine::lunch::2026-06-15");
    expect(evs[4].uid).toBe("routine::lunch::2026-06-19");
  });

  it("uses subjectTemplate as the event summary", () => {
    const evs = expandRoutineInWindow(cfg({ subjectTemplate: "🥗 Lunch block" }));
    expect(evs[0].summary).toBe("🥗 Lunch block");
  });

  it("supports allDay routines (no start/end times)", () => {
    const evs = expandRoutineInWindow(cfg({
      schedule: { days: ["mon"], allDay: true },
    }));
    expect(evs.length).toBe(1);
    expect(evs[0].allDay).toBe(true);
    expect(evs[0].start.getHours()).toBe(0);
    // End should be midnight the next day.
    expect(evs[0].end.getDate() - evs[0].start.getDate()).toBe(1);
  });

  it("honours intervalWeeks with anchorDate (off-week → no events)", () => {
    // anchorDate is 2026-06-08 (Mon, prior week). intervalWeeks: 2 means
    // every other week from that Monday. In the Mon 15th -> Sun 21st window
    // (one week after anchor), the week is OFF → no events.
    const evs = expandRoutineInWindow(cfg({
      schedule: {
        days: "weekdays", startTime: "12:00", endTime: "13:00",
        intervalWeeks: 2, anchorDate: "2026-06-08",
      },
    }));
    expect(evs.length).toBe(0);
  });

  it("honours intervalWeeks when the current week is ON", () => {
    // anchorDate = current Monday → week is ON → 5 events.
    const evs = expandRoutineInWindow(cfg({
      schedule: {
        days: "weekdays", startTime: "12:00", endTime: "13:00",
        intervalWeeks: 2, anchorDate: "2026-06-15",
      },
    }));
    expect(evs.length).toBe(5);
  });

  it("throws when endTime <= startTime", () => {
    expect(() => expandRoutineInWindow(cfg({
      schedule: { days: "mon", startTime: "13:00", endTime: "12:00" },
    }))).toThrow(/endTime must be after startTime/);
  });
});
