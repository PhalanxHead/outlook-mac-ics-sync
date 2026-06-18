// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect } from "vitest";
import { escapeAS } from "../sync.mjs";

describe("escapeAS", () => {
  it("returns an empty string for null/undefined", () => {
    expect(escapeAS(null)).toBe("");
    expect(escapeAS(undefined)).toBe("");
  });

  it("escapes backslashes before quotes (order matters)", () => {
    // A single literal backslash must become \\ — and the quote escape must
    // not turn that into \\\" by accident.
    expect(escapeAS('a\\b')).toBe('a\\\\b');
  });

  it("escapes double quotes", () => {
    expect(escapeAS('say "hi"')).toBe('say \\"hi\\"');
  });

  it("coerces non-strings via String()", () => {
    expect(escapeAS(42)).toBe("42");
    expect(escapeAS(true)).toBe("true");
  });

  it("round-trips safe characters unchanged", () => {
    expect(escapeAS("Lunch — 12:00 (room A)")).toBe("Lunch — 12:00 (room A)");
  });
});
