// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect } from "vitest";
import { compileMatch } from "../sync.mjs";

describe("compileMatch", () => {
  it("compiles a plain pattern with no flags", () => {
    const re = compileMatch("foo");
    expect(re.flags).toBe("");
    expect(re.test("foo bar")).toBe(true);
    expect(re.test("FOO BAR")).toBe(false);
  });

  it("honours explicit flags", () => {
    const re = compileMatch("foo", "i");
    expect(re.flags).toContain("i");
    expect(re.test("FOO")).toBe(true);
  });

  it("promotes a leading (?i) inline flag to RegExp flags", () => {
    const re = compileMatch("(?i)rent due");
    expect(re.flags).toContain("i");
    expect(re.test("Luka Rent Due")).toBe(true);
    expect(re.source).toBe("rent due");
  });

  it("promotes multi-char inline flags like (?im)", () => {
    const re = compileMatch("(?im)^pay");
    expect(re.flags).toContain("i");
    expect(re.flags).toContain("m");
  });

  it("does not duplicate flags already in explicitFlags", () => {
    const re = compileMatch("(?i)foo", "i");
    expect(re.flags.match(/i/g)?.length ?? 0).toBe(1);
  });

  it("merges inline + explicit flags", () => {
    const re = compileMatch("(?i)foo", "m");
    expect(re.flags).toContain("i");
    expect(re.flags).toContain("m");
  });

  it("throws on invalid regex", () => {
    expect(() => compileMatch("(unclosed")).toThrow();
  });
});
