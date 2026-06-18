// SPDX-License-Identifier: GPL-3.0-or-later
import { describe, it, expect } from "vitest";
import os from "node:os";
import {
  parseSharedArgs,
  resolveConfigPath,
  resolveStatePath,
  validateStatePath,
} from "../lib.mjs";

describe("parseSharedArgs", () => {
  it("returns empty flags + null configPath for an empty argv", () => {
    const { flags, configPath } = parseSharedArgs([]);
    expect(flags.size).toBe(0);
    expect(configPath).toBeNull();
  });

  it("passes unknown args through as flags", () => {
    const { flags } = parseSharedArgs(["--dry-run", "--verbose", "--no-table"]);
    expect(flags.has("--dry-run")).toBe(true);
    expect(flags.has("--verbose")).toBe(true);
    expect(flags.has("--no-table")).toBe(true);
  });

  it.each([
    [["--config", "/x/y.yaml"], "/x/y.yaml"],
    [["--config=/x/y.yaml"],    "/x/y.yaml"],
    [["-c", "/x/y.yaml"],       "/x/y.yaml"],
    [["-c/x/y.yaml"],           "/x/y.yaml"],
  ])("accepts %j as --config", (argv, expected) => {
    expect(parseSharedArgs(argv).configPath).toBe(expected);
  });

  it("throws when --config has no value", () => {
    expect(() => parseSharedArgs(["--config"])).toThrow(/--config requires a path/);
    expect(() => parseSharedArgs(["-c"])).toThrow(/-c requires a path/);
  });

  it("leaves order-independent: flag before and after --config both work", () => {
    const a = parseSharedArgs(["--dry-run", "--config", "/x.yaml"]);
    const b = parseSharedArgs(["--config", "/x.yaml", "--dry-run"]);
    expect(a.configPath).toBe("/x.yaml");
    expect(b.configPath).toBe("/x.yaml");
    expect(a.flags.has("--dry-run")).toBe(true);
    expect(b.flags.has("--dry-run")).toBe(true);
  });
});

describe("resolveConfigPath", () => {
  it("falls back to <scriptDir>/config.yaml when no --config", () => {
    expect(resolveConfigPath(null, "/opt/sync")).toBe("/opt/sync/config.yaml");
  });

  it("resolves a relative --config path against CWD", () => {
    expect(resolveConfigPath("foo.yaml", "/opt/sync")).toBe(`${process.cwd()}/foo.yaml`);
  });

  it("preserves absolute --config paths verbatim", () => {
    expect(resolveConfigPath("/tmp/x.yaml", "/opt/sync")).toBe("/tmp/x.yaml");
  });

  it("expands ~/ in --config", () => {
    expect(resolveConfigPath("~/configs/x.yaml", "/opt/sync"))
      .toBe(`${os.homedir()}/configs/x.yaml`);
  });
});

describe("resolveStatePath", () => {
  it("falls back to <scriptDir>/state.db when config has no statePath", () => {
    expect(resolveStatePath({}, "/cfg/work.yaml", "/scripts"))
      .toBe("/scripts/state.db");
  });

  it("falls back when config is null", () => {
    expect(resolveStatePath(null, "/cfg/work.yaml", "/scripts"))
      .toBe("/scripts/state.db");
  });

  it("ignores empty-string statePath (treats as unset)", () => {
    expect(resolveStatePath({ statePath: "" }, "/cfg/work.yaml", "/scripts"))
      .toBe("/scripts/state.db");
  });

  it("resolves relative statePath against the config dir, not CWD", () => {
    expect(resolveStatePath({ statePath: "state-work.db" }, "/cfg/work.yaml", "/scripts"))
      .toBe("/cfg/state-work.db");
  });

  it("preserves an absolute statePath verbatim", () => {
    expect(resolveStatePath({ statePath: "/var/lib/sync.db" }, "/cfg/x.yaml", "/scripts"))
      .toBe("/var/lib/sync.db");
  });

  it("expands ~/ against $HOME", () => {
    expect(resolveStatePath({ statePath: "~/state.db" }, "/cfg/x.yaml", "/scripts"))
      .toBe(`${os.homedir()}/state.db`);
  });
});

describe("validateStatePath", () => {
  it("accepts null/undefined", () => {
    expect(validateStatePath(undefined)).toBeNull();
    expect(validateStatePath(null)).toBeNull();
  });

  it("accepts a non-empty string", () => {
    expect(validateStatePath("state.db")).toBeNull();
  });

  it.each([[123], [""], [["state.db"]], [{}], [true]])("rejects %p", (v) => {
    expect(validateStatePath(v)).toMatch(/non-empty string/);
  });
});
