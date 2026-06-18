// SPDX-License-Identifier: GPL-3.0-or-later
// Shared helpers used by sync.mjs, cleanup.mjs, diagnose.mjs.
//
// Kept tiny on purpose: just enough to make CLI flags and config/state-path
// resolution consistent across the three scripts so cleanup/diagnose can't
// silently operate on the wrong state.db when --config is in play.

import { existsSync, readFileSync } from "node:fs";
import { dirname, isAbsolute, resolve } from "node:path";
import { homedir } from "node:os";
import YAML from "yaml";

/**
 * Pull `--config <path>` / `--config=<path>` / `-c <path>` / `-c<path>` out
 * of argv. Every other arg falls into `flags` so callers can do existing
 * `flags.has("--dry-run")`-style checks.
 * @param {string[]} argv  Usually `process.argv.slice(2)`.
 * @returns {{flags: Set<string>, configPath: string|null}}
 */
export function parseSharedArgs(argv) {
  const flags = new Set();
  let configPath = null;
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--config" || a === "-c") {
      configPath = argv[++i];
      if (configPath == null) throw new Error(`${a} requires a path argument`);
      continue;
    }
    if (a.startsWith("--config=")) { configPath = a.slice("--config=".length); continue; }
    if (a.startsWith("-c") && a.length > 2) { configPath = a.slice(2); continue; }
    flags.add(a);
  }
  return { flags, configPath };
}

/**
 * Resolve which YAML file to load. Relative `--config` paths resolve against
 * CWD (since the user typed them there); no flag means `<scriptDir>/config.yaml`.
 * @param {string|null} cliPath
 * @param {string} scriptDir
 * @returns {string} Absolute path.
 */
export function resolveConfigPath(cliPath, scriptDir) {
  if (cliPath) return resolve(expandTilde(cliPath));
  return resolve(scriptDir, "config.yaml");
}

/**
 * Read and parse the YAML at `absPath`. Returns null if the file is missing
 * (so the caller can print a useful "create me" message).
 * @param {string} absPath
 * @returns {Object|null}
 */
export function loadConfigFile(absPath) {
  if (!existsSync(absPath)) return null;
  return YAML.parse(readFileSync(absPath, "utf8")) ?? {};
}

/**
 * Decide where state.db lives. Precedence:
 *   1. `config.statePath` (absolute, or relative to the config file's dir)
 *   2. `<scriptDir>/state.db` (legacy default — preserves existing installs)
 * Leading `~/` is expanded to $HOME for convenience.
 * @param {Object|null} config           Parsed YAML (may be null).
 * @param {string} configFilePath        Absolute path of the config that was loaded.
 * @param {string} scriptDir             dirname of the importing script.
 * @returns {string} Absolute path.
 */
export function resolveStatePath(config, configFilePath, scriptDir) {
  const raw = config?.statePath;
  if (typeof raw === "string" && raw.length > 0) {
    const expanded = expandTilde(raw);
    return isAbsolute(expanded) ? expanded : resolve(dirname(configFilePath), expanded);
  }
  return resolve(scriptDir, "state.db");
}

/**
 * Validate the top-level `statePath` field. Returns an error string or null.
 * Doesn't check the path *exists* — sync.mjs creates it on first run.
 * @param {*} value
 * @returns {string|null}
 */
export function validateStatePath(value) {
  if (value == null) return null;
  if (typeof value !== "string" || value.length === 0) {
    return `statePath: must be a non-empty string when set`;
  }
  return null;
}

function expandTilde(p) {
  if (p === "~") return homedir();
  if (p.startsWith("~/")) return homedir() + p.slice(1);
  return p;
}
