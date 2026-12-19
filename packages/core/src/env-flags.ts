/**
 * The on/off environment variables, read one way.
 *
 * The README writes them with the value `1` ("Set to `1` to …"), but a bare
 * `process.env.X ? … : …` reads any non-empty value as on, so a configuration
 * that spells "off" the way some other variable does (`M365_ALLOW_MULTI_TOOL=0`
 * in a `.env` file, a compose file or a `docker run -e` list) turned the option
 * on instead (#197). This helper decides once, for every one of them:
 *
 * - on for `1`, `true`, `on` and `yes` (any case, surrounding space ignored);
 * - off for `0`, `false`, `off` and `no`;
 * - unset or empty keeps the option's own default (off, unless a caller passes
 *   one: `M365_WORK_IQ` and `M365_REPORT_USAGE` are on unless turned off);
 * - any other value reads as that default, and a warning naming the variable is
 *   written once.
 *
 * `optionalEnvFlag` is for the variables that are a three-way override, where
 * "unset" is a value of its own (`M365_FORCE_AGENT`).
 */

import { writeSync } from "node:fs";

/** Values that turn an option on. */
const ON = new Set(["1", "true", "on", "yes"]);
/** Values that turn an option off. */
const OFF = new Set(["0", "false", "off", "no"]);

/** An environment to read from; `process.env` unless a caller passes its own. */
export type EnvLike = Record<string, string | undefined>;

/**
 * What one raw on/off value stands for, or `undefined` when it names neither
 * (unset, empty, or a value that is not one of the accepted spellings).
 */
export function parseEnvFlag(raw: string | undefined): boolean | undefined {
  const value = raw?.trim().toLowerCase();
  if (value === undefined || value === "") return undefined;
  if (ON.has(value)) return true;
  if (OFF.has(value)) return false;
  return undefined;
}

/**
 * One line on the proxy's stderr, written to the descriptor with its failure
 * ignored. When stderr is a pipe whose reader has exited, a write through
 * `process.stderr` fails with an `error` event that nothing handles: an
 * in-process proxy exits, and in the standalone server Nitro's handler for
 * uncaught exceptions writes the error to stderr, which fails again, without
 * end. `console.error` ignores the first such failure only.
 */
export function warnOnStderr(message: string): void {
  try {
    writeSync(2, `[m365-copilot-proxy] ${message}\n`);
  } catch {
    // Nothing reads stderr, or its pipe is full: the line is dropped.
  }
}

/**
 * Where a warning about an unreadable value goes: the proxy's stderr by
 * default, and the debug log too once `log.ts` has registered its sink.
 */
let warnSink: (message: string) => void = warnOnStderr;

/** Route warnings about unreadable values somewhere other than stderr. */
export function setEnvFlagWarningSink(sink: (message: string) => void): void {
  warnSink = sink;
}

/** Variables already warned about, so a turn-by-turn read warns once. */
const warned = new Set<string>();

function readEnvFlag(name: string, env: EnvLike): boolean | undefined {
  const raw = env[name];
  if (raw === undefined || raw.trim() === "") return undefined;
  const value = parseEnvFlag(raw);
  if (value === undefined && !warned.has(name)) {
    warned.add(name);
    warnSink(`${name}=${JSON.stringify(raw)} is not an on/off value (use 1/true/on/yes or 0/false/off/no); ignoring it`);
  }
  return value;
}

/**
 * An on/off variable as a boolean: `fallback` when it is unset, empty or holds
 * a value this helper doesn't read.
 */
export function envFlag(name: string, fallback = false, env: EnvLike = process.env): boolean {
  return readEnvFlag(name, env) ?? fallback;
}

/**
 * The same, kept three-way: `true`/`false` for a value that says so and
 * `undefined` when the variable is unset, empty or unreadable.
 */
export function optionalEnvFlag(name: string, env: EnvLike = process.env): boolean | undefined {
  return readEnvFlag(name, env);
}
