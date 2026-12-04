import { usageError } from "./errors.js";

// A small argv parser driven by each command's flag list, so `--help` and
// `--usage` describe exactly what's parsed. `--name value`, `--name=value`,
// `-n value`, booleans as `--name`, `--name=false` or `--no-name`, repeatable
// lists, and `--` to end the flags.

export type FlagType = "string" | "boolean" | "number" | "list";
export type FlagValue = string | boolean | number | string[];

export interface FlagSpec {
  name: string;
  short?: string;
  type: FlagType;
  description: string;
  default?: string | boolean | number;
  choices?: readonly string[];
  /** The value's name in help, e.g. `<path>`. */
  placeholder?: string;
}

export interface ParsedArgs {
  positionals: string[];
  flags: Record<string, FlagValue>;
  /** Flags given on the command line (not defaults). */
  given: Set<string>;
}

export function parseArgs(argv: readonly string[], specs: readonly FlagSpec[]): ParsedArgs {
  const byName = new Map(specs.map((s) => [s.name, s]));
  const byShort = new Map(specs.filter((s) => s.short).map((s) => [s.short as string, s]));
  const flags: Record<string, FlagValue> = {};
  const given = new Set<string>();
  const positionals: string[] = [];
  for (const s of specs) {
    if (s.default !== undefined) flags[s.name] = s.default;
    else if (s.type === "list") flags[s.name] = [];
  }

  const set = (spec: FlagSpec, raw: string | undefined, shown: string): void => {
    given.add(spec.name);
    if (spec.type === "boolean") {
      if (raw === undefined || raw === "true" || raw === "1") flags[spec.name] = true;
      else if (raw === "false" || raw === "0") flags[spec.name] = false;
      else throw usageError(`${shown} takes no value, or true/false (got "${raw}")`);
      return;
    }
    if (raw === undefined) throw usageError(`${shown} needs a value${spec.placeholder ? ` ${spec.placeholder}` : ""}`);
    if (spec.choices && !spec.choices.includes(raw)) {
      throw usageError(`${shown} must be one of ${spec.choices.join(", ")} (got "${raw}")`);
    }
    if (spec.type === "number") {
      const n = Number(raw);
      if (!Number.isFinite(n)) throw usageError(`${shown} needs a number (got "${raw}")`);
      flags[spec.name] = n;
    } else if (spec.type === "list") {
      flags[spec.name] = [...((flags[spec.name] as string[] | undefined) ?? []), raw];
    } else {
      flags[spec.name] = raw;
    }
  };

  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === "--") {
      positionals.push(...argv.slice(i + 1));
      break;
    }
    if (arg.startsWith("--")) {
      const eq = arg.indexOf("=");
      let name = eq < 0 ? arg.slice(2) : arg.slice(2, eq);
      let value: string | undefined = eq < 0 ? undefined : arg.slice(eq + 1);
      let spec = byName.get(name);
      if (!spec && name.startsWith("no-") && byName.get(name.slice(3))?.type === "boolean" && value === undefined) {
        spec = byName.get(name.slice(3));
        name = name.slice(3);
        value = "false";
      }
      if (!spec) throw unknownFlag(`--${name}`, specs);
      if (spec.type !== "boolean" && value === undefined) value = takeValue(argv, ++i, `--${name}`);
      set(spec, value, `--${name}`);
      continue;
    }
    if (arg.startsWith("-") && arg.length > 1 && !/^-\d/.test(arg)) {
      const letter = arg[1];
      const spec = byShort.get(letter);
      if (!spec) throw unknownFlag(arg, specs);
      let value: string | undefined = arg.length > 2 ? arg.slice(arg[2] === "=" ? 3 : 2) : undefined;
      if (spec.type !== "boolean" && value === undefined) value = takeValue(argv, ++i, `-${letter}`);
      set(spec, value, `-${letter}`);
      continue;
    }
    positionals.push(arg);
  }
  return { positionals, flags, given };
}

function takeValue(argv: readonly string[], i: number, shown: string): string {
  if (i >= argv.length) throw usageError(`${shown} needs a value`);
  return argv[i];
}

function unknownFlag(shown: string, specs: readonly FlagSpec[]) {
  const name = shown.replace(/^-+/, "");
  const best = specs
    .map((s) => ({ s, d: distance(name, s.name) }))
    .sort((a, b) => a.d - b.d)[0];
  const hints = best && best.d <= 2 ? [`Did you mean --${best.s.name}?`] : [];
  return usageError(`unknown flag ${shown}`, ...hints);
}

/** Levenshtein distance, for "did you mean". */
export function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0];
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const cur = row[j];
      row[j] = Math.min(row[j] + 1, row[j - 1] + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = cur;
    }
  }
  return row[b.length];
}
