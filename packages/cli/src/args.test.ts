import { describe, expect, it } from "vitest";
import { parseArgs, type FlagSpec } from "./args.js";
import { CliError } from "./errors.js";

const SPECS: FlagSpec[] = [
  { name: "model", short: "m", type: "string", description: "" },
  { name: "input", short: "i", type: "list", description: "" },
  { name: "background", type: "boolean", description: "" },
  { name: "effort", type: "string", choices: ["low", "high"], description: "" },
  { name: "timeout", type: "number", default: 30, description: "" },
];

describe("parseArgs", () => {
  it("reads long, short and = forms, repeated lists, and keeps the rest as positionals", () => {
    const p = parseArgs(["do", "-m", "opus-5.5", "--input=a.pdf", "-ib.png", "this", "--timeout", "5", "--background"], SPECS);
    expect(p.positionals).toEqual(["do", "this"]);
    expect(p.flags).toMatchObject({ model: "opus-5.5", input: ["a.pdf", "b.png"], timeout: 5, background: true });
    expect([...p.given].sort()).toEqual(["background", "input", "model", "timeout"]);
  });

  it("keeps defaults for flags not given, and --no-<flag> turns a boolean off", () => {
    const p = parseArgs(["--no-background"], SPECS);
    expect(p.flags).toMatchObject({ timeout: 30, background: false, input: [] });
  });

  it("treats everything after -- as positionals, even flag-like words", () => {
    expect(parseArgs(["--", "-m", "--x"], SPECS).positionals).toEqual(["-m", "--x"]);
  });

  it("refuses an unknown flag with a suggestion, a bad choice and a missing value as usage errors", () => {
    const unknown = (() => { try { parseArgs(["--modle", "x"], SPECS); } catch (e) { return e; } })() as CliError;
    expect(unknown).toBeInstanceOf(CliError);
    expect(unknown.exitCode).toBe(2);
    expect(unknown.details.hints).toEqual(["Did you mean --model?"]);
    expect(() => parseArgs(["--effort", "max"], SPECS)).toThrow(/one of low, high/);
    expect(() => parseArgs(["--model"], SPECS)).toThrow(/needs a value/);
    expect(() => parseArgs(["--timeout", "soon"], SPECS)).toThrow(/needs a number/);
  });
});
