import type { FlagSpec, ParsedArgs } from "./args.js";
import type { ChatTarget } from "./chat.js";
import type { TaskFiles } from "./files.js";
import type { Io, OutputFormat } from "./io.js";
import type { RecordedRequest, RuntimeClient } from "./runtime.js";

export const VERSION = "0.1.0";

export interface Context {
  io: Io;
  args: ParsedArgs;
  format: OutputFormat;
  dryRun: boolean;
  /** Requests a dry run would have sent. */
  requests: RecordedRequest[];
  runtime(): RuntimeClient;
  /** A task's files in the user's OneDrive (Microsoft Graph). */
  files(): TaskFiles;
  chatTarget(): ChatTarget;
  signal: AbortSignal;
}

export interface Command {
  /** `generate`, `agent run`, … */
  name: string;
  summary: string;
  /** The positional arguments, as help shows them. */
  args: string;
  flags: FlagSpec[];
  examples: string[];
  run(ctx: Context): Promise<number | void>;
}

export const GLOBAL_FLAGS: FlagSpec[] = [
  { name: "output-format", short: "o", type: "string", choices: ["text", "json"], default: "text", placeholder: "<text|json>", description: "Plain text, or one JSON object on stdout" },
  { name: "dry-run", type: "boolean", description: "Print the requests it would send; no sign-in, no network" },
  { name: "agent-mode", type: "boolean", description: "Errors as one JSON object on stderr ({error, kind, exit_code, hints})" },
  { name: "debug", short: "d", type: "boolean", description: "Log to ~/.config/opencode-m365/debug.log (M365_DEBUG=1)" },
  { name: "help", short: "h", type: "boolean", description: "Help for the command" },
];

export const EXIT_CODE_DOC = { 0: "ok (a run that ended failed exits 0 under agent run/status: read .status)", 1: "runtime or API error", 2: "usage or validation error", 3: "sign-in error" };

function flagLine(f: FlagSpec): string {
  const names = `${f.short ? `-${f.short}, ` : "    "}--${f.name}${f.type === "boolean" ? "" : ` ${f.placeholder ?? (f.choices ? `<${f.choices.join("|")}>` : "<value>")}`}`;
  const extra = [f.type === "list" ? "repeatable" : "", f.default !== undefined && f.type !== "boolean" ? `default ${f.default}` : ""].filter(Boolean).join("; ");
  return `  ${names.padEnd(34)} ${f.description}${extra ? ` (${extra})` : ""}`;
}

export function commandHelp(cmd: Command): string {
  return [
    `${cmd.summary}`,
    "",
    `Usage: m365-copilot-api ${cmd.name}${cmd.args ? ` ${cmd.args}` : ""} [flags]`,
    "",
    "Flags:",
    ...cmd.flags.map(flagLine),
    "",
    "Global flags:",
    ...GLOBAL_FLAGS.map(flagLine),
    ...(cmd.examples.length ? ["", "Examples:", ...cmd.examples.map((e) => `  ${e}`)] : []),
    "",
  ].join("\n");
}

export function rootHelp(commands: readonly Command[]): string {
  const width = Math.max(...commands.map((c) => c.name.length)) + 2;
  return [
    "m365-copilot-api: Microsoft 365 Copilot (Chat, Cowork, Code) from the shell, for you and your coding agent.",
    "",
    "Usage: m365-copilot-api <command> [args] [flags]",
    "",
    "Commands:",
    ...commands.map((c) => `  ${c.name.padEnd(width)}${c.summary}`),
    "",
    "Global flags:",
    ...GLOBAL_FLAGS.map(flagLine),
    "      --usage                        The whole command surface as JSON",
    "      --version                      The version",
    "",
    "Exit codes: 0 ok, 1 runtime/API error, 2 usage error, 3 sign-in error.",
    "Run `m365-copilot-api <command> --help` for a command's flags and examples.",
    "",
  ].join("\n");
}

/** The command surface as JSON (`--usage`), for agents: every command, flag and exit code. */
export function usageTree(commands: readonly Command[]): Record<string, unknown> {
  const flag = (f: FlagSpec) => ({
    name: `--${f.name}`,
    ...(f.short ? { short: `-${f.short}` } : {}),
    type: f.type,
    ...(f.choices ? { choices: f.choices } : {}),
    ...(f.default !== undefined ? { default: f.default } : {}),
    description: f.description,
  });
  return {
    name: "m365-copilot-api",
    version: VERSION,
    commands: commands.map((c) => ({ name: c.name, summary: c.summary, args: c.args, flags: c.flags.map(flag), examples: c.examples })),
    global_flags: GLOBAL_FLAGS.map(flag),
    exit_codes: EXIT_CODE_DOC,
  };
}
