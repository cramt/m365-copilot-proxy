import { parseArgs } from "./args.js";
import type { ChatTarget } from "./chat.js";
import { agentDeleteCommand, agentDownloadCommand, agentFilesCommand, agentListCommand, agentRunCommand, agentStatusCommand } from "./commands-agent.js";
import { analyzeCommand, generateCommand, imageCommand } from "./commands-chat.js";
import { installSkillCommand, modelsCommand, versionCommand, whoamiCommand } from "./commands-misc.js";
import { reviewCommand } from "./commands-review.js";
import { CliError, asCliError, usageError } from "./errors.js";
import { TaskFiles } from "./files.js";
import { jsonLine, processIo, renderError, type Io, type OutputFormat } from "./io.js";
import { GLOBAL_FLAGS, VERSION, commandHelp, rootHelp, usageTree, type Command, type Context } from "./registry.js";
import { RuntimeClient, type RecordedRequest } from "./runtime.js";
import { distance } from "./args.js";

export const COMMANDS: readonly Command[] = [
  generateCommand,
  analyzeCommand,
  reviewCommand,
  imageCommand,
  agentRunCommand,
  agentStatusCommand,
  agentListCommand,
  agentFilesCommand,
  agentDownloadCommand,
  agentDeleteCommand,
  modelsCommand,
  whoamiCommand,
  installSkillCommand,
  versionCommand,
];

export interface MainOptions {
  /** For tests: the runtime client a command gets. */
  runtime?: (dryRun: RecordedRequest[] | undefined) => RuntimeClient;
  files?: () => TaskFiles;
  chatTarget?: ChatTarget;
  signal?: AbortSignal;
}

/** The command `argv` names (`agent run` takes two words) and the rest of argv. */
export function findCommand(argv: readonly string[]): { command: Command | null; rest: string[] } {
  const valueFlags = new Set(GLOBAL_FLAGS.filter((f) => f.type !== "boolean").flatMap((f) => [`--${f.name}`, ...(f.short ? [`-${f.short}`] : [])]));
  const positions: number[] = [];
  for (let i = 0; i < argv.length && positions.length < 2; i++) {
    if (valueFlags.has(argv[i])) i++;
    else if (!argv[i].startsWith("-")) positions.push(i);
  }
  for (const n of [2, 1]) {
    if (positions.length < n) continue;
    const name = positions.slice(0, n).map((i) => argv[i]).join(" ");
    const command = COMMANDS.find((c) => c.name === name);
    if (!command) continue;
    // The command's words come out of argv wherever they sit (global flags may come first).
    const taken = new Set(positions.slice(0, n));
    return { command, rest: argv.filter((_, i) => !taken.has(i)) };
  }
  return { command: null, rest: [...argv] };
}

/** Run the CLI; resolves to the exit code. */
export async function main(argv: readonly string[], io: Io = processIo(), options: MainOptions = {}): Promise<number> {
  const structuredErrors = argv.includes("--agent-mode") || argv.some((a, i) => (a === "-o" || a === "--output-format") && argv[i + 1] === "json") || argv.includes("--output-format=json") || argv.includes("-ojson");
  try {
    if (argv.length === 0 || (argv.length === 1 && (argv[0] === "--help" || argv[0] === "-h" || argv[0] === "help"))) {
      io.stdout(rootHelp(COMMANDS));
      return 0;
    }
    if (argv[0] === "--version" || argv[0] === "-v") {
      io.stdout(`m365-copilot-api ${VERSION}\n`);
      return 0;
    }
    if (argv[0] === "--usage") {
      io.stdout(jsonLine(usageTree(COMMANDS)));
      return 0;
    }
    const { command, rest } = findCommand(argv);
    if (!command) {
      const word = argv.find((a) => !a.startsWith("-")) ?? argv[0];
      if (word === "agent") {
        if (argv.includes("--help") || argv.includes("-h")) {
          io.stdout(rootHelp(COMMANDS.filter((c) => c.name.startsWith("agent "))));
          return 0;
        }
        throw usageError("agent needs a subcommand: run, status, list, files, download or delete", "Run `m365-copilot-api agent run --help`.");
      }
      const near = COMMANDS.map((c) => ({ c, d: distance(word, c.name) })).sort((a, b) => a.d - b.d)[0];
      throw usageError(`unknown command "${word}"`, ...(near && near.d <= 2 ? [`Did you mean \`${near.c.name}\`?`] : []), "Run `m365-copilot-api --help` for the commands.");
    }
    if (rest.includes("--help") || rest.includes("-h")) {
      io.stdout(commandHelp(command));
      return 0;
    }
    if (rest.includes("--usage")) {
      io.stdout(jsonLine((usageTree([command]).commands as unknown[])[0]));
      return 0;
    }
    const args = parseArgs(rest, [...command.flags, ...GLOBAL_FLAGS]);
    const format = args.flags["output-format"] as OutputFormat;
    const dryRun = args.flags["dry-run"] === true;
    if (args.flags.debug === true) io.env.M365_DEBUG = "1";
    const requests: RecordedRequest[] = [];
    let runtime: RuntimeClient | null = null;
    let files: TaskFiles | null = null;
    const ac = new AbortController();
    const onSignal = () => ac.abort();
    options.signal?.addEventListener("abort", onSignal, { once: true });
    const ctx: Context = {
      io,
      args,
      format,
      dryRun,
      requests,
      runtime: () => (runtime ??= options.runtime ? options.runtime(dryRun ? requests : undefined) : new RuntimeClient({ dryRun: dryRun ? requests : undefined })),
      files: () => (files ??= options.files ? options.files() : new TaskFiles()),
      chatTarget: () => {
        if (options.chatTarget) return options.chatTarget;
        const proxyUrl = (args.flags.proxy as string | undefined) ?? io.env.M365_COPILOT_API_PROXY;
        return { proxyUrl: proxyUrl?.trim() || undefined, apiKey: io.env.M365_PROXY_KEY || io.env.M365_COPILOT_API_PROXY_KEY || undefined };
      },
      signal: ac.signal,
    };
    try {
      return (await command.run(ctx)) ?? 0;
    } finally {
      options.signal?.removeEventListener("abort", onSignal);
    }
  } catch (err) {
    const error = asCliError(err);
    io.stderr(renderError(error, structuredErrors));
    return error.exitCode;
  }
}

export { CliError };
