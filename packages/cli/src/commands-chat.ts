import { writeFileSync } from "node:fs";
import { extname, resolve } from "node:path";
import type { FlagSpec } from "./args.js";
import { chatBody, chatComplete, chatUrl, generateImage, type ChatMessage } from "./chat.js";
import { CliError, usageError } from "./errors.js";
import { chatParts, promptFrom, readInputs } from "./inputs.js";
import { jsonLine } from "./io.js";
import { CHAT_DEFAULT_MODEL, EFFORTS, type Effort } from "./models.js";
import type { Command, Context } from "./registry.js";
import { reportRun, runOnRuntime } from "./run-task.js";
import type { RuntimeMode } from "./runtime.js";

type Backend = "chat" | RuntimeMode;

export const PROXY_FLAG: FlagSpec = { name: "proxy", type: "string", placeholder: "<url>", description: "Send Chat turns through a running proxy (e.g. http://127.0.0.1:4143/v1) instead of in process; env M365_COPILOT_API_PROXY" };

const RUNTIME_FLAGS: FlagSpec[] = [
  { name: "effort", type: "string", choices: EFFORTS, placeholder: "<level>", description: "Reasoning effort on cowork/code: low, medium, high (default), xhigh, max" },
  { name: "fast", type: "boolean", description: "The Fast variant of the default runtime model: same model, faster, twice the credits" },
  { name: "timeout", type: "number", default: 30, placeholder: "<minutes>", description: "How long to wait for a runtime run" },
];

function generateFlags(defaultBackend: Backend): FlagSpec[] {
  return [
    { name: "model", short: "m", type: "string", placeholder: "<id>", description: `Model: ${CHAT_DEFAULT_MODEL} on chat; on cowork/code the runtime's strongest (Fable when listed, else Opus 5.5)` },
    { name: "backend", short: "b", type: "string", choices: ["chat", "cowork", "code"], default: defaultBackend, placeholder: "<chat|cowork|code>", description: "Where it runs (cowork and code spend Copilot credits)" },
    { name: "input", short: "i", type: "list", placeholder: "<path>", description: "Attach a file: images, PDF, DOCX, XLSX, PPTX, text" },
    { name: "system", type: "string", placeholder: "<text>", description: "Instructions that come before the prompt" },
    { name: "stdin", type: "boolean", description: "Read the prompt (or the rest of it) from stdin" },
    { name: "keep", type: "boolean", description: "Keep the cowork/code task (it's deleted when done otherwise)" },
    ...RUNTIME_FLAGS,
    PROXY_FLAG,
  ];
}

/** The backend: --backend, or the one a model ID names in parentheses (`claude-opus-5.5(cowork)`). */
export function backendOf(ctx: Context, fallback: Backend): Backend {
  const model = String(ctx.args.flags.model ?? "");
  const named = /\((chat|cowork|code)\)/i.exec(model)?.[1]?.toLowerCase() as Backend | undefined;
  const flag = ctx.args.given.has("backend") ? (ctx.args.flags.backend as Backend) : undefined;
  if (named && flag && named !== flag) throw usageError(`-m ${model} names ${named}, but --backend says ${flag}`);
  return flag ?? named ?? fallback;
}

function chatModel(model: string | undefined): string {
  return (model?.trim() || CHAT_DEFAULT_MODEL).replace(/\(chat\).*$/i, "");
}

function dryRunReport(ctx: Context): void {
  const { io } = ctx;
  if (ctx.format === "json") {
    io.stdout(jsonLine({ dry_run: true, requests: ctx.requests }));
    return;
  }
  for (const r of ctx.requests) {
    io.stderr(`[DRY-RUN] ${r.method} ${r.url}\n`);
    if (r.body !== undefined) io.stderr(`${JSON.stringify(r.body, null, 2)}\n`);
  }
  io.stderr("[DRY-RUN] nothing was sent.\n");
}

async function askChat(ctx: Context, prompt: string, files: ReturnType<typeof readInputs>, model: string, system?: string): Promise<number> {
  const { io } = ctx;
  const content = files.length ? [{ type: "text" as const, text: prompt }, ...chatParts(files)] : prompt;
  const messages: ChatMessage[] = [...(system ? [{ role: "system" as const, content: system }] : []), { role: "user", content }];
  const target = ctx.chatTarget();
  if (ctx.dryRun) {
    const body = chatBody({ model, messages });
    const shown = { ...body, messages: messages.map((m) => ({ ...m, content: typeof m.content === "string" ? m.content : m.content.map((p) => (p.type === "text" ? p : { type: p.type, bytes: "<base64>" })) })) };
    ctx.requests.push({ method: "POST", url: chatUrl(target), headers: { "content-type": "application/json" }, body: shown });
    dryRunReport(ctx);
    return 0;
  }
  const streaming = ctx.format === "text";
  const result = await chatComplete({ model, messages, signal: ctx.signal, onText: streaming ? (t) => io.stdout(t) : undefined }, target);
  if (!result.text.trim()) throw new CliError("api", `${model} answered with no text`, { hints: ["Try again, or another model with -m."] });
  if (streaming) {
    if (!result.text.endsWith("\n")) io.stdout("\n");
  } else {
    io.stdout(jsonLine({ backend: "chat", model: result.model, text: result.text, finish_reason: result.finishReason, usage: result.usage }));
  }
  return 0;
}

async function generateLike(ctx: Context, defaultBackend: Backend, requireInput: boolean): Promise<number> {
  const { io, args } = ctx;
  const prompt = await promptFrom(args.positionals, args.flags.stdin === true, io.readStdin);
  const files = readInputs(args.flags.input as string[], io.cwd);
  if (requireInput && files.length === 0) throw usageError("analyze needs at least one -i <file>");
  if (!prompt && files.length === 0) throw usageError("no prompt: give it as an argument, or pipe it with --stdin");
  const question = prompt || "Describe the attached file(s).";
  const backend = backendOf(ctx, defaultBackend);
  const model = args.flags.model as string | undefined;
  const system = (args.flags.system as string | undefined)?.trim();
  if (backend === "chat") return askChat(ctx, question, files, chatModel(model), system);

  const report = await runOnRuntime(ctx, {
    mode: backend,
    prompt: system ? `${system}\n\n${question}` : question,
    files,
    model,
    effort: args.flags.effort as Effort | undefined,
    fast: args.flags.fast === true,
    deleteAfter: args.flags.keep !== true,
    timeoutMinutes: args.flags.timeout as number,
    stream: ctx.format === "text",
  });
  if (ctx.dryRun) {
    dryRunReport(ctx);
    return 0;
  }
  reportRun(ctx, report);
  return report.status === "completed" ? 0 : 1;
}

export const generateCommand: Command = {
  name: "generate",
  summary: "Ask a model; the answer streams to stdout",
  args: "[prompt]",
  flags: generateFlags("chat"),
  examples: [
    'm365-copilot-api generate "Explain the CAP theorem in three sentences"',
    'git diff | m365-copilot-api generate "Review this diff for bugs" --stdin -m claude-opus-5.5',
    'm365-copilot-api generate "Summarize" -i notes.pdf --backend cowork -o json',
  ],
  run: (ctx) => generateLike(ctx, "chat", false),
};

export const analyzeCommand: Command = {
  name: "analyze",
  summary: "Answer a question over files (PDF, Office, images, text) in the runtime's workspace",
  args: "[question]",
  flags: generateFlags("cowork"),
  examples: [
    'm365-copilot-api analyze -i contract.pdf "List the termination clauses with page numbers"',
    'm365-copilot-api analyze -i q3.xlsx -i q4.xlsx "Which regions grew?" -o json',
    'm365-copilot-api analyze -i screenshot.png "What error is shown?" --backend chat',
  ],
  run: (ctx) => generateLike(ctx, "cowork", true),
};

const ORIENTATIONS = ["landscape", "portrait", "square"] as const;
const STYLES = ["natural", "icon", "story", "designer"] as const;
const EXTENSIONS: Record<string, string> = { "image/png": ".png", "image/jpeg": ".jpg", "image/webp": ".webp", "image/gif": ".gif" };

export const imageCommand: Command = {
  name: "image",
  summary: "Draw a picture with M365's image tool; writes it and prints the path",
  args: "[prompt]",
  flags: [
    { name: "orientation", type: "string", choices: ORIENTATIONS, placeholder: "<landscape|portrait|square>", description: "Picture orientation" },
    { name: "style", type: "string", choices: STYLES, placeholder: "<natural|icon|story|designer>", description: "Picture style" },
    { name: "out", type: "string", placeholder: "<path>", description: "Where to write it (the extension follows the picture's type); default ./image-<time>.<ext>" },
    { name: "stdin", type: "boolean", description: "Read the prompt from stdin" },
    PROXY_FLAG,
  ],
  examples: ['m365-copilot-api image "Isometric icon of a cloud database" --orientation square --out ./icon.png'],
  async run(ctx) {
    const { io, args } = ctx;
    const prompt = await promptFrom(args.positionals, args.flags.stdin === true, io.readStdin);
    if (!prompt) throw usageError("no prompt: give it as an argument, or pipe it with --stdin");
    const target = ctx.chatTarget();
    if (ctx.dryRun) {
      ctx.requests.push({
        method: "POST",
        url: target.proxyUrl ? `${target.proxyUrl.replace(/\/+$/, "")}/images/generations` : "in-process://m365-proxy/v1/images/generations",
        headers: { "content-type": "application/json" },
        body: { prompt, response_format: "b64_json", orientation: args.flags.orientation, style: args.flags.style },
      });
      dryRunReport(ctx);
      return 0;
    }
    const image = await generateImage(prompt, { orientation: args.flags.orientation as string | undefined, style: args.flags.style as string | undefined, signal: ctx.signal }, target);
    const ext = EXTENSIONS[image.mimeType] ?? ".bin";
    const asked = args.flags.out as string | undefined;
    const stamp = new Date().toISOString().replace(/[-:]/g, "").replace(/\..+$/, "");
    const path = resolve(io.cwd, asked ? (extname(asked) ? asked.slice(0, -extname(asked).length) + ext : asked + ext) : `image-${stamp}${ext}`);
    writeFileSync(path, image.bytes);
    io.stdout(ctx.format === "json" ? jsonLine({ path, size_bytes: image.bytes.length, mime_type: image.mimeType }) : `${path}\n`);
    return 0;
  },
};
