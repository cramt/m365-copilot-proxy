import { basename, resolve } from "node:path";
import type { FlagSpec } from "./args.js";
import { CliError, usageError } from "./errors.js";
import { artifactLinks, assertWritable, localPath, selectFiles, taskFolder, type TaskFile } from "./files.js";
import { promptFrom, readInputs } from "./inputs.js";
import { jsonLine } from "./io.js";
import { EFFORTS, type Effort } from "./models.js";
import type { Command, Context } from "./registry.js";
import { noteLeftFiles, removeTask, reportRun, runOnRuntime } from "./run-task.js";
import { readRun, type Conversation, type RuntimeMode, type Task } from "./runtime.js";

// `agent`: tasks on Copilot's agent runtime (Cowork, Code), the counterpart of
// gemini-api's managed-agent interactions. A task's ID is its session key; the
// server keeps its history, so a follow-up (`--session`) sends only what's new.

function dryRunOut(ctx: Context): number {
  const { io } = ctx;
  if (ctx.format === "json") io.stdout(jsonLine({ dry_run: true, requests: ctx.requests }));
  else {
    for (const r of ctx.requests) {
      io.stderr(`[DRY-RUN] ${r.method} ${r.url}\n`);
      if (r.body !== undefined) io.stderr(`${JSON.stringify(r.body, null, 2)}\n`);
    }
    io.stderr("[DRY-RUN] nothing was sent.\n");
  }
  return 0;
}

/**
 * A task's files: its OneDrive folder (`input/` uploads, `output/` deliverables)
 * once the runtime has recorded it, plus the documents the reply links to,
 * which are there at once. Without `text`, the latest run's reply is read back.
 * A linked document counts only once Graph shows it in this task's own output
 * folder: the link is the model's text, and a prompt injection can write one.
 */
async function taskFiles(ctx: Context, conv: Conversation, text?: string): Promise<TaskFile[]> {
  const detail = await ctx.runtime().detail(conv);
  const folder = taskFolder(detail);
  const slug = (detail?.snapshot as Record<string, unknown> | undefined)?.taskSlug;
  const listed = folder ? await ctx.files().list(folder) : [];
  let reply = text;
  if (reply === undefined && !ctx.dryRun) {
    const ac = new AbortController();
    try {
      reply = (await readRun(ctx.runtime().events(conv, "0-0", ac.signal), { signal: ac.signal })).text;
    } finally {
      ac.abort();
    }
  }
  const linked: TaskFile[] = [];
  for (const link of artifactLinks(reply ?? "")) {
    if (listed.some((f) => f.id === link.id) || linked.some((f) => f.id === link.id)) continue;
    const file = typeof slug === "string" && slug ? await ctx.files().verifyOutput(link, slug) : null;
    if (file) linked.push(file);
    else ctx.io.stderr(`m365-copilot-api: skipped ${link.path.slice("output/".length).replace(/[\u0000-\u001f\u007f]/g, "")}: the reply links it, but it isn't in this task's output folder\n`);
  }
  return [...listed, ...linked];
}

interface Downloaded {
  file: string;
  path: string;
  size_bytes: number;
}

async function download(ctx: Context, conv: Conversation, names: readonly string[], all: boolean, outDir: string, force: boolean, text?: string): Promise<Downloaded[]> {
  const chosen = selectFiles(await taskFiles(ctx, conv, text), names, all);
  const dests = chosen.map((f) => localPath(outDir, f));
  assertWritable(dests, force);
  const out: Downloaded[] = [];
  for (const [i, f] of chosen.entries()) {
    out.push({ file: f.path, path: dests[i], size_bytes: await ctx.files().download(f, dests[i]) });
  }
  return out;
}

const FORCE_FLAG: FlagSpec = { name: "force", type: "boolean", description: "Replace files that are already there" };

const RUN_FLAGS: FlagSpec[] = [
  { name: "backend", short: "b", type: "string", choices: ["cowork", "code"], default: "cowork", placeholder: "<cowork|code>", description: "Cowork (documents, research, web) or Code (coding)" },
  { name: "model", short: "m", type: "string", placeholder: "<id>", description: "The runtime's model (default: the best it lists, Fable when listed, else Opus 5.5); `m365-copilot-api models --live` lists them" },
  { name: "effort", type: "string", choices: EFFORTS, placeholder: "<level>", description: "Reasoning effort: low, medium, high, xhigh (default), max" },
  { name: "fast", type: "boolean", description: "The default model's Fast variant: same model, faster, twice the credits" },
  { name: "input", short: "i", type: "list", placeholder: "<path>", description: "Upload a file into the task's workspace" },
  { name: "stdin", type: "boolean", description: "Read the task (or the rest of it) from stdin" },
  { name: "session", short: "s", type: "string", placeholder: "<id>", description: "Continue this task (its history stays on the server)" },
  { name: "background", type: "boolean", description: "Queue the run and print its ID; the run goes on without this process" },
  { name: "download", type: "string", placeholder: "<dir>", description: "When the run ends, download what the agent made (the task's output/ files) into <dir>" },
  FORCE_FLAG,
  { name: "rm", type: "boolean", description: "Delete the task once the run ends, and its OneDrive folder if the runtime has recorded it yet" },
  { name: "timeout", type: "number", default: 30, placeholder: "<minutes>", description: "How long to follow the run before leaving it to the server" },
];

export const agentRunCommand: Command = {
  name: "agent run",
  summary: "Give Copilot's Cowork or Code agent a task; streams it, or queues it with --background",
  args: "[task]",
  flags: RUN_FLAGS,
  examples: [
    'm365-copilot-api agent run "Find the three most cited 2026 papers on speculative decoding; one line each with the DOI"',
    'ID=$(m365-copilot-api agent run "Turn data.xlsx into a one-page summary as summary.docx" -i data.xlsx --background)',
    'm365-copilot-api agent run "Now add a chart" --session "$ID"',
    'm365-copilot-api agent run "Write a Python CLI that dedups CSV rows, with tests" --backend code -o json',
  ],
  async run(ctx) {
    const { io, args } = ctx;
    const prompt = await promptFrom(args.positionals, args.flags.stdin === true, io.readStdin);
    if (!prompt) throw usageError("no task: give it as an argument, or pipe it with --stdin");
    const session = (args.flags.session as string | undefined)?.trim();
    let mode = args.flags.backend as RuntimeMode;
    if (session && !args.given.has("backend")) mode = session.split(":").pop()?.startsWith("code-") ? "code" : "cowork";
    const background = args.flags.background === true;
    if (background && args.flags.rm === true) throw usageError("--rm can't be used with --background: the task is still running when this process ends");
    const downloadTo = (args.flags.download as string | undefined)?.trim();
    if (background && downloadTo) throw usageError("--download can't be used with --background; run `m365-copilot-api agent download <id>` once it's done");
    const report = await runOnRuntime(ctx, {
      mode,
      prompt,
      files: readInputs(args.flags.input as string[], io.cwd),
      model: args.flags.model as string | undefined,
      effort: args.flags.effort as Effort | undefined,
      fast: args.flags.fast === true,
      session,
      background,
      // The files are read before the task goes.
      deleteAfter: args.flags.rm === true && !downloadTo,
      timeoutMinutes: args.flags.timeout as number,
      stream: ctx.format === "text" && !background,
    });
    if (ctx.dryRun) return dryRunOut(ctx);
    let downloaded: Downloaded[] = [];
    if (downloadTo && report.status === "completed") {
      const conv = await ctx.runtime().resume(report.id);
      downloaded = await download(ctx, conv, [], false, resolve(io.cwd, downloadTo), args.flags.force === true, report.text);
      if (args.flags.rm === true) {
        const removed = await removeTask(ctx, conv, true).catch(() => ({ deleted: false, filesDeleted: false, slug: null }));
        report.deleted = removed.deleted;
        report.files_deleted = removed.filesDeleted;
        const left = [...((args.flags.input as string[]).map((p) => basename(p))), ...downloaded.map((d) => basename(d.file))];
        if (removed.deleted && !removed.filesDeleted && left.length) noteLeftFiles(ctx, left, removed.slug);
      }
    }
    if (ctx.format === "json") {
      io.stdout(jsonLine({ ...report, ...(downloadTo ? { files: downloaded } : {}) }));
      return 0;
    }
    reportRun(ctx, report, { background });
    for (const d of downloaded) io.stderr(`m365-copilot-api: wrote ${d.path} (${d.size_bytes.toLocaleString("en-US")} bytes)\n`);
    if (downloadTo && report.status === "completed" && downloaded.length === 0) io.stderr("m365-copilot-api: the agent left no files in the task's output folder.\n");
    return 0;
  },
};


export const agentStatusCommand: Command = {
  name: "agent status",
  summary: "A task's latest run: state, text, the agent's steps, model and effort, credits",
  args: "<id>",
  flags: [
    { name: "wait", short: "w", type: "boolean", description: "Wait until the run ends" },
    { name: "timeout", type: "number", default: 30, placeholder: "<minutes>", description: "How long --wait waits" },
  ],
  examples: ["m365-copilot-api agent status 3f6c2d1a-8b4e-4c7a-9d2f-5e1b0a7c4d93", 'm365-copilot-api agent status "$ID" --wait -o json'],
  async run(ctx) {
    const { io, args } = ctx;
    const id = args.positionals[0];
    if (!id) throw usageError("agent status needs the task's ID", "Run `m365-copilot-api agent list` for your tasks.");
    const client = ctx.runtime();
    const conv = await client.resume(id);
    const detail = ctx.dryRun ? null : await client.detail(conv);
    if (!ctx.dryRun && !detail) throw new CliError("api", `No task ${conv.key}: it was deleted, or never existed`, { status: 404, code: "task_not_found", hints: ["Run `m365-copilot-api agent list` for your tasks."] });
    const ac = new AbortController();
    const stop = () => ac.abort();
    ctx.signal.addEventListener("abort", stop, { once: true });
    const timer = setTimeout(stop, (args.flags.timeout as number) * 60_000);
    timer.unref?.();
    try {
      const wait = args.flags.wait === true;
      let lastByte = Date.now();
      const onBytes = () => { lastByte = Date.now(); };
      // Under --wait a dropped stream is subscribed again; a snapshot reads what one subscription gives.
      const stream = wait ? client.eventsResuming(conv, "0-0", ac.signal, onBytes) : client.events(conv, "0-0", ac.signal, onBytes);
      const state = await readRun(stream, { follow: wait, signal: ac.signal, lastActivity: () => lastByte });
      if (ctx.dryRun) return dryRunOut(ctx);
      // Read again once the run has ended under --wait: its credits and title settle then.
      const latest = wait ? (await client.detail(conv).catch(() => null)) ?? detail : detail;
      const snapshot = (latest?.snapshot ?? {}) as Record<string, unknown>;
      const cost = typeof snapshot.costCredits === "number" ? snapshot.costCredits : null;
      const model = typeof snapshot.activeModel === "string" ? snapshot.activeModel : null;
      const effort = typeof snapshot.reasoningEffort === "string" && snapshot.reasoningEffort ? snapshot.reasoningEffort : null;
      const task = (latest?.task ?? {}) as Record<string, unknown>;
      const title = state.title ?? (typeof task.title === "string" ? task.title : null);
      const report = { id: conv.key, backend: conv.mode, status: state.status, title, model, effort, text: state.text, steps: state.steps, tool_calls: state.toolCalls, credits: state.credits, task_credits: cost, message_id: state.messageId, error: state.error };
      if (ctx.format === "json") io.stdout(jsonLine(report));
      else {
        const parts = [conv.mode, ...(model ? [model] : []), ...(effort ? [`effort ${effort}`] : []), state.status, `${state.steps.length} step${state.steps.length === 1 ? "" : "s"}`, `${+(cost ?? state.credits).toFixed(2)} credits${cost !== null ? " (task)" : ""}`];
        io.stderr(`[${parts.join(" · ")}]${title ? ` ${title}` : ""}\n`);
        for (const s of state.steps) io.stderr(`- ${s.tool}${s.detail ? `: ${s.detail}` : ""}\n`);
        if (state.text) io.stdout(state.text.endsWith("\n") ? state.text : `${state.text}\n`);
        if (state.error && state.status !== "completed") io.stderr(`m365-copilot-api: ${state.error.code ?? "error"}${state.error.message ? `: ${state.error.message}` : ""}\n`);
      }
      return 0;
    } finally {
      clearTimeout(timer);
      ctx.signal.removeEventListener("abort", stop);
      ac.abort();
    }
  },
};

function taskRow(t: Task) {
  return {
    id: t.sessionId,
    backend: t.sessionId.startsWith("code-") ? "code" : "cowork",
    state: t.state ?? null,
    title: t.title ?? null,
    created_at: t.createdAt ?? null,
    last_activity: typeof t.lastActivity === "number" ? new Date(t.lastActivity).toISOString() : null,
  };
}

export const agentListCommand: Command = {
  name: "agent list",
  summary: "The user's Cowork and Code tasks, newest first",
  args: "",
  flags: [{ name: "limit", short: "n", type: "number", default: 20, placeholder: "<n>", description: "How many" }],
  examples: ["m365-copilot-api agent list", "m365-copilot-api agent list -n 5 -o json"],
  async run(ctx) {
    const tasks = (await ctx.runtime().tasks()).map(taskRow);
    if (ctx.dryRun) return dryRunOut(ctx);
    const shown = tasks.slice(0, Math.max(0, ctx.args.flags.limit as number));
    if (ctx.format === "json") ctx.io.stdout(jsonLine({ tasks: shown, total: tasks.length }));
    else if (shown.length === 0) ctx.io.stderr("No tasks.\n");
    else {
      for (const t of shown) ctx.io.stdout(`${t.id.padEnd(42)} ${t.backend.padEnd(7)} ${(t.state ?? "-").padEnd(10)} ${(t.created_at ?? "").slice(0, 16).padEnd(17)} ${t.title ?? ""}\n`);
    }
    return 0;
  },
};

export const agentFilesCommand: Command = {
  name: "agent files",
  summary: "A task's files in your OneDrive: input/ (uploads) and output/ (what the agent made)",
  args: "<id>",
  flags: [],
  examples: ['m365-copilot-api agent files "$ID"', 'm365-copilot-api agent files "$ID" -o json'],
  async run(ctx) {
    const id = ctx.args.positionals[0];
    if (!id) throw usageError("agent files needs the task's ID");
    const conv = await ctx.runtime().resume(id);
    const files = await taskFiles(ctx, conv);
    if (ctx.dryRun) return dryRunOut(ctx);
    if (ctx.format === "json") {
      ctx.io.stdout(jsonLine({ id: conv.key, files: files.map((f) => ({ path: f.path, size_bytes: f.size, mime_type: f.mimeType, modified: f.modified, web_url: f.webUrl })) }));
    } else if (files.length === 0) ctx.io.stderr("No files (yet).\n");
    else for (const f of files) ctx.io.stdout(`${f.path.padEnd(48)} ${(f.size ? String(f.size) : "-").padStart(10)}  ${(f.modified ?? "").slice(0, 16)}\n`);
    return 0;
  },
};

export const agentDownloadCommand: Command = {
  name: "agent download",
  summary: "Download what a task's agent made (its output/ files; --all adds the uploads) and print the paths",
  args: "<id> [file]...",
  flags: [
    { name: "out", type: "string", placeholder: "<dir>", description: "Where to write them (default: here)" },
    { name: "all", type: "boolean", description: "input/ too, not only output/" },
    FORCE_FLAG,
  ],
  examples: ['m365-copilot-api agent download "$ID"', 'm365-copilot-api agent download "$ID" summary.docx --out ./reports --force'],
  async run(ctx) {
    const [id, ...names] = ctx.args.positionals;
    if (!id) throw usageError("agent download needs the task's ID");
    const conv = await ctx.runtime().resume(id);
    if (ctx.dryRun) {
      await taskFiles(ctx, conv);
      return dryRunOut(ctx);
    }
    const written = await download(ctx, conv, names, ctx.args.flags.all === true, resolve(ctx.io.cwd, (ctx.args.flags.out as string | undefined) ?? "."), ctx.args.flags.force === true);
    if (ctx.format === "json") ctx.io.stdout(jsonLine({ id: conv.key, files: written }));
    else if (written.length === 0) {
      ctx.io.stderr("m365-copilot-api: no output files in that task (`m365-copilot-api agent files <id>` lists everything).\n");
      return 1;
    } else for (const w of written) ctx.io.stdout(`${w.path}\n`);
    return 0;
  },
};

export const agentDeleteCommand: Command = {
  name: "agent delete",
  summary: "Delete tasks (ends a run still going in them; there is no separate stop)",
  args: "<id>...",
  flags: [{ name: "files", type: "boolean", description: "Also delete each task's OneDrive folder (uploads and what the agent made; to the recycle bin)" }],
  examples: ['m365-copilot-api agent delete "$ID"', 'm365-copilot-api agent delete "$ID" --files'],
  async run(ctx) {
    const ids = ctx.args.positionals;
    if (ids.length === 0) throw usageError("agent delete needs at least one task ID");
    const client = ctx.runtime();
    const withFiles = ctx.args.flags.files === true;
    const deleted: string[] = [];
    const missing: string[] = [];
    const filesDeleted: string[] = [];
    for (const id of ids) {
      const conv = await client.resume(id);
      const removed = await removeTask(ctx, conv, withFiles);
      if (removed.deleted) deleted.push(conv.key);
      else missing.push(conv.key);
      if (removed.filesDeleted) filesDeleted.push(conv.key);
      else if (withFiles && removed.deleted && !ctx.dryRun && conv.mode === "cowork") noteLeftFiles(ctx, [`${conv.key}'s files`], removed.slug);
    }
    if (ctx.dryRun) return dryRunOut(ctx);
    if (ctx.format === "json") ctx.io.stdout(jsonLine({ deleted, missing, ...(withFiles ? { files_deleted: filesDeleted } : {}) }));
    else {
      for (const id of deleted) ctx.io.stderr(`deleted ${id}${filesDeleted.includes(id) ? " and its OneDrive folder" : ""}\n`);
      for (const id of missing) ctx.io.stderr(`no task ${id} (already deleted?)\n`);
      if (!withFiles && deleted.some((id) => !id.startsWith("code-"))) ctx.io.stderr("m365-copilot-api: the tasks' OneDrive folders (uploads, documents) stay; --files deletes them too.\n");
    }
    return missing.length && !deleted.length ? 1 : 0;
  },
};
