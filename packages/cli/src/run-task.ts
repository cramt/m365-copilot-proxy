import type { Effort } from "./models.js";
import { DEFAULT_EFFORT, pickEffort, pickRuntimeModel } from "./models.js";
import { CliError } from "./errors.js";
import { taskFolder } from "./files.js";
import { jsonLine } from "./io.js";
import type { InputFile } from "./inputs.js";
import { loadCore } from "./lazy.js";
import type { Context } from "./registry.js";
import { readRun, type Conversation, type RunState, type RuntimeMode } from "./runtime.js";

// One message to the agent runtime (Cowork or Code): pick the model, open or
// resume the task, upload the files, send, and (unless --background) read the
// run as it goes.

export interface RuntimeTask {
  mode: RuntimeMode;
  prompt: string;
  files: readonly InputFile[];
  model?: string;
  effort?: Effort;
  fast?: boolean;
  /** A task to continue (its ID); a new one otherwise. */
  session?: string;
  background?: boolean;
  /** Delete the task once its run has ended. */
  deleteAfter?: boolean;
  timeoutMinutes?: number;
  /** Stream the text to stdout and the steps to stderr (text output). */
  stream?: boolean;
  /** Don't name each upload on stderr: the caller has said what it sends. */
  quietUploads?: boolean;
}

export interface RuntimeReport {
  id: string;
  backend: RuntimeMode;
  model: string;
  effort: Effort;
  status: RunState["status"];
  title: string | null;
  text: string;
  steps: RunState["steps"];
  tool_calls: number | null;
  credits: number;
  message_id: string;
  deleted: boolean;
  /** The task's OneDrive folder (uploads, what the agent made) went with it. */
  files_deleted: boolean;
  error: RunState["error"];
}

/**
 * Delete a task and, with `withFiles`, its OneDrive folder: deleting a task
 * leaves the folder, the files uploaded with -i included (hypotheses §69 F192).
 * The folder is looked up before the task goes; the runtime records it only
 * minutes after a run (when the container idles) or with the run's first
 * document, so a task deleted at once can leave a folder behind (`slug` names it).
 */
export async function removeTask(ctx: Context, conv: Conversation, withFiles: boolean): Promise<{ deleted: boolean; filesDeleted: boolean; slug: string | null }> {
  const client = ctx.runtime();
  const detail = withFiles && !ctx.dryRun ? await client.detail(conv).catch(() => null) : null;
  const folder = taskFolder(detail);
  const slug = (detail?.snapshot as Record<string, unknown> | undefined)?.taskSlug;
  const deleted = await client.remove(conv);
  const filesDeleted = folder ? await ctx.files().removeFolder(folder).catch((err: unknown) => {
    ctx.io.stderr(`m365-copilot-api: the task's OneDrive folder wasn't deleted: ${err instanceof Error ? err.message : err}\n`);
    return false;
  }) : false;
  return { deleted, filesDeleted, slug: typeof slug === "string" && slug ? slug : null };
}

export async function runOnRuntime(ctx: Context, task: RuntimeTask): Promise<RuntimeReport> {
  const client = ctx.runtime();
  const { io } = ctx;
  const catalog = ctx.dryRun ? null : await client.catalog().catch((err: unknown) => {
    io.stderr(`m365-copilot-api: the runtime's model list is unavailable (${err instanceof Error ? err.message : err}); using the default model.\n`);
    return null;
  });
  const model = pickRuntimeModel(catalog?.models ?? null, task.model, task.fast, task.model ? (await loadCore()).runtimeModelFor : undefined);
  const entry = catalog?.models.find((m) => m.id === model);
  if (catalog && !entry) {
    throw new CliError("usage", `${model} isn't in the agent runtime's catalog now (${catalog.models.map((m) => m.id).join(", ")})`, { hints: ["Run `m365-copilot-api models --live`."] });
  }
  const { effort, lowered } = pickEffort(entry, task.effort ?? DEFAULT_EFFORT);
  if (lowered && task.effort) io.stderr(`m365-copilot-api: ${model} takes effort up to ${effort}; using ${effort}.\n`);

  let conv: Conversation;
  if (task.session) {
    conv = await client.resume(task.session);
    if (conv.mode !== task.mode) throw new CliError("usage", `Task ${conv.key} is a ${conv.mode} task; leave out --backend or pass --backend ${conv.mode}`);
  } else {
    conv = await client.open(task.mode);
    await client.prewarm(conv, model, effort);
  }
  const attachments: string[] = [];
  for (const file of task.files) {
    if (task.stream && !task.quietUploads) io.stderr(`m365-copilot-api: uploading ${file.name} (${file.bytes.length.toLocaleString("en-US")} bytes)\n`);
    attachments.push((await client.upload(conv, model, effort, file)).workspace_url);
  }
  const { messageId, eventId } = await client.post(conv, model, effort, task.prompt, attachments);
  const base = { id: conv.key, backend: conv.mode, model, effort, message_id: messageId, title: null, steps: [], tool_calls: null, credits: 0, deleted: false, files_deleted: false, error: null };
  if (task.background || ctx.dryRun) return { ...base, status: "queued", text: "" };

  const ac = new AbortController();
  const stop = () => ac.abort();
  ctx.signal.addEventListener("abort", stop, { once: true });
  const timer = setTimeout(stop, (task.timeoutMinutes ?? 30) * 60_000);
  timer.unref?.();
  let streamed = "";
  let state: RunState;
  let lastByte = Date.now();
  try {
    state = await readRun(client.eventsResuming(conv, eventId, ac.signal, () => { lastByte = Date.now(); }), {
      messageId,
      follow: true,
      signal: ac.signal,
      lastActivity: () => lastByte,
      onText: task.stream ? (t) => { streamed += t; io.stdout(t); } : undefined,
      onStep: task.stream ? (s) => io.stderr(`- ${s.tool}${s.detail ? `: ${s.detail}` : ""}\n`) : undefined,
    });
  } finally {
    clearTimeout(timer);
    ctx.signal.removeEventListener("abort", stop);
    ac.abort();
  }
  if (task.stream) {
    // The run's final message can hold more than its deltas did.
    if (state.text.length > streamed.length && state.text.startsWith(streamed)) io.stdout(state.text.slice(streamed.length));
    else if (!streamed && state.text) io.stdout(state.text);
    if (state.text && !state.text.endsWith("\n")) io.stdout("\n");
  }
  const ended = state.status === "completed" || state.status === "failed";
  let removed: { deleted: boolean; filesDeleted: boolean; slug: string | null } = { deleted: false, filesDeleted: false, slug: null };
  if (task.deleteAfter && ended) removed = await removeTask(ctx, conv, true).catch(() => removed);
  if (removed.deleted && !removed.filesDeleted && task.files.length > 0) noteLeftFiles(ctx, task.files.map((f) => f.name), removed.slug);
  return { ...base, status: state.status, title: state.title, text: state.text, steps: state.steps, tool_calls: state.toolCalls, credits: state.credits, deleted: removed.deleted, files_deleted: removed.filesDeleted, error: state.error };
}

/** Say which files a deleted task left in the user's OneDrive (its folder wasn't recorded yet). */
export function noteLeftFiles(ctx: Context, names: readonly string[], slug: string | null): void {
  ctx.io.stderr(`m365-copilot-api: ${names.join(", ")} can stay in your OneDrive${slug ? ` (folder ${slug})` : ""}: the runtime records a task's folder minutes after a run, so it wasn't there to delete yet.\n`);
}

/** What a dry run would have sent: the requests as JSON on stdout, or listed on stderr. */
export function dryRunReport(ctx: Context): void {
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

/** The line under a streamed run (stderr), or the run as JSON (stdout). */
export function reportRun(ctx: Context, report: RuntimeReport, { background = false } = {}): void {
  const { io } = ctx;
  if (ctx.format === "json") {
    io.stdout(jsonLine(report));
    return;
  }
  if (background) {
    io.stdout(`${report.id}\n`);
    io.stderr(`m365-copilot-api: queued on ${report.backend} (${report.model}, effort ${report.effort}). Follow it with \`m365-copilot-api agent status ${report.id} --wait\`.\n`);
    return;
  }
  const parts = [report.backend, report.model, `effort ${report.effort}`, report.status];
  if (report.tool_calls !== null) parts.push(`${report.tool_calls} tool call${report.tool_calls === 1 ? "" : "s"}`);
  parts.push(`${+report.credits.toFixed(2)} credits`);
  parts.push(report.deleted ? `task deleted${report.files_deleted ? " with its files" : ""}` : `id ${report.id}`);
  io.stderr(`[${parts.join(" · ")}]\n`);
  if (report.error && report.status !== "completed") io.stderr(`m365-copilot-api: ${report.error.code ?? "error"}${report.error.message ? `: ${report.error.message}` : ""}\n`);
  if (report.status === "in_progress" || report.status === "queued") {
    io.stderr(`m365-copilot-api: still running on the server; \`m365-copilot-api agent status ${report.id} --wait\` follows it.\n`);
  }
}
