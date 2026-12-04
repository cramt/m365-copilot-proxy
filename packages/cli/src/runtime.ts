import { randomUUID } from "node:crypto";
import type { RuntimeMode, SseEvent } from "@m365-copilot/core";
import { z } from "zod/v4";
import { CliError, httpError } from "./errors.js";
import { loadCore } from "./lazy.js";
import { RuntimeCatalog } from "./models.js";

// A client for the Copilot agent runtime behind the web app's Cowork and Code
// tabs (docs/m365-copilot-api.md §14). The proxy's AetherSession drives it as a
// chat backend; this one exposes what a task CLI needs on top: attachments, runs
// that keep going after the client leaves (`--background`), reading a run back
// later, listing and deleting tasks.

const ROUTING_URL = "https://cowork.us-ia888.gateway.prod.island.powerapps.com/v1/routing";
/** After a run's `rl ok`, its charge (`cq`) can still be on the way. */
const COST_GRACE_MS = 1_500;
/** A replay with nothing new for this long has caught up with the conversation. */
const CAUGHT_UP_MS = 2_500;
/** Without --wait, a run still going would never go quiet: stop reading this long after the first event. */
const SNAPSHOT_MS = 8_000;
/** How long the first event may take (the subscription is set up first). */
const FIRST_EVENT_MS = 30_000;
/** The stream sends a keep-alive every 30 s. */
const STREAM_IDLE_MS = 120_000;
/** Subscriptions in a row, each bringing nothing new, before a dropped stream counts as gone (core's MAX_RESUBSCRIBES). */
const MAX_RESUBSCRIBES = 3;
const RESUBSCRIBE_DELAY_MS = 1_000;

export type { RuntimeMode };

export interface Conversation {
  mode: RuntimeMode;
  /** The session key: a UUID on Cowork, `code-<uuid>` on Code. The ID the CLI prints. */
  key: string;
  /** `<tid>:<oid>:<key>` on Cowork, the key itself on Code. */
  conversationId: string;
}

export interface Identity {
  token: string;
  tid: string;
  oid: string;
  endpoint: string;
}

export interface RecordedRequest {
  method: string;
  url: string;
  headers: Record<string, string>;
  body?: unknown;
}

export interface RuntimeClientOptions {
  getToken?: () => Promise<string | null>;
  fetch?: typeof fetch;
  /** The runtime's base URL; default M365_AETHER_ENDPOINT, else the routing service's answer. */
  endpoint?: string;
  timezone?: string;
  /** Record the requests instead of sending them (`--dry-run`): no sign-in, no network. */
  dryRun?: RecordedRequest[];
}

export const Accepted = z.object({ id: z.string().min(1) }).passthrough();
export const Uploaded = z.object({ workspace_url: z.string().min(1), file_id: z.string().optional(), filename: z.string().optional(), size_bytes: z.number().optional() }).passthrough();
export const Task = z.object({
  taskId: z.string().optional(),
  sessionId: z.string(),
  title: z.string().nullish(),
  state: z.string().nullish(),
  createdAt: z.string().nullish(),
  lastActivity: z.number().nullish(),
  experienceId: z.string().nullish(),
  lastReplySummary: z.string().nullish(),
}).passthrough();
export type Task = z.infer<typeof Task>;
const TaskList = z.object({ tasks: z.array(Task).default([]) }).passthrough();

export interface UploadFile {
  name: string;
  type: string;
  bytes: Uint8Array;
}

/** The conversation a session key (or a task ID, `<tid>:<oid>:<key>`) names. */
export function conversationFor(id: string, ids: { tid: string; oid: string }): Conversation {
  const key = id.trim().split(":").pop() ?? "";
  if (!/^(code-)?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(key)) {
    throw new CliError("usage", `"${id}" isn't a run ID: it's the UUID that \`agent run\` printed (code-<uuid> on Code)`, { hints: ["Run `m365-copilot-api agent list` for your tasks' IDs."] });
  }
  const mode: RuntimeMode = key.startsWith("code-") ? "code" : "cowork";
  return { mode, key, conversationId: mode === "code" ? key : `${ids.tid}:${ids.oid}:${key}` };
}

export function newConversation(mode: RuntimeMode, ids: { tid: string; oid: string }): Conversation {
  const key = `${mode === "code" ? "code-" : ""}${randomUUID()}`;
  return { mode, key, conversationId: mode === "code" ? key : `${ids.tid}:${ids.oid}:${key}` };
}

function claimsOf(token: string): { tid: string; oid: string } {
  const part = token.split(".")[1] ?? "";
  const claims = JSON.parse(Buffer.from(part, "base64url").toString("utf8"));
  if (typeof claims.tid !== "string" || typeof claims.oid !== "string") {
    throw new CliError("auth", "The agent runtime's token carries no tenant or user ID");
  }
  return { tid: claims.tid, oid: claims.oid };
}

export class RuntimeClient {
  private identity: Promise<Identity> | null = null;
  private readonly fetchImpl: typeof fetch;
  private readonly getToken: () => Promise<string | null>;
  private readonly timezone: string;

  constructor(private readonly options: RuntimeClientOptions = {}) {
    this.fetchImpl = options.fetch ?? fetch;
    this.getToken = options.getToken ?? (async () => {
      const core = await loadCore();
      return core.getTokenForScope([core.AETHER_SCOPE]);
    });
    this.timezone = options.timezone ?? (Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC");
  }

  get dryRun(): boolean {
    return !!this.options.dryRun;
  }

  /** Token, tenant/user IDs and the user's runtime endpoint; once per client. */
  connect(): Promise<Identity> {
    this.identity ??= (async () => {
      if (this.options.dryRun) {
        return { token: "<redacted>", tid: "<tenant-id>", oid: "<user-id>", endpoint: this.options.endpoint ?? "https://<runtime-endpoint>" };
      }
      const token = await this.getToken();
      if (!token) throw new CliError("auth", "No token for the Copilot agent runtime (Cowork/Code)", { hints: ["Run `m365-copilot-api whoami`; sign-in reuses the proxy's ~/.config/opencode-m365 cache."] });
      const ids = claimsOf(token);
      const fixed = this.options.endpoint ?? process.env.M365_AETHER_ENDPOINT?.trim();
      if (fixed) return { token, ...ids, endpoint: fixed.replace(/\/+$/, "") };
      const res = await this.fetchImpl(ROUTING_URL, { headers: { ...this.authHeaders(token, ids), accept: "application/json" } });
      if (!res.ok) throw httpError(res.status, `The agent runtime's routing answered HTTP ${res.status}`);
      const body = (await res.json()) as { endpoint?: unknown };
      if (typeof body.endpoint !== "string" || !body.endpoint) throw new CliError("api", "The agent runtime's routing returned no endpoint");
      return { token, ...ids, endpoint: body.endpoint.replace(/\/+$/, "") };
    })();
    this.identity.catch(() => { this.identity = null; });
    return this.identity;
  }

  private authHeaders(token: string, ids: { tid: string; oid: string }): Record<string, string> {
    return { authorization: `Bearer ${token}`, "x-tenant-id": ids.tid, "x-user-id": ids.oid, "x-cowork-host-type": "officeweb:web" };
  }

  /** The headers of a request in a conversation, as the web app sends them. */
  private async headers(conv: Conversation | null, model?: string, effort?: string, extra: Record<string, string> = {}): Promise<Record<string, string>> {
    const id = await this.connect();
    const config = conv && model ? (await loadCore()).containerConfig(conv.mode, model, effort ?? null) : null;
    return {
      ...this.authHeaders(id.token, id),
      "x-copilot-timezone": this.timezone,
      "x-request-id": randomUUID(),
      ...(conv ? { "x-conversation-id": conv.conversationId } : {}),
      ...(config ? { "x-container-config": config } : {}),
      ...(conv?.mode === "code" ? { "x-container-type": "copilot" } : {}),
      ...extra,
    };
  }

  private async send(method: string, path: string, headers: Record<string, string>, body?: BodyInit, shown?: unknown, signal?: AbortSignal): Promise<Response> {
    const { endpoint } = await this.connect();
    const url = `${endpoint}${path}`;
    if (this.options.dryRun) {
      const redacted = { ...headers, authorization: "Bearer <redacted>" };
      this.options.dryRun.push({ method, url, headers: redacted, ...(shown !== undefined ? { body: shown } : {}) });
      return dryResponse(method, path);
    }
    return this.fetchImpl(url, { method, headers, body, signal });
  }

  private async json<T>(res: Response, schema: z.ZodType<T>, what: string): Promise<T> {
    const text = await res.text();
    if (!res.ok) throw runtimeHttpError(res.status, text, what);
    let parsed: unknown;
    try { parsed = JSON.parse(text); } catch { throw new CliError("api", `${what}: the runtime answered with something that isn't JSON`); }
    const result = schema.safeParse(parsed);
    if (!result.success) throw new CliError("api", `${what}: unexpected answer ${text.slice(0, 200)}`);
    return result.data;
  }

  async catalog(): Promise<RuntimeCatalog> {
    const res = await this.send("GET", "/v1/models", await this.headers(null, undefined, undefined, { accept: "application/json" }));
    return this.json(res, RuntimeCatalog, "Listing the runtime's models");
  }

  async entitlement(): Promise<Record<string, unknown>> {
    const res = await this.send("GET", "/v1/entitlement", await this.headers(null, undefined, undefined, { accept: "application/json" }));
    return this.json(res, z.record(z.string(), z.unknown()), "Reading the credit budget");
  }

  async open(mode: RuntimeMode): Promise<Conversation> {
    return newConversation(mode, await this.connect());
  }

  async resume(id: string): Promise<Conversation> {
    return conversationFor(id, await this.connect());
  }

  /** The web app opens each conversation so; a message is accepted after it. */
  async prewarm(conv: Conversation, model: string, effort: string): Promise<void> {
    const res = await this.send("POST", "/v1/prewarm", await this.headers(conv, model, effort, { "content-type": "application/json", accept: "application/json" }), "{}", {});
    if (!res.ok) await res.text().catch(() => "");
  }

  /** Upload a file into the conversation's workspace; its `workspace_url` goes into the message. */
  async upload(conv: Conversation, model: string, effort: string, file: UploadFile): Promise<z.infer<typeof Uploaded>> {
    const form = new FormData();
    form.append("file", new Blob([file.bytes as BlobPart], { type: file.type }), file.name);
    const path = `/v1/conversations/${encodeURIComponent(conv.conversationId)}/files?conflict=error`;
    const res = await this.send("POST", path, await this.headers(conv, model, effort), form, { file: file.name, type: file.type, bytes: file.bytes.length });
    return this.json(res, Uploaded, `Uploading ${file.name}`);
  }

  /** Queue a message; the run starts on the server and goes on whether or not anyone reads it. */
  async post(conv: Conversation, model: string, effort: string, text: string, attachments: string[] = []): Promise<{ messageId: string; eventId: string }> {
    const messageId = randomUUID();
    const { textItems } = await loadCore();
    const body = {
      content: [...textItems(text), ...attachments.map((workspaceUrl) => ({ type: "attachment", workspaceUrl }))],
      conversationId: conv.conversationId,
      messageId,
      queue: true,
      role: "user",
    };
    const shown = { ...body, content: body.content.map((c) => ("text" in c ? { type: "text", text: abbreviate(c.text) } : c)) };
    const res = await this.send("POST", "/v1/messages", await this.headers(conv, model, effort, { "content-type": "application/json", accept: "application/json" }), JSON.stringify(body), shown);
    const accepted = await this.json(res, Accepted, "Sending the message");
    return { messageId, eventId: accepted.id };
  }

  /**
   * The conversation's events from `lastEventId` on (`0-0`: from its first
   * turn). The stream stays open; abort `signal` to close it. `onBytes` runs on
   * every chunk, the 30-second keep-alives included (readRun's `lastActivity`).
   */
  async *events(conv: Conversation, lastEventId: string, signal?: AbortSignal, onBytes?: () => void): AsyncGenerator<SseEvent> {
    const headers = await this.headers(conv, undefined, undefined, { accept: "text/event-stream", "last-event-id": lastEventId, "cache-control": "no-cache" });
    const res = await this.send("GET", "/v1/subscribe", headers, undefined, undefined, signal);
    if (this.options.dryRun) return;
    if (!res.ok || !res.body) throw runtimeHttpError(res.status, await res.text().catch(() => ""), "Reading the run");
    const { sseEvents } = await loadCore();
    try {
      yield* sseEvents(res.body as unknown as AsyncIterable<Uint8Array>, onBytes);
    } catch (err) {
      if (!signal?.aborted) throw err;
    }
  }

  /**
   * `events()`, subscribing again when the stream drops before `signal` aborts: a connection can
   * end mid-run, and the run goes on without it. Each subscription starts from `lastEventId`
   * again, and the events are numbered (`seq:N`), so the ones already read are skipped. Ends
   * after MAX_RESUBSCRIBES subscriptions in a row that bring nothing new; a refusal (401, 404) is thrown.
   */
  async *eventsResuming(conv: Conversation, lastEventId: string, signal?: AbortSignal, onBytes?: () => void, retryDelayMs = RESUBSCRIBE_DELAY_MS): AsyncGenerator<SseEvent> {
    let lastSeq = -1;
    let fruitless = 0;
    for (let attempt = 0; !signal?.aborted; attempt++) {
      if (attempt > 0) {
        if (this.options.dryRun || fruitless > MAX_RESUBSCRIBES) return;
        await sleep(retryDelayMs, signal);
        if (signal?.aborted) return;
      }
      const before = lastSeq;
      try {
        for await (const ev of this.events(conv, lastEventId, signal, onBytes)) {
          const seq = seqOf(ev.id);
          if (seq !== null) {
            if (seq <= lastSeq) continue;
            lastSeq = seq;
          }
          yield ev;
        }
      } catch (err) {
        if (signal?.aborted) return;
        if (!resubscribable(err)) throw err;
      }
      fruitless = lastSeq > before ? 0 : fruitless + 1;
    }
  }

  async tasks(): Promise<Task[]> {
    const res = await this.send("GET", "/v1/tasks", await this.headers(null, undefined, undefined, { accept: "application/json" }));
    return (await this.json(res, TaskList, "Listing tasks")).tasks;
  }

  /** A task's live detail (state, `costCredits`, `activeModel`), or null once it's gone. */
  async detail(conv: Conversation): Promise<Record<string, unknown> | null> {
    const res = await this.send("GET", `/v1/tasks/live/detail?sessionId=${encodeURIComponent(conv.key)}`, await this.headers(null, undefined, undefined, { accept: "application/json" }));
    if (res.status === 404) return null;
    return this.json(res, z.record(z.string(), z.unknown()), "Reading the task");
  }

  /**
   * Delete a conversation, which also ends a run still going in it (there is no
   * stop call). Only the auth headers: with the conversation's own headers the
   * runtime answered 400 and kept the task (hypotheses §48 F140).
   */
  async remove(conv: Conversation): Promise<boolean> {
    const id = await this.connect();
    const res = await this.send("DELETE", `/v1/conversations/${encodeURIComponent(conv.key)}`, {
      ...this.authHeaders(id.token, id),
      "x-request-id": randomUUID(),
      ...(conv.mode === "code" ? { "x-container-type": "copilot" } : {}),
    });
    if (res.ok || res.status === 404) return res.status !== 404;
    throw runtimeHttpError(res.status, await res.text().catch(() => ""), "Deleting the task");
  }
}

function abbreviate(text: string): string {
  return text.length > 300 ? `${text.slice(0, 300)}… (${text.length} chars)` : text;
}

function seqOf(id: string | null): number | null {
  const m = id ? /^seq:(\d+)$/.exec(id) : null;
  return m ? Number(m[1]) : null;
}

/** Whether subscribing again can help: a dropped connection or a server error, not a refusal. */
function resubscribable(err: unknown): boolean {
  if (!(err instanceof CliError)) return true;
  const status = err.details.status;
  return status !== undefined && (status >= 500 || status === 408 || status === 429);
}

function sleep(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve) => {
    const done = () => {
      clearTimeout(timer);
      signal?.removeEventListener("abort", done);
      resolve();
    };
    const timer = setTimeout(done, ms);
    signal?.addEventListener("abort", done, { once: true });
  });
}

function dryResponse(method: string, path: string): Response {
  const json = (body: unknown) => new Response(JSON.stringify(body), { status: 200, headers: { "content-type": "application/json" } });
  if (path.startsWith("/v1/messages")) return json({ id: "<event-id>", status: "accepted" });
  if (path.includes("/files")) return json({ workspace_url: "<workspace-url>", file_id: "<file-id>" });
  if (path.startsWith("/v1/models")) return json({ models: [] });
  if (path.startsWith("/v1/tasks")) return json({ tasks: [] });
  if (method === "DELETE") return new Response(null, { status: 204 });
  return json({ status: "accepted" });
}

function runtimeHttpError(status: number, body: string, what: string): CliError {
  let code: string | undefined;
  let message = body.slice(0, 300);
  try {
    const parsed = JSON.parse(body);
    const detail = parsed?.detail ?? parsed?.error ?? parsed;
    if (typeof detail === "string") message = detail;
    else if (detail && typeof detail === "object") {
      if (typeof detail.code === "string") code = detail.code;
      if (typeof detail.message === "string") message = detail.message;
    }
  } catch {}
  return httpError(status, `${what}: HTTP ${status}${message ? ` ${message}` : ""}`, code);
}

// --- Reading a run ---------------------------------------------------------------

export type RunStatus = "queued" | "in_progress" | "completed" | "failed";

export interface RunStep {
  tool: string;
  detail: string;
}

export interface RunState {
  /** The message whose run this is (the latest one, when reading a conversation back). */
  messageId: string | null;
  status: RunStatus;
  text: string;
  steps: RunStep[];
  /** Tool calls the runtime's agent made (`rl.tc`). */
  toolCalls: number | null;
  credits: number;
  title: string | null;
  error: { code?: string; message?: string } | null;
}

export interface ReadRunOptions {
  /** Follow this message's run; without one, the conversation's latest run (or its latest queued message). */
  messageId?: string;
  /** Keep reading until the run ends; otherwise stop once the replay has caught up. */
  follow?: boolean;
  signal?: AbortSignal;
  onText?: (delta: string) => void;
  onStep?: (step: RunStep) => void;
  /**
   * When bytes last came on the stream, keep-alives included (RuntimeClient.events' `onBytes`).
   * Under `follow`, a run whose stream still sends keep-alives isn't idle: its agent can run a
   * tool for minutes without an event.
   */
  lastActivity?: () => number;
  /** Clock, for tests. */
  now?: () => number;
  caughtUpMs?: number;
  snapshotMs?: number;
  idleMs?: number;
}

/** A tool name as the client shows it: without its `mcp__<server>__` prefix. */
export function stepName(tool: string): string {
  return tool.trim().replace(/^mcp__[^_]+__/, "");
}

/**
 * Fold a conversation's events into the state of one run: its text (`dx`
 * deltas after its `rl started`, or its final `fr` messages when longer), the
 * agent's own tool calls (`ts`), its credits (`cq`) and how it ended (`rl`).
 */
export async function readRun(events: AsyncIterable<SseEvent>, options: ReadRunOptions = {}): Promise<RunState> {
  const now = options.now ?? Date.now;
  const caughtUpMs = options.caughtUpMs ?? CAUGHT_UP_MS;
  const snapshotMs = options.snapshotMs ?? SNAPSHOT_MS;
  const idleMs = options.idleMs ?? STREAM_IDLE_MS;
  const fixed = options.messageId ?? null;
  const state: RunState = { messageId: fixed, status: "queued", text: "", steps: [], toolCalls: null, credits: 0, title: null, error: null };
  let streamed = "";
  let finals: string[] = [];
  let started = false;
  let endedAt = 0;
  let costSeen = false;
  let firstAt = 0;
  // Reading a conversation back: the latest message queued (`q`). One whose run hasn't
  // started (a follow-up sent with --background) is the one to report or wait for.
  let queued: string | null = null;

  const iterator = events[Symbol.asyncIterator]();
  // A wait that times out leaves its next() pending; the next wait takes it over, so no event is lost.
  let pending: Promise<IteratorResult<SseEvent>> | null = null;
  const nextEvent = async (ms: number): Promise<IteratorResult<SseEvent> | "timeout"> => {
    pending ??= iterator.next();
    const result = await within(pending, ms);
    if (result !== "timeout") pending = null;
    return result;
  };
  try {
    for (;;) {
      if (options.signal?.aborted) break;
      const ended = state.status === "completed" || state.status === "failed";
      const awaitingQueued = !fixed && queued !== null && queued !== state.messageId;
      // A run this process started is done once it has ended and its charge has come. Reading
      // back, a run that has ended isn't the end: later runs in the history replay after it.
      if (fixed && ended && (costSeen || now() - endedAt >= COST_GRACE_MS)) break;
      if (!fixed && !options.follow && firstAt && now() - firstAt >= snapshotMs) break;
      const wait = fixed && ended
        ? Math.max(0, COST_GRACE_MS - (now() - endedAt))
        : options.follow
          ? (!fixed && ended && !awaitingQueued ? caughtUpMs : idleMs)
          : firstAt
            ? Math.min(caughtUpMs, Math.max(0, snapshotMs - (now() - firstAt)))
            : Math.max(caughtUpMs, FIRST_EVENT_MS);
      const next = await nextEvent(wait);
      if (next === "timeout") {
        const done = !options.follow || (fixed ? ended : ended && !awaitingQueued);
        if (done) break;
        if (options.lastActivity && now() - options.lastActivity() < idleMs) continue;
        state.error = { code: "stream_idle", message: `No event or keep-alive from the agent runtime for ${Math.round(idleMs / 1000)} s.` };
        break;
      }
      if (next.done) {
        // Under --wait the stream only ends once it can't be had again (eventsResuming).
        if (options.follow && !(fixed ? ended : ended && !awaitingQueued)) {
          state.error ??= { code: "stream_closed", message: "The agent runtime's event stream ended before the run did." };
        }
        break;
      }
      firstAt ||= now();
      const ev = next.value;
      let d: any;
      try { d = JSON.parse(ev.data); } catch { continue; }
      if (!d || typeof d !== "object") continue;
      switch (ev.event) {
        case "rl": {
          const mid = typeof d.mid === "string" ? d.mid : null;
          if (d.st === "started") {
            if (fixed && mid !== fixed) break;
            if (!fixed && mid !== state.messageId) {
              // A later run: the state follows the latest one.
              state.messageId = mid;
              streamed = "";
              finals = [];
              state.steps = [];
              state.credits = 0;
              state.toolCalls = null;
              state.error = null;
              costSeen = false;
            }
            started = true;
            state.status = "in_progress";
          } else if ((d.st === "ok" || d.st === "fail") && mid === state.messageId) {
            state.status = d.st === "ok" ? "completed" : "failed";
            if (typeof d.tc === "number") state.toolCalls = d.tc;
            if (d.st === "fail") state.error = { code: d.code ?? state.error?.code, message: d.err ?? state.error?.message };
            endedAt = now();
          }
          break;
        }
        case "dx":
          if (started && typeof d.t === "string" && d.t) {
            streamed += d.t;
            options.onText?.(d.t);
          }
          break;
        case "fr":
          if (state.messageId && String(d.mid ?? "").startsWith(state.messageId) && typeof d.content === "string") finals.push(d.content);
          break;
        case "ts":
          if (started && typeof d.tn === "string" && d.tn.trim()) {
            const step = { tool: stepName(d.tn), detail: typeof d.d === "string" ? d.d.replace(/\s+/g, " ").trim() : "" };
            state.steps.push(step);
            options.onStep?.(step);
          }
          break;
        case "cq":
          if (state.messageId && d.r === state.messageId && typeof d.d === "number" && Number.isFinite(d.d)) {
            state.credits = Math.round((state.credits + d.d) * 1e6) / 1e6;
            if (d.t !== state.messageId) costSeen = true;
          }
          break;
        case "ti":
          if (typeof d.t === "string" && d.t.trim()) state.title = d.t.trim();
          else if (typeof d.title === "string" && d.title.trim()) state.title = d.title.trim();
          break;
        case "q":
          if (!fixed && typeof d.mid === "string" && d.mid) queued = d.mid;
          break;
        case "error":
          if (!d.mid || d.mid === state.messageId) state.error = { code: d.code, message: d.err };
          break;
      }
    }
  } finally {
    // Not awaited: a generator still waiting on the stream finishes only when the caller aborts it.
    void iterator.return?.(undefined)?.catch(() => {});
  }
  if (!fixed && queued !== null && queued !== state.messageId) {
    // The latest message's run hasn't started: it is the one the task is on.
    return { messageId: queued, status: "queued", text: "", steps: [], toolCalls: null, credits: 0, title: state.title, error: null };
  }
  const final = finals.join("\n\n");
  state.text = final.length > streamed.length ? final : streamed;
  return state;
}

async function within<T>(promise: Promise<T>, ms: number): Promise<T | "timeout"> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<"timeout">((resolve) => { timer = setTimeout(() => resolve("timeout"), ms); });
  try {
    return await Promise.race([promise, timeout]);
  } finally {
    clearTimeout(timer);
  }
}
