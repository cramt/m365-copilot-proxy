import WebSocket from "ws";
import { randomBytes, randomUUID } from "node:crypto";
import { appendFileSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { getTokenForScope, LOGIN_USER_AGENT } from "./auth.js";
import { envFlag } from "./env-flags.js";
import { createLogger, fileLoggingEnabled, trunc, FRAME_DIR } from "./log.js";

const log = createLogger("augloop");

// --- AugLoop: the service behind the Office apps' Copilot panes ---------------
//
// The Copilot pane of an Office app for the web doesn't use Chathub. The
// app's editor holds a session with AugLoop, Office's service for in-document
// features, over one WebSocket, and the pane's agent takes its signals and
// answers in annotations there (docs/m365-copilot-api.md §15). This file is that
// session, kept the way Word's web client keeps it:
//
// - one socket to the main endpoint, which names the session (`sessionKey`,
//   `origin`, an anonymous token, the session's slice);
// - an Entra ID token sent to the session in a `TokenProvisionMessage`, and a
//   new one 4 minutes before it expires;
// - one `AnnotationActivationMessage` per annotation type the client reads;
// - `~` both ways every 30 s;
// - after the socket closes, a session init on the slice with the session's key,
//   origin and anonymous token, which finds the same session again.

/** The scope of AugLoop's token. The proxy's MSAL client gets it silently, as it gets Chathub's. */
export const AUGLOOP_SCOPE = "https://augloop.office.com/v2/.default";

/** The main endpoint: the one that Word's web client connects to (2026-12-21). Excel's web client connected to it in one page load and to `wss://augloop.office.com/` in another, two minutes later (2026-12-27), and the proxy's session for Excel opens on either. M365_AUGLOOP_URL replaces it (a local server, in tests). */
const MAIN_ENDPOINT = "wss://augloop.svc.cloud.microsoft/";

const SESSION = "AugLoop_Session_Protocol_";
const MESSAGE = [`${SESSION}Message`];

const CONNECT_TIMEOUT_MS = 30_000;
/** How long the answers to the annotation activations are waited for; they came 0.24 s after them (2026-12-21). */
const ACTIVATION_TIMEOUT_MS = 10_000;
const KEEPALIVE_MS = 30_000;
/** A socket on which nothing has come for this long, not even the keepalive's answer, is terminated. */
const SILENT_SOCKET_MS = 3 * KEEPALIVE_MS;
/** The connection closes itself this long after its last turn. The server closes a socket 20 minutes
 *  after the client's last message, and keepalives don't count; it also closed one 75 minutes after it
 *  was opened, whatever the client had sent (docs/hypotheses.md §78). */
const IDLE_CLOSE_MS = 10 * 60_000;
// Word's client sends the session a new token 4 minutes before the one it has
// expires; when a token comes with less than that left it asks again in 30 s,
// at most 3 times in a row.
const TOKEN_REFRESH_LEAD_MS = 4 * 60_000;
const TOKEN_REFRESH_RETRY_MS = 30_000;
const TOKEN_REFRESH_RETRIES = 3;
// A session whose socket closed is connected to again this many times, 1 s and
// then 2 s apart. A socket that closes within a minute of a reconnect counts too.
// A session's first connect is tried as often: the main endpoint answered three
// with HTTP 504 after 16 s (2026-12-21 and 22), and the next one opened each time.
const RECONNECT_ATTEMPTS = 3;
const RECONNECT_DELAY_MS = 1_000;
const RECONNECT_STABLE_MS = 60_000;
// While something depends on the session (reconnectAttempts), it is tried this
// many times, each wait twice the one before and at most half a minute: two and a
// half minutes of waits in all. A connect that gets no answer takes
// CONNECT_TIMEOUT_MS more. A turn that has begun goes on on the server without its
// client: after 61 and 122 s with no socket its whole reply came on the new one
// (2026-12-23, docs/hypotheses.md §78 F233).
const RECONNECT_ATTEMPTS_NEEDED = 10;
const RECONNECT_MAX_DELAY_MS = 30_000;

export type Json = Record<string, any>;

/** An AugLoop type header (`H_`): the type and its base types. */
export function typeHeader(type: string, bases: readonly string[] = MESSAGE): { T_: string; B_: string[] } {
  return { T_: type, B_: [...bases] };
}

/** The prefix of the session protocol's message types. */
export const SESSION_PROTOCOL = SESSION;

/** The type of the item a workflow's failure comes as, in place of an annotation. */
export const APOLOGY = "AugLoop_Core_Apology";

// Why a workflow failed a signal: the apology's `errorCode`, an index into this
// list. Seen on 2026-12-21: 0 for a chat signal with a field the workflow doesn't
// have, 3 for a chat signal and for a permissions signal of one session, 10 to
// 12 s after each, and 9 for a chat signal that the proxy had cancelled.
const APOLOGY_REASONS: readonly string[] = [
  "LambdaExecutionUnhandledError",
  "LambdaExecutionError",
  "WorkflowExecutionTimeout",
  "NetworkError",
  "SignalNotGotToExecution",
  "RequestTruncated",
  "WorkflowWrongAnnotationType",
  "SequenceOutOfOrder",
  "WorkflowExecutionThrottled",
  "WorkflowExecutionCancelled",
  "NetworkTimeoutOrWorkflowIsBusy",
  "RequiredTokenNotAvailable",
  "InvalidInputQuantityForSingleItemWorkflow",
  "ExceededRequestSizeLimit",
  "UnknownAnnotationParent",
  "AnnotationsNotArray",
  "UnexpectedOutput",
  "MixedOutput",
  "OutputIsNotAnnotation",
  "UnexpectedError",
  "WorkflowNotActivated",
];

/** The name of an apology's `errorCode` (`NetworkError` for 3), or the code itself for one the list doesn't have. */
export function apologyReason(errorCode: unknown): string {
  return (typeof errorCode === "number" ? APOLOGY_REASONS[errorCode] : undefined) ?? String(errorCode ?? "unknown");
}

/** What a session tells the server about its client. */
export interface AugLoopClient {
  /** `clientMetadata.appName`. */
  appName: string;
  appVersion: string;
  runtimeVersion: string;
  /** The page the app's session runs in: the WebSocket's Origin. */
  origin: string;
  /** The session's flights (`clientMetadata.flights`), each `name:value`. */
  flights: readonly string[];
  /** The annotation types the session reads or answers. */
  annotations: readonly string[];
  /** Those whose failures the server reports as apologies (`sendApologies`). */
  apologies: readonly string[];
}

export interface AugLoopOpenOptions {
  client: AugLoopClient;
  /** A token for AUGLOOP_SCOPE; called again for each refresh. Defaults to getTokenForScope. */
  getToken?: () => Promise<string>;
  signal?: AbortSignal;
  /** Gets every frame but the keepalives, without its tokens (redactFrame): for probes that keep them. */
  onFrame?: (dir: "send" | "recv", frame: string) => void;
}

async function defaultToken(): Promise<string> {
  const token = await getTokenForScope([AUGLOOP_SCOPE]);
  if (!token) throw new Error("No token for AugLoop, the service behind the Office apps' Copilot agents. Sign in again, or take the apps' backends (word, excel) out of M365_BACKENDS.");
  return token;
}

/** The main endpoint: M365_AUGLOOP_URL, or the apps' own. */
function mainEndpoint(): string {
  return process.env.M365_AUGLOOP_URL?.trim() || MAIN_ENDPOINT;
}

/**
 * When to send the session its next token: `TOKEN_REFRESH_LEAD_MS` before the
 * one it has expires (`expirationSeconds`, from the server's answer). A token
 * that came with less left is asked for again in `TOKEN_REFRESH_RETRY_MS`, and
 * null once that happened `TOKEN_REFRESH_RETRIES` times in a row.
 */
export function tokenRefreshDelay(expirationSeconds: number, retries: number): { delayMs: number; retries: number } | null {
  const lead = expirationSeconds * 1000 - TOKEN_REFRESH_LEAD_MS;
  if (lead > 0) return { delayMs: lead, retries: 0 };
  return retries < TOKEN_REFRESH_RETRIES ? { delayMs: TOKEN_REFRESH_RETRY_MS, retries: retries + 1 } : null;
}

// --- Frames in the debug log and the frame dumps -------------------------------

const DUMP_FRAMES = envFlag("M365_DUMP_FRAMES");
const TOKEN = /eyJ[A-Za-z0-9_-]{10,}(?:\.[A-Za-z0-9_-]*){0,4}/g;
/** The fields that carry a session's tokens, whatever form these have. */
const TOKEN_FIELD = /("(?:authToken|anonymousToken)"\s*:\s*")([^"]+)/g;

/** A frame without its tokens: the Entra ID token it sends, the session's anonymous token. */
export function redactFrame(raw: string): string {
  return raw
    .replace(TOKEN_FIELD, (_m, field: string, token: string) => `${field}<token:${token.length}>`)
    .replace(TOKEN, (m) => `<token:${m.length}>`);
}

function dumpFrame(file: string, dir: "send" | "recv", raw: string): void {
  if (!DUMP_FRAMES) return;
  try {
    mkdirSync(FRAME_DIR, { recursive: true });
    let frame: unknown = redactFrame(raw);
    try {
      frame = JSON.parse(frame as string);
    } catch {
      // kept as text
    }
    appendFileSync(join(FRAME_DIR, `${file}.ndjson`), JSON.stringify({ t: Date.now(), dir, frame }) + "\n");
  } catch {
    // best effort
  }
}

/** Where the debug log cuts each string of a frame. */
const LOG_STRING_CHARS = 500;

/**
 * A frame as the debug log shows it: without its tokens, and with each string
 * over 500 characters cut to its first 500 and its length. An annotation's
 * status and message ID come after its text, so cutting the frame itself at
 * 500 characters, as the other transports' lines are cut, would lose them.
 * M365_TRACE keeps every string whole.
 */
export function frameForLog(raw: string): string {
  const frame = redactFrame(raw);
  if (trunc(frame, LOG_STRING_CHARS) === frame) return frame;
  try {
    return JSON.stringify(JSON.parse(frame), (_key, v: unknown) =>
      typeof v === "string" && v.length > LOG_STRING_CHARS ? `${v.slice(0, LOG_STRING_CHARS)}…<${v.length} chars>` : v);
  } catch {
    return trunc(frame, LOG_STRING_CHARS);
  }
}

// --- Connection ---------------------------------------------------------------------

interface Socket {
  ws: WebSocket;
  send(obj: Json | string): void;
  /** When anything last came on the socket, the keepalive's answer included. */
  heardAt: number;
}

/** What the main endpoint said of the session, and what a reconnect needs of it. */
interface SessionInfo {
  sessionKey: string;
  origin: string;
  sliceUrl: string;
  anonymousToken: string;
  /** When the anonymous token expires (ms). */
  anonymousTokenExpiresAt: number;
}

export type AugLoopListener = (message: Json) => void;

/** One AugLoop session and its socket. */
export class AugLoopConnection {
  /** `clientMetadata.sessionId`, and the document session's ID. */
  readonly sessionId = randomUUID();
  private readonly baseCv = randomBytes(16).toString("base64").replace(/=+$/, "").slice(0, 22);
  private readonly dumpId = `augloop-${this.sessionId}`;
  private readonly getToken: () => Promise<string>;
  private msgN = 0;
  private cvN = 0;
  private ctxN = 0;
  private respN = 0;
  private socket: Socket | null = null;
  private session: SessionInfo | null = null;
  private listeners = new Set<AugLoopListener>();
  private closeListeners = new Set<() => void>();
  private keepalive: ReturnType<typeof setInterval> | null = null;
  private idleTimer: ReturnType<typeof setTimeout> | null = null;
  private refreshTimer: ReturnType<typeof setTimeout> | null = null;
  private refreshRetries = 0;
  /** Turns going on over the connection (hold): while there is one, it isn't idle. */
  private held = 0;
  private ready = false;
  private closed = false;
  private reconnecting = false;
  private reconnectedAt = 0;
  private unstableDrops = 0;
  /** What was sent while no socket was open, for the new one. */
  private queued: Json[] = [];
  /**
   * The cancels and the answers to workflows that the server hasn't answered yet,
   * by message ID. A socket that closes can have lost them, so the new one gets them
   * again. A signal isn't among them: sent twice, it can start two turns.
   */
  private readonly unanswered = new Map<string, Json>();
  /** When the session's Entra ID token expires (ms). */
  tokenExpiresAt = 0;

  private constructor(
    readonly client: AugLoopClient,
    getToken: (() => Promise<string>) | undefined,
    private readonly onFrame?: (dir: "send" | "recv", frame: string) => void,
  ) {
    this.getToken = getToken ?? defaultToken;
  }

  /** Open a session: resolves once the server has taken the token and the annotations are activated. An abort before that closes it. */
  static async open(opts: AugLoopOpenOptions): Promise<AugLoopConnection> {
    const c = new AugLoopConnection(opts.client, opts.getToken, opts.onFrame);
    const onAbort = () => c.close();
    opts.signal?.addEventListener("abort", onAbort, { once: true });
    try {
      await c.connect(opts.signal);
      return c;
    } catch (err) {
      c.close();
      throw opts.signal?.aborted ? new DOMException("Aborted", "AbortError") : err;
    } finally {
      opts.signal?.removeEventListener("abort", onAbort);
    }
  }

  /** Whether the session can take a message now (a socket being reconnected counts: what is sent waits for it). */
  get alive(): boolean {
    return !this.closed && (this.reconnecting || this.socket?.ws.readyState === WebSocket.OPEN);
  }

  /** Since when the session has had its present socket: 0 for its first one, null while it has none. */
  get connectedSince(): number | null {
    return this.reconnecting || this.socket?.ws.readyState !== WebSocket.OPEN ? null : this.reconnectedAt;
  }

  /** The session's key, once the main endpoint has named it. */
  get sessionKey(): string | null {
    return this.session?.sessionKey ?? null;
  }

  /** Whether the session's anonymous token, which a reconnect needs, runs out within `marginMs`. */
  anonymousTokenExpiresWithin(marginMs: number): boolean {
    return !this.session || Date.now() > this.session.anonymousTokenExpiresAt - marginMs;
  }

  nextMessageId(): string { return `c${++this.msgN}`; }
  nextCv(): string { return `${this.baseCv}.${++this.cvN}`; }
  nextContextId(): string { return `C${++this.ctxN}`; }

  private clientMetadata(): Json {
    const { appName, appVersion, runtimeVersion, flights } = this.client;
    return {
      appName,
      appPlatform: "Web",
      appVersion,
      uiLanguage: "en-US",
      releaseAudienceGroup: "Production",
      releaseChannel: null,
      releaseFork: null,
      sessionId: this.sessionId,
      flights: flights.map((f) => `${f};`).join(""),
      privateMode: null,
      disabledServiceGroups: null,
      userSystemTimezone: Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC",
      isClientTelemetrySampled: false,
      runtimeVersion,
      docSessionId: this.sessionId,
    };
  }

  /** A session init: the first one names nothing, a reconnect's names the session and carries its anonymous token. */
  private sessionInit(session: SessionInfo | null): Json {
    return {
      protocolVersion: 2,
      clientMetadata: this.clientMetadata(),
      ...(session ? { sessionKey: session.sessionKey, origin: session.origin, authToken: session.anonymousToken } : {}),
      extensionConfigs: [],
      returnWorkflowInputTypes: false,
      enableRemoteExecutionNotification: false,
      createBlobStorageContainer: false,
      H_: typeHeader(`${SESSION}SessionInitMessage`),
    };
  }

  private openSocket(url: string, signal?: AbortSignal): Promise<Socket> {
    return new Promise((resolve, reject) => {
      const ws = new WebSocket(url, {
        headers: { Origin: this.client.origin, "User-Agent": LOGIN_USER_AGENT, "Accept-Language": "en-US,en;q=0.9", "Cache-Control": "no-cache", Pragma: "no-cache" },
        perMessageDeflate: false,
      });
      let settled = false;
      const settle = (err?: Error) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        signal?.removeEventListener("abort", onAbort);
        this.closeListeners.delete(onAbort);
        if (err) {
          try { ws.terminate(); } catch {}
          reject(err);
        } else resolve(socket);
      };
      const timer = setTimeout(() => settle(new Error(`AugLoop: no connection to ${new URL(url).host} in ${CONNECT_TIMEOUT_MS / 1000} s`)), CONNECT_TIMEOUT_MS);
      const onAbort = () => settle(new DOMException("Aborted", "AbortError") as unknown as Error);
      // Before anything can end the socket: ending one that is still connecting emits an error.
      ws.on("error", (err) => {
        if (!settled) log.info(`AugLoop WebSocket error: ${err.message}`);
        settle(new Error(`AugLoop WebSocket error: ${err.message}`));
      });
      if (signal?.aborted) { onAbort(); return; }
      signal?.addEventListener("abort", onAbort, { once: true });
      this.closeListeners.add(onAbort);
      const socket: Socket = {
        ws,
        heardAt: Date.now(),
        send: (obj) => {
          const raw = typeof obj === "string" ? obj : JSON.stringify(obj);
          if (raw !== "~") {
            dumpFrame(this.dumpId, "send", raw);
            if (fileLoggingEnabled()) log.debug("WS send:", frameForLog(raw));
            this.onFrame?.("send", redactFrame(raw));
          }
          ws.send(raw);
        },
      };
      ws.on("open", () => settle());
      ws.on("unexpected-response", (_req, res) => settle(new Error(`AugLoop: HTTP ${res.statusCode} on connect`)));
      ws.on("message", (data: WebSocket.RawData, isBinary: boolean) => {
        socket.heardAt = Date.now();
        let raw = Buffer.isBuffer(data) ? data : Array.isArray(data) ? Buffer.concat(data) : Buffer.from(data);
        // A binary frame carries the same JSON after a type byte (3) and a 4-byte length.
        if (isBinary) raw = raw[0] === 3 ? raw.subarray(5) : Buffer.alloc(0);
        const text = raw.toString("utf8");
        if (!text || text === "~") return;
        dumpFrame(this.dumpId, "recv", text);
        if (fileLoggingEnabled()) log.debug("WS recv:", frameForLog(text));
        this.onFrame?.("recv", redactFrame(text));
        let m: Json;
        try {
          m = JSON.parse(text);
        } catch {
          return;
        }
        // A frame that is JSON and no object (`null`, a number) is no message.
        if (!m || typeof m !== "object") return;
        if (socket === this.socket) this.dispatch(m);
      });
    });
  }

  private dispatch(m: Json): void {
    const type: string = m.H_?.T_ ?? "";
    this.unanswered.delete(m.messageId);
    // The server's own messages (`s…` IDs) get a Response, as Word's client sends.
    if (typeof m.messageId === "string" && m.messageId.startsWith("s") && !/Response$/.test(type)) {
      try { this.socket?.send({ H_: typeHeader(`${SESSION}Response`, []), messageId: m.messageId }); } catch {}
    }
    if (type === `${SESSION}ErrorResponse`) log.info(`AugLoop refused ${m.messageId ?? "a message"}: ${m.code ?? ""} ${m.error ?? ""}`.trim());
    for (const l of [...this.listeners]) {
      try { l(m); } catch (err: any) { log.info(`AugLoop listener failed: ${err?.message ?? err}`); }
    }
  }

  /** The answer to the message `messageId`, or a rejection when it is an error, doesn't come, or the connection closes. */
  private answerTo(messageId: string, what: string, ms = CONNECT_TIMEOUT_MS): Promise<Json> {
    return new Promise((resolve, reject) => {
      const done = (err: Error | null, m?: Json) => {
        clearTimeout(timer);
        this.listeners.delete(onMessage);
        this.closeListeners.delete(onClose);
        if (err) reject(err); else resolve(m!);
      };
      const timer = setTimeout(() => done(new Error(`AugLoop: no ${what} in ${ms / 1000} s`)), ms);
      const onMessage: AugLoopListener = (m) => {
        if (m.messageId !== messageId) return;
        if (m.H_?.T_ === `${SESSION}ErrorResponse` || m.error) done(new Error(`AugLoop: ${what} refused (${[m.code, m.error].filter((v) => v !== undefined && v !== "").join(" ")})`));
        else done(null, m);
      };
      const onClose = () => done(new Error(`AugLoop: the connection closed while waiting for ${what}`));
      this.listeners.add(onMessage);
      this.closeListeners.add(onClose);
    });
  }

  private async connect(signal?: AbortSignal): Promise<void> {
    const token = await this.getToken();
    const s = await this.openMain(signal);
    if (this.closed) { s.ws.close(); throw new Error("AugLoop: the connection closed"); }
    this.attach(s);
    const init = await this.initSession(null);
    this.takeSession(init);
    await this.provisionToken(token);
    await this.activate();
    if (this.closed) throw new Error("AugLoop: the connection closed");
    this.keepalive = setInterval(() => this.beat(), KEEPALIVE_MS);
    this.keepalive.unref?.();
    this.ready = true;
    this.touch();
    log.info(`AugLoop session ready (${this.client.appName}, ${this.client.flights.length} flights): key ${this.session!.sessionKey}, token for ${Math.round((this.tokenExpiresAt - Date.now()) / 60_000)} min`);
  }

  /** A socket to the main endpoint; a connect that fails is tried again, RECONNECT_ATTEMPTS times in all. */
  private async openMain(signal?: AbortSignal): Promise<Socket> {
    for (let attempt = 1; ; attempt++) {
      try {
        return await this.openSocket(mainEndpoint(), signal);
      } catch (err: any) {
        if (attempt >= RECONNECT_ATTEMPTS || this.closed || signal?.aborted) throw err;
        log.info(`AugLoop: connect ${attempt} failed (${err?.message ?? err}) — trying again`);
        await this.pause(RECONNECT_DELAY_MS * 2 ** (attempt - 1));
        if (this.closed) throw err;
      }
    }
  }

  /** Wait `ms`, or until the connection is closed. */
  private pause(ms: number): Promise<void> {
    return new Promise((resolve) => {
      const done = () => {
        clearTimeout(timer);
        this.closeListeners.delete(done);
        resolve();
      };
      const timer = setTimeout(done, ms);
      this.closeListeners.add(done);
    });
  }

  private attach(s: Socket): void {
    this.socket = s;
    s.ws.on("close", (code) => this.socketClosed(s, code));
  }

  /** Send the session init on the current socket and return its answer. */
  private async initSession(session: SessionInfo | null): Promise<Json> {
    const messageId = this.nextMessageId();
    const answer = this.answerTo(messageId, "SessionInitResponse");
    answer.catch(() => {});
    this.socket!.send("~");
    this.socket!.send({ ...this.sessionInit(session), cv: this.nextCv(), messageId });
    return answer;
  }

  private takeSession(init: Json): void {
    if (typeof init.sessionKey !== "string" || typeof init.anonymousToken !== "string") throw new Error("AugLoop: the session init's answer names no session");
    const seconds = Number(init.tokenExpirationSeconds) || 24 * 3600;
    this.session = {
      sessionKey: init.sessionKey,
      origin: String(init.origin ?? ""),
      // A main endpoint that names no slice is reconnected to itself.
      sliceUrl: typeof init.sliceUrl === "string" && init.sliceUrl ? init.sliceUrl : mainEndpoint(),
      anonymousToken: init.anonymousToken,
      anonymousTokenExpiresAt: Date.now() + seconds * 1000,
    };
  }

  /**
   * Activate the annotation types the client reads or answers, one message
   * each, and wait for the server's answer to each: an app's client activates
   * them when its editor loads, long before its pane sends a signal, so no
   * signal of the proxy's goes ahead of them either. An answer that doesn't
   * come in ACTIVATION_TIMEOUT_MS isn't waited for.
   */
  private async activate(): Promise<void> {
    let n = 0;
    const answers: Promise<unknown>[] = [];
    for (const type of this.client.annotations) {
      const messageId = this.nextMessageId();
      answers.push(this.answerTo(messageId, `answer to the activation of ${type}`, ACTIVATION_TIMEOUT_MS).catch((err: Error) => {
        if (!this.closed) log.info(err.message);
      }));
      this.socket?.send({
        annotationType: type,
        token: `${type}-${++n}`,
        ignoreExistingAnnotations: false,
        sendStateUpdates: false,
        returnAnnotationDoesNotExist: true,
        sendApologies: this.client.apologies.includes(type),
        H_: typeHeader(`${SESSION}AnnotationActivationMessage`),
        cv: this.nextCv(),
        messageId,
      });
    }
    await Promise.all(answers);
  }

  private beat(): void {
    const s = this.socket;
    if (!s || this.closed || this.reconnecting) return;
    if (Date.now() - s.heardAt > SILENT_SOCKET_MS) {
      log.info(`AugLoop: nothing from the server for ${Math.round((Date.now() - s.heardAt) / 1000)} s — terminating the socket`);
      try { s.ws.terminate(); } catch {}
      return;
    }
    try { s.send("~"); } catch {}
  }

  private socketClosed(s: Socket, code: number): void {
    if (this.closed || s !== this.socket) return;
    log.info(`AugLoop socket closed (${code})`);
    if (this.reconnecting) return; // a reconnect's own socket: that attempt fails
    if (!this.ready || !this.session) { this.close(); return; }
    // A socket that closes again soon after a reconnect counts toward giving up.
    this.unstableDrops = Date.now() - this.reconnectedAt < RECONNECT_STABLE_MS ? this.unstableDrops + 1 : 0;
    if (this.unstableDrops >= this.reconnectAttempts()) {
      log.info("AugLoop: the socket closed soon after each reconnect — closing the connection");
      this.close();
      return;
    }
    void this.reconnect();
  }

  /**
   * Connect to the session again after its socket closed, as Word's client
   * does: a session init on the session's slice with its key, origin and
   * anonymous token; the Entra ID token again unless the answer says the
   * session still has one; the annotations activated again. What the client
   * sends meanwhile waits for the new socket, which also gets what the server
   * may have lost with the old one (`unanswered`). A slice that no longer has the
   * session, or a session that isn't reached in the tries it gets
   * (reconnectAttempts), closes the connection.
   */
  private async reconnect(): Promise<void> {
    if (this.reconnecting) return;
    this.reconnecting = true;
    try {
      // From the second new socket in a row that closed soon, with the wait that a failed connect gets.
      if (this.unstableDrops > 1) await this.pause(Math.min(RECONNECT_DELAY_MS * 2 ** (this.unstableDrops - 2), RECONNECT_MAX_DELAY_MS));
      for (let attempt = 1; attempt <= this.reconnectAttempts(); attempt++) {
        if (attempt > 1) await this.pause(Math.min(RECONNECT_DELAY_MS * 2 ** (attempt - 2), RECONNECT_MAX_DELAY_MS));
        if (this.closed) return;
        const session = this.session!;
        try {
          const s = await this.openSocket(session.sliceUrl);
          if (this.closed) { s.ws.close(); return; }
          this.attach(s);
          const dropped = new Promise<never>((_, reject) => s.ws.once("close", (code) => reject(new Error(`the socket closed (${code})`))));
          dropped.catch(() => {});
          const r = await Promise.race([this.initSession(session), dropped]);
          if (r.forceReconnect || (r.sessionKey && r.sessionKey !== session.sessionKey)) {
            log.info("AugLoop: the slice no longer has the session — closing the connection");
            break;
          }
          if (typeof r.anonymousToken === "string" && r.anonymousToken) this.takeSession({ ...r, sliceUrl: r.sliceUrl ?? session.sliceUrl });
          if (r.existingTokenProvisionResponse?.tokenType !== 1) await Promise.race([this.provisionToken(await this.getToken()), dropped]);
          await Promise.race([this.activate(), dropped]);
          this.reconnectedAt = Date.now();
          this.reconnecting = false;
          log.info(`AugLoop: connected to the session again${attempt > 1 ? ` (attempt ${attempt})` : ""}`);
          const waiting = [...[...this.unanswered.values()].filter((m) => !this.queued.includes(m)), ...this.queued];
          this.queued = [];
          for (const m of waiting) this.send(m); // back into the queue if this socket is closing already
          return;
        } catch (err: any) {
          if (this.closed) return;
          log.info(`AugLoop: reconnect ${attempt} failed (${err?.message ?? err})`);
          try { this.socket?.ws.terminate(); } catch {}
        }
      }
      this.close();
    } finally {
      this.reconnecting = false;
    }
  }

  /** How often a session whose socket closed is tried: more often while a turn goes on in it, or it
   *  has a message still to get. */
  private reconnectAttempts(): number {
    return this.held > 0 || this.queued.length > 0 || this.unanswered.size > 0 ? RECONNECT_ATTEMPTS_NEEDED : RECONNECT_ATTEMPTS;
  }

  /** Send the session a (new) Entra ID token; resolves once the server has taken it. */
  async provisionToken(token: string): Promise<void> {
    if (this.closed || !this.socket) throw new Error("AugLoop: not connected");
    const messageId = this.nextMessageId();
    const answer = this.answerTo(messageId, "TokenProvisionResponse");
    answer.catch(() => {});
    this.socket.send({ authToken: token, version: 1, H_: typeHeader(`${SESSION}TokenProvisionMessage`), cv: this.nextCv(), messageId });
    const r = await answer;
    if (r.H_?.T_ !== `${SESSION}TokenProvisionResponse`) throw new Error(`AugLoop: the token wasn't taken (${r.H_?.T_ ?? "no answer type"})`);
    const seconds = Number(r.tokenExpirationSeconds) || 3600;
    this.tokenExpiresAt = Date.now() + seconds * 1000;
    this.scheduleRefresh(seconds);
  }

  private scheduleRefresh(expirationSeconds: number): void {
    if (this.refreshTimer) clearTimeout(this.refreshTimer);
    this.refreshTimer = null;
    if (this.closed) return;
    const next = tokenRefreshDelay(expirationSeconds, this.refreshRetries);
    if (!next) {
      log.info(`AugLoop: the session's token has ${expirationSeconds} s left after ${TOKEN_REFRESH_RETRIES} retries — no more refreshes`);
      return;
    }
    this.refreshRetries = next.retries;
    this.refreshTimer = setTimeout(() => void this.refreshToken(), next.delayMs);
    this.refreshTimer.unref?.();
  }

  private async refreshToken(): Promise<void> {
    this.refreshTimer = null;
    if (this.closed) return;
    if (this.reconnecting) {
      this.refreshTimer = setTimeout(() => void this.refreshToken(), TOKEN_REFRESH_RETRY_MS);
      this.refreshTimer.unref?.();
      return;
    }
    try {
      await this.provisionToken(await this.getToken());
      log.info(`AugLoop: sent the session a new token, for ${Math.round((this.tokenExpiresAt - Date.now()) / 60_000)} min`);
    } catch (err: any) {
      if (this.closed) return;
      log.info(`AugLoop: token refresh failed (${err?.message ?? err})`);
      this.scheduleRefresh(Math.max(0, Math.round((this.tokenExpiresAt - Date.now()) / 1000)));
    }
  }

  /**
   * Send a message; while the socket is being reconnected it waits for the new
   * one. So does one sent while the socket is closing: a closing socket takes
   * nothing more and reports no error, and its close starts the reconnect.
   */
  send(obj: Json): void {
    if (this.closed || !this.socket) throw new Error("AugLoop: not connected");
    if (this.reconnecting || this.socket.ws.readyState !== WebSocket.OPEN) { this.queued.push(obj); return; }
    this.socket.send(obj);
  }

  /** Send a message that the new socket gets again when this one closes before the server has answered it. */
  private sendUntilAnswered(obj: Json): void {
    this.unanswered.set(obj.messageId, obj);
    this.send(obj);
  }

  /**
   * Send one signal, the way a client asks a workflow for something: a
   * `SyncMessage` with one `SignalOperation` whose item is the signal's body.
   * Returns the message's ID (an `ErrorResponse` names it) and the item's ID
   * (cancelSignal names it).
   */
  signal(type: string, bases: readonly string[], body: Json, itemId: string = randomUUID()): { messageId: string; itemId: string } {
    const messageId = this.nextMessageId();
    this.send({
      cv: this.nextCv(),
      ops: [{
        parentPath: ["Signal", type],
        items: [{ id: itemId, body: { ...body, H_: typeHeader(type, bases) }, contextId: this.nextContextId() }],
        H_: typeHeader("AugLoop_Signals_SignalOperation", ["AugLoop_Core_Operation"]),
      }],
      H_: typeHeader(`${SESSION}SyncMessage`),
      messageId,
    });
    return { messageId, itemId };
  }

  /** Take back a message that still waits for a new socket (send). False when it has gone out. */
  withdraw(messageId: string): boolean {
    const i = this.queued.findIndex((m) => m.messageId === messageId);
    if (i >= 0) this.queued.splice(i, 1);
    return i >= 0;
  }

  /**
   * Stop the workflow a signal started, as the pane's Stop button does: AugLoop's
   * own cancel, by the signal's item ID. The server takes one for a signal, and
   * one that comes before the workflow's first annotation stops nothing
   * (docs/hypotheses.md §78 F232).
   */
  cancelSignal(type: string, itemId: string): void {
    this.sendUntilAnswered({
      cv: this.nextCv(),
      ops: [{ parentPath: ["Signal", type], items: [{ id: itemId }], H_: typeHeader("AugLoop_Core_CancelSignalTriggeredWorkflowExecutionOperation", ["AugLoop_Core_Operation"]) }],
      H_: typeHeader(`${SESSION}SyncMessage`),
      messageId: this.nextMessageId(),
    });
  }

  /** Answer a request a workflow made of the client (`workflowExecutionCorrelation` names it). */
  respond(correlation: { callerMessageId: string; workflowExecutionId: string }, content: Json): void {
    this.sendUntilAnswered({
      workflowExecutionCorrelation: { callerMessageId: correlation.callerMessageId, workflowExecutionId: correlation.workflowExecutionId },
      finalResponse: true,
      content,
      H_: typeHeader(`${SESSION}ExecutionCorrelatedClientResponse`),
      messageId: `cst-1-${this.respN++}`,
      cv: this.nextCv(),
    });
  }

  /** Every message the server sends, until the function returned is called. `onClose` runs once if the connection closes first. */
  listen(onMessage: AugLoopListener, onClose?: () => void): () => void {
    this.listeners.add(onMessage);
    if (onClose) this.closeListeners.add(onClose);
    return () => {
      this.listeners.delete(onMessage);
      if (onClose) this.closeListeners.delete(onClose);
    };
  }

  /**
   * Keep the connection from closing as idle while a turn goes on, however
   * long the server sends nothing. Call the function returned when the turn
   * ends; the idle time counts from then.
   */
  hold(): () => void {
    this.held++;
    this.touch();
    let held = true;
    return () => {
      if (!held) return;
      held = false;
      this.held--;
      this.touch();
    };
  }

  private touch(): void {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    this.idleTimer = null;
    if (this.closed || this.held > 0) return;
    this.idleTimer = setTimeout(() => {
      log.info("AugLoop connection idle — closing");
      this.close();
    }, IDLE_CLOSE_MS);
    this.idleTimer.unref?.();
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    if (this.keepalive) clearInterval(this.keepalive);
    if (this.idleTimer) clearTimeout(this.idleTimer);
    if (this.refreshTimer) clearTimeout(this.refreshTimer);
    try { this.socket?.ws.close(); } catch {}
    const closing = [...this.closeListeners];
    this.listeners.clear();
    this.closeListeners.clear();
    for (const l of closing) {
      try { l(); } catch {}
    }
  }
}
