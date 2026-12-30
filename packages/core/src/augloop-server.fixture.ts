import { createServer, type IncomingHttpHeaders } from "node:http";
import type { AddressInfo } from "node:net";
import { WebSocketServer, type WebSocket } from "ws";

// A local AugLoop for the tests: it answers the session protocol as the real
// service was seen to (docs/m365-copilot-api.md §15), gives each signal to the
// test, and sends what the test tells it to. Its port answers HTTP too: a
// `POST /files` with a token and a well-formed body puts its blobs into the
// store of the session that the request names.

type Json = Record<string, any>;

const SESSION = "AugLoop_Session_Protocol_";
const AGENT = "AugLoop_OfficeAgent_";

/** One request that came on the server's HTTP port: an upload into a session's store. */
export interface FakeUpload {
  method: string;
  path: string;
  /** The request's headers, their names in lower case. */
  headers: IncomingHttpHeaders;
  /** The session that the request names (`x-session-key`). */
  sessionKey: string;
  /** The parts of its `multipart/mixed` body: each part's headers, their names in lower case, and its bytes. */
  parts: Array<{ headers: Record<string, string>; bytes: Buffer }>;
  /** Whether the body is those parts, each as long as its `Content-Length` says, and the closing boundary, and nothing else. */
  wellFormed: boolean;
  /** What it was answered with: the HTTP status, or `reset` for a connection closed without an answer. */
  answered: number | "reset";
}

/**
 * The parts of a `multipart/mixed` body, and whether the body is nothing but
 * them and the closing boundary. A part's bytes are taken by its
 * `Content-Length`, so that they can hold any byte, a line break and the
 * boundary's own text too.
 */
function multipartOf(body: Buffer, boundary: string): Pick<FakeUpload, "parts" | "wellFormed"> {
  const parts: FakeUpload["parts"] = [];
  if (!boundary) return { parts, wellFormed: false };
  const open = Buffer.from(`--${boundary}\r\n`);
  let at = 0;
  while (body.subarray(at, at + open.length).equals(open)) {
    const headEnd = body.indexOf("\r\n\r\n", at);
    if (headEnd < 0) return { parts, wellFormed: false };
    const headers: Record<string, string> = {};
    for (const line of body.toString("latin1", at + open.length, headEnd).split("\r\n")) {
      const colon = line.indexOf(":");
      if (colon < 0) return { parts, wellFormed: false };
      headers[line.slice(0, colon).trim().toLowerCase()] = line.slice(colon + 1).trim();
    }
    const from = headEnd + 4;
    const length = /^\d+$/.test(headers["content-length"] ?? "") ? Number(headers["content-length"]) : -1;
    if (length < 0 || body.toString("latin1", from + length, from + length + 2) !== "\r\n") return { parts, wellFormed: false };
    parts.push({ headers, bytes: Buffer.from(body.subarray(from, from + length)) });
    at = from + length + 2;
  }
  const rest = body.toString("latin1", at);
  return { parts, wellFormed: rest === `--${boundary}--` || rest === `--${boundary}--\r\n` };
}

export interface FakeAugLoop {
  /**
   * The endpoint, for M365_AUGLOOP_URL. The answer to a session init names the
   * session's slice at `<url>slice`: with another server's address here, the
   * session's slice is on that server.
   */
  url: string;
  /** The path each socket was opened on, in order: `/` is the main endpoint, `/slice` the session's slice. */
  paths: string[];
  /** Every JSON message the client sent, in order, with the number of the socket it came on (1 for the first). */
  received: Array<Json & { socketNumber: number }>;
  /** How many keepalives (`~`) the client sent. */
  keepalives: number;
  /** How long the Entra ID token lasts, as the TokenProvisionResponse says. */
  tokenSeconds: number;
  /** Answer this many connects with HTTP 504, before the first one that opens. */
  refusedConnects: number;
  /** How many connects were answered with HTTP 504. */
  connectsRefused: number;
  /** Answer the token with an ErrorResponse. */
  tokenRefused: boolean;
  /** What a reconnect finds: the session with its token, the session without one, or no session. */
  reconnect: "session with token" | "session without token" | "no session";
  /** How long the answer to a reconnect's session init takes. */
  reconnectDelayMs: number;
  /**
   * The address that the answer to a new session's init names for the session
   * (`sessionUrlBase`, `http://<host>/v2/session`); null for an answer that
   * names none, after which the client takes the host of the session's slice.
   */
  sessionUrlBase: string | null;
  /** The address that the answer to a reconnect's session init names for the session; null for an answer that names none. */
  reconnectSessionUrlBase: string | null;
  /** Every request that came on the HTTP port, in order. */
  uploads: FakeUpload[];
  /** The blobs that each session's store took, by the session's key and then by the blob's key. */
  stores: Map<string, Map<string, Buffer>>;
  /**
   * What an upload is answered with: an HTTP status, or `reset` to close its
   * connection without an answer. Only one answered 200 puts its blobs into the
   * store. Called before the request is added to `uploads`, whose length is
   * then the number of requests that came before it. Default: 200 for a
   * `POST /files` with a `Bearer` token and a well-formed body, 401 for one
   * without the token, 400 for one with another body, and 404 for any other
   * request.
   */
  uploadAnswer: (upload: Omit<FakeUpload, "answered">) => number | "reset";
  /** The text that an upload is answered with; null for the text that the server makes. */
  uploadText: string | null;
  /** The address that the answer to an upload names in its `Location` header; null for an answer without that header. */
  uploadLocation: string | null;
  /** Whether the answer to an upload doesn't come whole: its status, its headers and half of its text come, and then the connection closes. */
  uploadBreaksOff: boolean;
  /** How many parts the answer to an upload says the store took (`uploadedPartsCount`); null for the number that it took. */
  uploadedPartsCount: number | null;
  /** Whether to leave a signal, a cancel, or an answer to a workflow without an answer of the server's. */
  silent: (message: Json & { socketNumber: number }) => boolean;
  /** Whether to close the socket right after the answer to an annotation activation, both in one write, so that the client reads them together. */
  closeBehind: (message: Json & { socketNumber: number }) => boolean;
  /** Called with each signal a SyncMessage carries. */
  onSignal: (type: string, body: Json, itemId: string) => void;
  /** Called with each cancel of a signal's workflow. */
  onCancel: (type: string, itemId: string) => void;
  /** Called with each ExecutionCorrelatedClientResponse. */
  onClientResponse: (message: Json) => void;
  /** Called with each message of the client's, before the server answers it. */
  onMessage: (message: Json) => void;
  /** The client's messages of a type (the part of its name after the session protocol's prefix). */
  of(type: string): Json[];
  /** The bodies of the signals of a type that the client sent. */
  signals(type: string): Json[];
  /** Send an annotation to the client, as an AnnotationResultsMessage with one item. */
  annotate(annotationType: string, body: Json, how?: { binary?: boolean }): void;
  /** The annotation messages sent, as their text: `push` sends one a second time. */
  annotations: string[];
  /** Send any message to the newest socket. */
  push(message: Json | string): void;
  /** Close the newest socket, as a lost network connection does. */
  drop(): void;
  /** How many sockets are open. */
  openSockets(): number;
  /** Resolves once `check` holds, or rejects after a second. */
  until(check: () => boolean, what?: string): Promise<void>;
  close(): Promise<void>;
}

export async function fakeAugLoop(): Promise<FakeAugLoop> {
  // The session's store: the HTTP requests on the port that the sockets are opened on.
  const http = createServer((request, response) => {
    const chunks: Buffer[] = [];
    request.on("data", (chunk: Buffer) => chunks.push(chunk));
    request.on("end", () => {
      const boundary = /^multipart\/mixed;\s*boundary=(.+)$/.exec(request.headers["content-type"] ?? "")?.[1] ?? "";
      const upload = {
        method: request.method ?? "",
        path: request.url ?? "",
        headers: request.headers,
        sessionKey: String(request.headers["x-session-key"] ?? ""),
        ...multipartOf(Buffer.concat(chunks), boundary),
      };
      const answered = fake.uploadAnswer(upload);
      fake.uploads.push({ ...upload, answered });
      if (answered === "reset") {
        request.socket.destroy();
        return;
      }
      if (answered === 200) {
        const store = fake.stores.get(upload.sessionKey) ?? new Map<string, Buffer>();
        fake.stores.set(upload.sessionKey, store);
        for (const part of upload.parts) store.set(part.headers["x-key"] ?? "", part.bytes);
      }
      const text = fake.uploadText ?? JSON.stringify(answered === 200 ? { uploadedPartsCount: fake.uploadedPartsCount ?? upload.parts.length } : { error: `HTTP ${answered}` });
      if (fake.uploadLocation) response.setHeader("Location", fake.uploadLocation);
      if (fake.uploadBreaksOff) {
        response.writeHead(answered, { "Content-Type": "application/json", "Content-Length": Buffer.byteLength(text) });
        response.write(text.slice(0, text.length >> 1), () => request.socket.destroy());
        return;
      }
      response.writeHead(answered, { "Content-Type": "application/json" });
      response.end(text);
    });
  });
  const server = new WebSocketServer({
    server: http,
    verifyClient: (_info, done) => {
      if (fake.connectsRefused >= fake.refusedConnects) return done(true);
      fake.connectsRefused++;
      done(false, 504, "Gateway Timeout");
    },
  });
  await new Promise<void>((resolve) => http.listen(0, "127.0.0.1", () => resolve()));
  const sockets: WebSocket[] = [];
  let sessionsOpened = 0;
  let pushed = 0;
  const fake: FakeAugLoop = {
    url: `ws://127.0.0.1:${(http.address() as AddressInfo).port}/`,
    paths: [],
    received: [],
    keepalives: 0,
    tokenSeconds: 3600,
    refusedConnects: 0,
    connectsRefused: 0,
    tokenRefused: false,
    reconnect: "session with token",
    reconnectDelayMs: 0,
    sessionUrlBase: null,
    reconnectSessionUrlBase: null,
    uploads: [],
    stores: new Map(),
    uploadAnswer: (upload) => {
      if (upload.method !== "POST" || upload.path !== "/files") return 404;
      if (!/^Bearer \S+$/.test(upload.headers.authorization ?? "")) return 401;
      return upload.wellFormed ? 200 : 400;
    },
    uploadText: null,
    uploadLocation: null,
    uploadBreaksOff: false,
    uploadedPartsCount: null,
    silent: () => false,
    closeBehind: () => false,
    onSignal: () => {},
    onCancel: () => {},
    onClientResponse: () => {},
    onMessage: () => {},
    annotations: [],
    of: (type) => fake.received.filter((m) => m.H_?.T_ === `${SESSION}${type}`),
    signals: (type) =>
      fake.of("SyncMessage").flatMap((m) => m.ops ?? []).filter((op: Json) => op.parentPath?.[1] === type && op.H_?.T_ === "AugLoop_Signals_SignalOperation").flatMap((op: Json) => op.items.map((i: Json) => i.body)),
    annotate(annotationType, body, how = {}) {
      const message = JSON.stringify({
        H_: { T_: `${SESSION}AnnotationResultsMessage`, B_: [`${SESSION}Message`] },
        messageId: `s${++pushed}`,
        annotationType,
        ops: [{ items: [{ id: `item-${pushed}`, body }] }],
      });
      fake.annotations.push(message);
      const ws = sockets.at(-1)!;
      if (!how.binary) { ws.send(message); return; }
      // A binary frame: a type byte (3), the JSON's length in 4 bytes, the JSON.
      const json = Buffer.from(message, "utf8");
      const head = Buffer.alloc(5);
      head[0] = 3;
      head.writeUInt32LE(json.length, 1);
      ws.send(Buffer.concat([head, json]), { binary: true });
    },
    push: (message) => sockets.at(-1)!.send(typeof message === "string" ? message : JSON.stringify(message)),
    drop: () => sockets.at(-1)!.terminate(),
    openSockets: () => server.clients.size,
    async until(check, what = "the condition") {
      const deadline = Date.now() + 1000;
      while (!check()) {
        if (Date.now() > deadline) throw new Error(`${what} didn't hold within a second`);
        await new Promise((r) => setTimeout(r, 5));
      }
    },
    close: () =>
      new Promise<void>((resolve) => {
        for (const ws of sockets) ws.terminate();
        server.close();
        http.close(() => resolve());
        // A client's HTTP connection stays open after its request, for the next one.
        http.closeAllConnections();
      }),
  };

  server.on("connection", (ws, request) => {
    const socketNumber = sockets.push(ws);
    fake.paths.push(request.url ?? "");
    ws.on("message", (data) => {
      const text = data.toString();
      if (text === "~") {
        fake.keepalives++;
        ws.send("~");
        return;
      }
      const m: Json = JSON.parse(text);
      fake.received.push({ ...m, socketNumber });
      fake.onMessage(m);
      const type: string = m.H_?.T_ ?? "";
      const answer = (name: string, body: Json = {}) => ws.send(JSON.stringify({ ...body, H_: { T_: `${SESSION}${name}`, B_: [] }, messageId: m.messageId }));
      if (type === `${SESSION}SessionInitMessage`) {
        if (!m.sessionKey) {
          // Each new session has its own key, and its own store under that key.
          const sessionKey = `key-${++sessionsOpened}`;
          answer("SessionInitResponse", { sessionKey, origin: "ORIGIN-1", sliceUrl: `${fake.url}slice`, ...(fake.sessionUrlBase ? { sessionUrlBase: fake.sessionUrlBase } : {}), anonymousToken: "anonymous-1", tokenExpirationSeconds: 86_400 });
        } else {
          setTimeout(() => {
            if (fake.reconnect === "no session") answer("SessionInitResponse", { forceReconnect: true });
            else answer("SessionInitResponse", { sessionKey: m.sessionKey, origin: m.origin, sliceUrl: `${fake.url}slice`, ...(fake.reconnectSessionUrlBase ? { sessionUrlBase: fake.reconnectSessionUrlBase } : {}), anonymousToken: `anonymous-${socketNumber}`, tokenExpirationSeconds: 86_400, ...(fake.reconnect === "session with token" ? { existingTokenProvisionResponse: { tokenType: 1 } } : {}) });
          }, fake.reconnectDelayMs);
        }
      } else if (type === `${SESSION}TokenProvisionMessage`) {
        if (fake.tokenRefused) answer("ErrorResponse", { code: 401, error: "InvalidToken" });
        else answer("TokenProvisionResponse", { tokenExpirationSeconds: fake.tokenSeconds, tokenType: 1 });
      } else if (type === `${SESSION}AnnotationActivationMessage`) {
        const closes = fake.closeBehind({ ...m, socketNumber });
        if (closes) request.socket.cork();
        answer("Response");
        if (closes) { ws.close(1011); request.socket.uncork(); }
      } else if (type === `${SESSION}ExecutionCorrelatedClientResponse`) {
        if (!fake.silent({ ...m, socketNumber })) answer("Response");
        fake.onClientResponse(m);
      } else if (type === `${SESSION}SyncMessage`) {
        if (!fake.silent({ ...m, socketNumber })) answer("SyncResponse");
        for (const op of m.ops ?? []) {
          for (const item of op.items ?? []) {
            if (op.H_?.T_ === "AugLoop_Signals_SignalOperation") fake.onSignal(op.parentPath[1], item.body, item.id);
            else if (op.H_?.T_ === "AugLoop_Core_CancelSignalTriggeredWorkflowExecutionOperation") fake.onCancel(op.parentPath[1], item.id);
          }
        }
      }
    });
  });
  return fake;
}

/** One turn of the fake agent: what it sends for a chat signal. */
export interface FakeTurn {
  /** Take the signal and send nothing for it, as a session whose workflows don't answer. */
  silent?: boolean;
  /** Fail the signal: an apology with this `errorCode` in place of an answer, after the turn's first `Progress` annotation when `begun`. */
  apology?: { errorCode: number; begun?: boolean };
  /** The server's ID for the conversation; default: the one the signal names, or `server-conversation-1`. */
  conversationId?: string;
  /** Ask the client to run the app's function before answering (as every chat-only turn of Word's agent was seen to). Default true. */
  readsDocument?: boolean;
  /** `Progress` annotations sent before the text: `[contentType, text, messageId?]`. */
  progress?: Array<[contentType: string, text: string, messageId?: string]>;
  /** The texts of the `working` Chat annotations, in order. */
  pieces?: string[];
  /** The `completed` Chat annotation's text; default: the pieces joined. Null sends no `completed`. */
  completed?: string | null;
  /** A `Disengaged` message with this `responseStatus`, after `pieces` and in place of the `completed` annotation. `beside` puts the status beside `content`, where the account's throttle comes. */
  disengaged?: { responseStatus?: string; status?: string; text?: string; beside?: true };
  /** An OfficeAgentModelSelectionAdjustedAnnotation sent before the text. */
  adjusted?: Json;
  /** `Progress` annotations sent after the text and before `completed`. */
  late?: Array<[contentType: string, text: string, messageId?: string]>;
}

/**
 * An Office app's agent on a fake AugLoop: it answers the permissions and model
 * contract signals, and each chat signal with the next of `turns`. `contract`
 * changes what the contract says of a model, by its ID; `reads` names the
 * function the agent asks the client to run before it answers, and its
 * arguments when it has any.
 */
export function fakeOfficeAgent(
  fake: FakeAugLoop,
  turns: FakeTurn[],
  contract: Record<string, Json> = {},
  reads: { namespace: string; functionName: string; argumentsJson?: string } = { namespace: "testapp", functionName: "read_document" },
) {
  const state = {
    /** The chat signals received, in order. */
    chats: [] as Json[],
    /** The contract signals received. */
    contracts: [] as Json[],
    /** What the client answered each request to run a function with. */
    functionResults: [] as Json[],
    cancelled: [] as string[],
  };
  let n = 0;
  /** The chat signals whose turns have begun, by their items, each with the ID of the conversation that it is answered in. */
  const begun = new Map<string, Json>();
  fake.onCancel = (_type, itemId) => {
    // The service takes one cancel for a signal, and ignores one that comes before the turn's first annotation.
    const chat = state.cancelled.includes(itemId) ? undefined : begun.get(itemId);
    state.cancelled.push(itemId);
    if (chat) fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: chat.requestId, conversationId: chat.conversationId, content: { messageType: "Disengaged", status: "canceled", text: "" }, responseStatus: "error_query_canceled" });
  };
  fake.onSignal = (type, body, itemId) => {
    if (type === `${AGENT}OfficeAgentGetUserPermissionsSignal`) {
      fake.annotate(`${AGENT}OfficeAgentUserPermissionsAnnotation`, { requestId: body.requestId, isAnthropicAvailable: true, isCopilotWebSearchEnabled: true });
      return;
    }
    if (type === `${AGENT}OfficeAgentGetModelContractSignal`) {
      state.contracts.push(body);
      fake.annotate(`${AGENT}OfficeAgentGetModelContractAnnotation`, {
        appName: body.appName,
        requestId: body.requestId,
        success: true,
        selectorEnabled: true,
        models: body.models.map((e: Json) => ({ ...e, isUbb: false, ...(contract[e.modelId] ?? {}) })),
      });
      return;
    }
    if (type !== `${AGENT}OfficeAgentSignal`) return;
    state.chats.push(body);
    const turn = turns[n++] ?? { pieces: ["ok"] };
    if (turn.silent) return;
    const requestId: string = body.requestId;
    const conversationId = turn.conversationId ?? (body.conversationId || "server-conversation-1");
    const answer = (content: Json, beside: Json = {}) => {
      begun.set(itemId, { ...body, conversationId });
      fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId, conversationId, content, ...beside });
    };
    if (turn.apology) {
      if (turn.apology.begun) answer({ messageType: "Progress", status: "working", text: "" });
      fake.annotate(`${AGENT}OfficeAgentAnnotation`, {
        H_: { T_: "AugLoop_Core_Apology", B_: ["AugLoop_Core_Annotation"] },
        annotationTypeName: `${AGENT}OfficeAgentAnnotation`,
        errorCode: turn.apology.errorCode,
        consecutiveFailuresCount: 1,
        scopeItemReference: { referencedPath: ["Signal", type, itemId] },
      });
      return;
    }
    const progress = (list: FakeTurn["progress"] = []) => {
      for (const [contentType, text, messageId] of list) answer({ messageType: "Progress", status: "working", contentType, text, ...(messageId ? { messageId } : {}) });
    };
    const reply = () => {
      if (turn.adjusted) fake.annotate(`${AGENT}OfficeAgentModelSelectionAdjustedAnnotation`, { requestId, conversationId, ...turn.adjusted });
      progress(turn.progress);
      const messageId = `final-${n}`;
      const pieces = turn.pieces ?? [];
      for (const text of pieces) answer({ messageType: "Chat", status: "working", contentType: "AssistantMessage", messageId, text });
      if (turn.disengaged) {
        const { status = "completed", text = "", responseStatus, beside } = turn.disengaged;
        const why = responseStatus ? { responseStatus } : {};
        answer({ messageType: "Disengaged", status, text, ...(beside ? {} : why) }, beside ? why : {});
        return;
      }
      progress(turn.late);
      if (turn.completed !== null) answer({ messageType: "Chat", status: "completed", messageId, text: turn.completed ?? pieces.join("") });
    };
    // A conversation's first turn begins with this annotation, a later one with the request for the function.
    if (!body.conversationId) answer({ messageType: "Progress", status: "working", text: "" });
    if (turn.readsDocument === false) {
      reply();
      return;
    }
    fake.onClientResponse = (m) => {
      state.functionResults.push(m);
      fake.onClientResponse = () => {};
      reply();
    };
    begun.set(itemId, { ...body, conversationId });
    fake.annotate(`${AGENT}OfficeAgentInvokeFunctionAnnotation`, {
      id: `call-${n}`,
      namespace: reads.namespace,
      functionName: reads.functionName,
      argumentsJson: reads.argumentsJson ?? "{}",
      timeoutMs: 60_000,
      invokeMetadata: { conversationId, requestId },
      workflowExecutionCorrelation: { callerMessageId: `caller-${n}`, workflowExecutionId: `execution-${n}` },
    });
  };
  return state;
}
