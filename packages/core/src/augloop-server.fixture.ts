import type { AddressInfo } from "node:net";
import { WebSocketServer, type WebSocket } from "ws";

// A local AugLoop for the tests: it answers the session protocol as the real
// service was seen to (docs/m365-copilot-api.md §15), gives each signal to the
// test, and sends what the test tells it to.

type Json = Record<string, any>;

const SESSION = "AugLoop_Session_Protocol_";

export interface FakeAugLoop {
  /** The endpoint, for M365_AUGLOOP_URL. */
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
  const server = new WebSocketServer({
    host: "127.0.0.1",
    port: 0,
    verifyClient: (_info, done) => {
      if (fake.connectsRefused >= fake.refusedConnects) return done(true);
      fake.connectsRefused++;
      done(false, 504, "Gateway Timeout");
    },
  });
  await new Promise<void>((resolve) => server.once("listening", () => resolve()));
  const sockets: WebSocket[] = [];
  let pushed = 0;
  const fake: FakeAugLoop = {
    url: `ws://127.0.0.1:${(server.address() as AddressInfo).port}/`,
    paths: [],
    received: [],
    keepalives: 0,
    tokenSeconds: 3600,
    refusedConnects: 0,
    connectsRefused: 0,
    tokenRefused: false,
    reconnect: "session with token",
    reconnectDelayMs: 0,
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
        server.close(() => resolve());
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
        if (!m.sessionKey) answer("SessionInitResponse", { sessionKey: "key-1", origin: "ORIGIN-1", sliceUrl: `${fake.url}slice`, anonymousToken: "anonymous-1", tokenExpirationSeconds: 86_400 });
        else {
          setTimeout(() => {
            if (fake.reconnect === "no session") answer("SessionInitResponse", { forceReconnect: true });
            else answer("SessionInitResponse", { sessionKey: m.sessionKey, origin: m.origin, sliceUrl: `${fake.url}slice`, anonymousToken: `anonymous-${socketNumber}`, tokenExpirationSeconds: 86_400, ...(fake.reconnect === "session with token" ? { existingTokenProvisionResponse: { tokenType: 1 } } : {}) });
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
