import { mkdtempSync, readFileSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { AugLoopConnection, apologyReason, frameForLog, redactFrame, tokenRefreshDelay, type AugLoopClient } from "./augloop.js";
import { fakeAugLoop, type FakeAugLoop } from "./augloop-server.fixture.js";

const CLIENT: AugLoopClient = {
  appName: "Word",
  appVersion: "1.2.3",
  runtimeVersion: "3.0.0",
  origin: "https://word-edit.officeapps.live.com",
  flights: ["A.B:True", "C.D:False"],
  annotations: ["Type_One", "Type_Two"],
  apologies: ["Type_Two"],
};

let fake: FakeAugLoop;
let open: AugLoopConnection[] = [];
/** An open session whose activations the server has read. */
const connect = async (getToken: () => Promise<string> = async () => "entra-token") => {
  const c = await AugLoopConnection.open({ client: CLIENT, getToken });
  open.push(c);
  await fake.until(() => fake.of("AnnotationActivationMessage").length === CLIENT.annotations.length, "the activations");
  return c;
};

beforeEach(async () => {
  fake = await fakeAugLoop();
  process.env.M365_AUGLOOP_URL = fake.url;
});
// M365_AUGLOOP_URL stays: nothing that a test leaves running may reach the real service.
afterEach(async () => {
  for (const c of open) c.close();
  open = [];
  await fake.close();
});

describe("opening a session", () => {
  it("names its client, sends the token, and activates each annotation type, in that order", async () => {
    const c = await connect();
    expect(fake.received.map((m) => m.H_.T_.replace("AugLoop_Session_Protocol_", ""))).toEqual([
      "SessionInitMessage",
      "TokenProvisionMessage",
      "AnnotationActivationMessage",
      "AnnotationActivationMessage",
    ]);
    const [init] = fake.of("SessionInitMessage");
    expect(init).toMatchObject({ protocolVersion: 2, messageId: "c1" });
    expect(init.sessionKey).toBeUndefined();
    expect(init.clientMetadata).toMatchObject({ appName: "Word", appPlatform: "Web", appVersion: "1.2.3", runtimeVersion: "3.0.0", flights: "A.B:True;C.D:False;" });
    expect(init.clientMetadata.sessionId).toBe(init.clientMetadata.docSessionId);
    expect(fake.of("TokenProvisionMessage")[0]).toMatchObject({ authToken: "entra-token", version: 1, messageId: "c2" });
    expect(fake.of("AnnotationActivationMessage").map((m) => [m.annotationType, m.token, m.sendApologies])).toEqual([
      ["Type_One", "Type_One-1", false],
      ["Type_Two", "Type_Two-2", true],
    ]);
    expect(c.sessionKey).toBe("key-1");
    expect(c.alive).toBe(true);
    // The first frame on a socket is the keepalive.
    expect(fake.keepalives).toBe(1);
  });

  it("numbers its messages and correlation vectors", async () => {
    const c = await connect();
    const cvs = fake.received.map((m) => m.cv as string);
    const [base] = cvs[0].split(".");
    expect(base).toHaveLength(22);
    expect(cvs).toEqual([`${base}.1`, `${base}.2`, `${base}.3`, `${base}.4`]);
    expect(c.nextMessageId()).toBe("c5");
  });

  it("tries a refused connect again, and gives up after the third", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      fake.refusedConnects = 2;
      const opening = AugLoopConnection.open({ client: CLIENT, getToken: async () => "entra-token" });
      // The waits between the tries are 1 s and 2 s.
      while (fake.connectsRefused < 2) await vi.advanceTimersByTimeAsync(500);
      await vi.advanceTimersByTimeAsync(2_000);
      vi.useRealTimers();
      const c = await opening;
      open.push(c);
      expect(c.sessionKey).toBe("key-1");
      expect(fake.connectsRefused).toBe(2);

      vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
      fake.connectsRefused = 0;
      fake.refusedConnects = 3;
      const failing = AugLoopConnection.open({ client: CLIENT, getToken: async () => "entra-token" });
      const failed = expect(failing).rejects.toThrow(/HTTP 504 on connect/);
      while (fake.connectsRefused < 3) await vi.advanceTimersByTimeAsync(500);
      await failed;
    } finally {
      vi.useRealTimers();
    }
  });

  it("fails when the server refuses the token", async () => {
    fake.tokenRefused = true;
    await expect(connect()).rejects.toThrow(/TokenProvisionResponse refused \(401 InvalidToken\)/);
  });

  it("stops when the request is aborted", async () => {
    const stop = new AbortController();
    stop.abort();
    const began = Date.now();
    await expect(AugLoopConnection.open({ client: CLIENT, getToken: async () => "entra-token", signal: stop.signal })).rejects.toThrow(/Aborted/);
    expect(Date.now() - began).toBeLessThan(1000); // no other try: they wait for 3 s in all
  });

  it("stops when the request is aborted while the server answers, sends nothing more and closes the socket", async () => {
    const stop = new AbortController();
    fake.onMessage = () => stop.abort(); // at the session init, before its answer
    await expect(AugLoopConnection.open({ client: CLIENT, getToken: async () => "entra-token", signal: stop.signal })).rejects.toThrow(/Aborted/);
    await fake.until(() => fake.openSockets() === 0, "the socket's close");
    expect(fake.received.map((m) => m.H_.T_)).toEqual(["AugLoop_Session_Protocol_SessionInitMessage"]);
  });
});

describe("messages", () => {
  it("sends a signal as a SyncMessage with one SignalOperation", async () => {
    const c = await connect();
    const sent = c.signal("My_Signal", ["Base_One"], { a: 1 }, "item-1");
    await fake.until(() => fake.of("SyncMessage").length === 1);
    expect(sent).toEqual({ messageId: "c5", itemId: "item-1" });
    expect(fake.of("SyncMessage")[0]).toMatchObject({
      messageId: "c5",
      ops: [{
        parentPath: ["Signal", "My_Signal"],
        items: [{ id: "item-1", body: { a: 1, H_: { T_: "My_Signal", B_: ["Base_One"] } }, contextId: "C1" }],
        H_: { T_: "AugLoop_Signals_SignalOperation", B_: ["AugLoop_Core_Operation"] },
      }],
    });
  });

  it("cancels a signal's workflow by the signal's item", async () => {
    const c = await connect();
    const cancelled: string[] = [];
    fake.onCancel = (type, itemId) => cancelled.push(`${type}/${itemId}`);
    c.cancelSignal("My_Signal", "item-1");
    await fake.until(() => cancelled.length === 1);
    expect(cancelled).toEqual(["My_Signal/item-1"]);
  });

  it("answers a workflow's request of the client", async () => {
    const c = await connect();
    let response: Record<string, any> | null = null;
    fake.onClientResponse = (m) => { response = m; };
    c.respond({ callerMessageId: "caller", workflowExecutionId: "execution" }, { items: [] });
    await fake.until(() => response !== null);
    expect(response).toMatchObject({ workflowExecutionCorrelation: { callerMessageId: "caller", workflowExecutionId: "execution" }, finalResponse: true, content: { items: [] }, messageId: "cst-1-0" });
  });

  it("gives listeners the server's messages and answers each with a Response", async () => {
    const c = await connect();
    const seen: string[] = [];
    const unlisten = c.listen((m) => { if (m.annotationType) seen.push(`${m.annotationType}:${m.ops[0].items[0].body.n}`); });
    fake.annotate("Type_One", { n: 1 });
    fake.annotate("Type_Two", { n: 2 }, { binary: true });
    await fake.until(() => seen.length === 2 && fake.of("Response").length === 2);
    expect(seen).toEqual(["Type_One:1", "Type_Two:2"]);
    expect(fake.of("Response").map((m) => m.messageId)).toEqual(["s1", "s2"]);
    unlisten();
    fake.annotate("Type_One", { n: 3 });
    await fake.until(() => fake.of("Response").length === 3);
    expect(seen).toHaveLength(2);
  });

  it("tells listeners once when the connection closes", async () => {
    const c = await connect();
    let closes = 0;
    c.listen(() => {}, () => { closes++; });
    c.close();
    c.close();
    expect(closes).toBe(1);
    expect(c.alive).toBe(false);
    expect(() => c.send({})).toThrow(/not connected/);
  });
});

describe("an apology", () => {
  it("apologyReason names the error code, and keeps a code the list doesn't have", () => {
    expect(apologyReason(0)).toBe("LambdaExecutionUnhandledError");
    expect(apologyReason(3)).toBe("NetworkError");
    expect(apologyReason(8)).toBe("WorkflowExecutionThrottled");
    expect(apologyReason(20)).toBe("WorkflowNotActivated");
    expect(apologyReason(99)).toBe("99");
    expect(apologyReason(undefined)).toBe("unknown");
  });
});

describe("a connection whose socket closed", () => {
  it("is connected to the same session again: its key, origin and anonymous token, no new Entra ID token", async () => {
    const c = await connect();
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2 && fake.of("AnnotationActivationMessage").length === 4, "the reconnect");
    const again = fake.of("SessionInitMessage")[1];
    expect(again).toMatchObject({ sessionKey: "key-1", origin: "ORIGIN-1", authToken: "anonymous-1", socketNumber: 2 });
    expect(fake.of("TokenProvisionMessage")).toHaveLength(1);
    expect(c.alive).toBe(true);
    // The session's listeners stay.
    const seen: number[] = [];
    c.listen((m) => { if (m.annotationType) seen.push(m.ops[0].items[0].body.n); });
    fake.annotate("Type_One", { n: 7 });
    await fake.until(() => seen.length === 1);
    expect(seen).toEqual([7]);
  });

  it("is connected to on its slice, each time with the anonymous token that the server gave last", async () => {
    await connect();
    for (const socket of [2, 3]) {
      fake.drop();
      await fake.until(() => fake.of("AnnotationActivationMessage").length === socket * CLIENT.annotations.length, "the reconnect");
      await new Promise((r) => setTimeout(r, 20));
    }
    expect(fake.paths).toEqual(["/", "/slice", "/slice"]);
    expect(fake.of("SessionInitMessage").map((m) => m.authToken)).toEqual([undefined, "anonymous-1", "anonymous-2"]);
  });

  it("doesn't get a signal again that the server hadn't answered when the socket closed: it can have started a turn", async () => {
    const c = await connect();
    fake.silent = (m) => m.socketNumber === 1;
    c.signal("My_Signal", [], { n: 1 }, "item-1");
    await fake.until(() => fake.signals("My_Signal").length === 1, "the signal");
    fake.drop();
    await fake.until(() => fake.of("AnnotationActivationMessage").length === 4, "the reconnect");
    c.signal("My_Signal", [], { n: 2 }, "item-2");
    await fake.until(() => fake.signals("My_Signal").some((s) => s.n === 2), "a later signal");
    expect(fake.signals("My_Signal").map((s) => s.n)).toEqual([1, 2]);
  });

  it("sends the token again when the session no longer has one", async () => {
    fake.reconnect = "session without token";
    let tokens = 0;
    await connect(async () => `entra-token-${++tokens}`);
    fake.drop();
    await fake.until(() => fake.of("TokenProvisionMessage").length === 2, "the second token");
    expect(fake.of("TokenProvisionMessage").map((m) => m.authToken)).toEqual(["entra-token-1", "entra-token-2"]);
  });

  it("holds what is sent meanwhile for the new socket", async () => {
    fake.reconnectDelayMs = 100;
    const c = await connect();
    fake.drop();
    // The reconnect's session init is with the server, and its answer is still to come.
    await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
    expect(c.alive).toBe(true);
    c.signal("My_Signal", [], { queued: true }, "item-q");
    expect(fake.signals("My_Signal")).toHaveLength(0);
    await fake.until(() => fake.signals("My_Signal").length === 1, "the queued signal");
    // After the session is found again and its annotations are activated again.
    const order = fake.received.filter((m) => m.socketNumber === 2).map((m) => m.H_.T_.replace("AugLoop_Session_Protocol_", ""));
    expect(order).toEqual(["SessionInitMessage", "AnnotationActivationMessage", "AnnotationActivationMessage", "SyncMessage"]);
  });

  it("takes back a message that waits for the new socket, and none that has gone out", async () => {
    fake.reconnectDelayMs = 50;
    const c = await connect();
    const sent = c.signal("My_Signal", [], {}, "item-1");
    expect(c.withdraw(sent.messageId)).toBe(false);
    await fake.until(() => fake.signals("My_Signal").length === 1, "the first signal");
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
    const waiting = c.signal("My_Signal", [], {}, "item-2");
    c.signal("My_Signal", [], {}, "item-3");
    expect(c.withdraw(waiting.messageId)).toBe(true);
    expect(c.withdraw(waiting.messageId)).toBe(false);
    await fake.until(() => fake.signals("My_Signal").length === 2, "the signal that still waited");
    expect(fake.of("SyncMessage").map((m) => m.ops[0].items[0].id)).toEqual(["item-1", "item-3"]);
  });

  it("keeps what waited when the new socket closes at once, for the one after it", async () => {
    // The close comes with the answer to the last activation: the client reads both before it sends what waited.
    fake.closeBehind = (m) => m.socketNumber === 2 && m.annotationType === "Type_Two";
    fake.reconnectDelayMs = 50;
    const c = await connect();
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
    c.signal("My_Signal", [], { queued: true }, "item-q");
    await fake.until(() => fake.signals("My_Signal").length === 1, "the queued signal");
    expect(fake.of("SyncMessage").map((m) => m.socketNumber)).toEqual([3]);
    expect(c.alive).toBe(true);
  });

  it("sends a cancel and an answer to a workflow again when the socket closes before the server has answered them", async () => {
    const c = await connect();
    const cancels = () => fake.of("SyncMessage").filter((m) => /CancelSignal/.test(m.ops[0].H_.T_)).map((m) => m.socketNumber);
    const answers = () => fake.of("ExecutionCorrelatedClientResponse").map((m) => m.socketNumber);
    // The server gets the second of the two, and the socket is closed before it answers either.
    fake.silent = (m) => m.socketNumber === 1;
    c.cancelSignal("My_Signal", "item-1");
    c.respond({ callerMessageId: "s9", workflowExecutionId: "w1" }, { done: true });
    await fake.until(() => answers().length === 1, "the first answer");
    fake.drop();
    await fake.until(() => answers().length === 2 && cancels().length === 2, "both again");
    expect([cancels(), answers()]).toEqual([[1, 2], [1, 2]]);
    // Answered now: the next socket doesn't get them.
    await fake.until(() => fake.of("AnnotationActivationMessage").length === 4);
    await new Promise((r) => setTimeout(r, 20));
    fake.drop();
    await fake.until(() => fake.of("AnnotationActivationMessage").length === 6, "the second reconnect");
    c.signal("My_Signal", [], {}, "item-2");
    await fake.until(() => fake.signals("My_Signal").length === 1, "a later signal");
    expect([cancels(), answers()]).toEqual([[1, 2], [1, 2]]);
  });

  it("is tried for longer while a turn goes on over it than while none does", async () => {
    const c = await connect();
    const letGo = c.hold();
    const refuse = (times: number) => { fake.connectsRefused = 0; fake.refusedConnects = times; };
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      refuse(5);
      fake.drop();
      while (fake.connectsRefused < 5) await vi.advanceTimersByTimeAsync(500); // after 0, 1, 3, 7 and 15 s
      await vi.advanceTimersByTimeAsync(16_000);
      vi.useRealTimers();
      await fake.until(() => fake.of("AnnotationActivationMessage").length === 4, "the reconnect");
      expect(c.alive).toBe(true);

      letGo();
      let closed = false;
      c.listen(() => {}, () => { closed = true; });
      vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
      refuse(100);
      fake.drop();
      while (!closed) await vi.advanceTimersByTimeAsync(500);
      expect(fake.connectsRefused).toBe(3);
    } finally {
      vi.useRealTimers();
    }
  });

  it("is tried again, after longer and longer waits, when each new socket closes at once while a turn goes on over it", async () => {
    const c = await connect();
    const letGo = c.hold();
    let closed = false;
    c.listen(() => {}, () => { closed = true; });
    let sockets = 0;
    fake.closeBehind = (m) => m.annotationType === "Type_Two" && ++sockets <= 4; // the fifth new socket stays open
    let waited = 0;
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      fake.drop();
      for (; sockets < 5 && !closed; waited += 100) await vi.advanceTimersByTimeAsync(100);
    } finally {
      vi.useRealTimers();
    }
    expect([sockets, closed]).toEqual([5, false]);
    expect(waited).toBeGreaterThanOrEqual(7_000); // 0, 1, 2 and 4 s
    letGo();
  });

  it.each([["a connect", 0], ["the wait for the next one", 100]])("ends %s when it is closed meanwhile", async (_what, refused) => {
    const c = await connect();
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      fake.refusedConnects = refused;
      fake.drop();
      while (vi.getTimerCount() === 0) await vi.advanceTimersByTimeAsync(0); // the time limit of the first connect
      if (refused) {
        while (fake.connectsRefused === 0) await vi.advanceTimersByTimeAsync(0);
        for (let i = 0; i < 50; i++) await vi.advanceTimersByTimeAsync(0); // the client has the refusal, and waits
      }
      expect(vi.getTimerCount()).toBe(1);
      c.close();
      expect(vi.getTimerCount()).toBe(0);
    } finally {
      vi.useRealTimers();
    }
  });

  it("closes the connection when the slice no longer has the session", async () => {
    fake.reconnect = "no session";
    const c = await connect();
    let closed = false;
    c.listen(() => {}, () => { closed = true; });
    fake.drop();
    await fake.until(() => closed, "the close");
    expect(c.alive).toBe(false);
  });
});

describe("an idle connection", () => {
  it("closes itself 10 minutes after its last turn, and sends a keepalive every 30 s until then", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout", "setInterval", "clearInterval", "Date"] });
    try {
      let c: AugLoopConnection | undefined;
      void AugLoopConnection.open({ client: CLIENT, getToken: async () => "entra-token" }).then((opened) => { c = opened; open.push(opened); });
      while (!c) await vi.advanceTimersByTimeAsync(1);
      const minutes = async (n: number) => { for (let i = 0; i < n * 4; i++) await vi.advanceTimersByTimeAsync(15_000); };
      const letGo = c.hold();
      const before = fake.keepalives;
      await minutes(20);
      expect(c.alive).toBe(true);
      expect(fake.keepalives - before).toBeGreaterThanOrEqual(38);
      expect(fake.keepalives - before).toBeLessThanOrEqual(41);
      letGo();
      await minutes(9.75);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    } finally {
      vi.useRealTimers();
    }
  });
});

describe("the session's token", () => {
  it("is replaced 4 minutes before it expires", async () => {
    // 240.2 s left: the refresh is due 0.2 s after the token was taken.
    fake.tokenSeconds = 240.2;
    let tokens = 0;
    await connect(async () => `entra-token-${++tokens}`);
    fake.tokenSeconds = 3600;
    await fake.until(() => fake.of("TokenProvisionMessage").length === 2, "the refresh");
    expect(fake.of("TokenProvisionMessage")[1].authToken).toBe("entra-token-2");
  });

  it("isn't sent, and nothing waits for its answer, when the connection was closed while it was being fetched", async () => {
    fake.tokenSeconds = 240.2; // the refresh is due 0.2 s after the token was taken
    let refreshed: ((token: string) => void) | undefined;
    let first = true;
    const c = await connect(() => (first ? (first = false, Promise.resolve("entra-token-1")) : new Promise((resolve) => { refreshed = resolve; })));
    await fake.until(() => refreshed !== undefined, "the refresh");
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      c.close();
      while (vi.getTimerCount() > 0) await vi.advanceTimersByTimeAsync(0); // the closing socket's own time limit
      refreshed!("entra-token-2");
      await vi.advanceTimersByTimeAsync(0);
      expect(vi.getTimerCount()).toBe(0);
    } finally {
      vi.useRealTimers();
    }
    expect(fake.of("TokenProvisionMessage")).toHaveLength(1);
  });

  it("tokenRefreshDelay: 4 minutes ahead, a retry in 30 s for a token with less left, 3 retries at most", () => {
    expect(tokenRefreshDelay(3600, 0)).toEqual({ delayMs: 3_360_000, retries: 0 });
    expect(tokenRefreshDelay(3600, 2)).toEqual({ delayMs: 3_360_000, retries: 0 });
    expect(tokenRefreshDelay(200, 0)).toEqual({ delayMs: 30_000, retries: 1 });
    expect(tokenRefreshDelay(200, 2)).toEqual({ delayMs: 30_000, retries: 3 });
    expect(tokenRefreshDelay(200, 3)).toBeNull();
  });
});

describe("frames in logs", () => {
  const jwt = `eyJ${"a".repeat(20)}.${"b".repeat(30)}.${"c".repeat(40)}`;

  it("redactFrame removes tokens and keeps their length", () => {
    expect(redactFrame(JSON.stringify({ authToken: jwt, other: "text" }))).toBe(JSON.stringify({ authToken: `<token:${jwt.length}>`, other: "text" }));
    expect(redactFrame(JSON.stringify({ anonymousToken: "another form", text: `in a text: ${jwt}` }))).toBe(JSON.stringify({ anonymousToken: "<token:12>", text: `in a text: <token:${jwt.length}>` }));
  });

  it("the debug log, the frame dump and onFrame get the session's frames without its tokens", async () => {
    const dir = mkdtempSync(join(tmpdir(), "augloop-frames-"));
    const environment = { M365_DEBUG: "1", M365_DUMP_FRAMES: "1", M365_LOG_FILE: join(dir, "debug.log"), M365_FRAME_DIR: join(dir, "frames") };
    for (const [name, value] of Object.entries(environment)) vi.stubEnv(name, value);
    vi.resetModules(); // the modules read these when they load
    try {
      const { AugLoopConnection: Logged } = await import("./augloop.js");
      const frames: string[] = [];
      const c = await Logged.open({ client: CLIENT, getToken: async () => "entra-token", onFrame: (_dir, frame) => { frames.push(frame); } });
      fake.drop(); // connecting again sends the anonymous token
      await fake.until(() => fake.of("AnnotationActivationMessage").length === 2 * CLIENT.annotations.length, "the reconnect");
      c.close();
      const dump = readdirSync(join(dir, "frames")).map((f) => readFileSync(join(dir, "frames", f), "utf8")).join("");
      for (const text of [frames.join("\n"), dump, readFileSync(join(dir, "debug.log"), "utf8")]) {
        expect(text).toContain("<token:11>"); // both kinds of token have 11 characters here
        expect(text).not.toMatch(/entra-token|anonymous-\d/);
      }
    } finally {
      vi.unstubAllEnvs();
      vi.resetModules();
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("frameForLog cuts each long string and keeps what comes after it", () => {
    const frame = JSON.stringify({ content: { text: "x".repeat(600), status: "completed" }, authToken: jwt });
    const shown = JSON.parse(frameForLog(frame));
    expect(shown.content.text).toBe(`${"x".repeat(500)}…<600 chars>`);
    expect(shown.content.status).toBe("completed");
    expect(shown.authToken).toBe(`<token:${jwt.length}>`);
  });

  it("frameForLog leaves a short frame as it is", () => {
    expect(frameForLog('{"a":1}')).toBe('{"a":1}');
  });
});
