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

  it("asks a workflow for annotations with a signal that the session doesn't keep: one Internal_GetAnnotationsRequestMessage with one transient item", async () => {
    const c = await connect();
    const asks = () => fake.of("Internal_GetAnnotationsRequestMessage");
    const messageId = c.ask("My_Annotation", "My_Signal", ["Base_One"], { a: 1 });
    await fake.until(() => asks().length === 1, "the ask");
    expect(messageId).toBe("c5");
    const [asked] = asks();
    expect(asked.H_).toEqual({ T_: "AugLoop_Session_Protocol_Internal_GetAnnotationsRequestMessage", B_: ["AugLoop_Session_Protocol_StreamingRequest", "AugLoop_Session_Protocol_Message"] });
    expect(asked).toMatchObject({ messageId: "c5", annotationTypes: ["My_Annotation"], maxDelayMs: 60_000, caller: "Client" });
    expect(asked.correlationInfo).toEqual({ cvString: asked.cv });
    expect(asked.sourceInfo).toEqual({});
    expect(asked.transientItems).toHaveLength(1);
    const [item] = asked.transientItems;
    expect(item.parentPath).toEqual(["Signal", "My_Signal"]);
    expect(item.body).toEqual({ a: 1, H_: { T_: "My_Signal", B_: ["Base_One"] } });
    // No SyncMessage carries it, as one carries a signal that the session keeps.
    expect(fake.of("SyncMessage")).toHaveLength(0);
    // The next ask is another message with another item.
    expect(c.ask("My_Annotation", "My_Signal", ["Base_One"], { a: 2 })).toBe("c6");
    await fake.until(() => asks().length === 2, "the second ask");
    expect(asks()[1].transientItems[0].id).not.toBe(item.id);
    c.close();
    expect(() => c.ask("My_Annotation", "My_Signal", [], {})).toThrow(/not connected/);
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

describe("a session's store", () => {
  afterEach(() => { vi.restoreAllMocks(); });

  /** Three blobs: a text, bytes that are no text (a line break and the first characters of a boundary among them), and an empty one. */
  const BLOBS = [
    { key: "text;5;5;0", bytes: new Uint8Array(Buffer.from("hello")) },
    { key: "bytes;9;9;0", bytes: new Uint8Array([0x00, 0xff, 0x0d, 0x0a, 0x2d, 0x2d, 0x66, 0x69, 0x80]) },
    { key: "empty;0;0;0", bytes: new Uint8Array(0) },
  ];

  /** The address that an answer to a session init names for a session on `server`. */
  const addressOn = (server: FakeAugLoop) => `${server.url.replace(/^ws:/, "http:")}v2/session`;
  /** Close the socket of the test's session, and wait until the client has connected to the session again. */
  const reconnect = async () => {
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2 && fake.of("AnnotationActivationMessage").length === 4, "the reconnect");
  };

  it("takes blobs in one POST to /files on the session's host: the token, the session's key and origin, the blobs' size, and one part for each blob", async () => {
    const c = await connect();
    const other = await AugLoopConnection.open({ client: CLIENT, getToken: async () => "entra-token" });
    open.push(other);
    expect([c.sessionKey, other.sessionKey]).toEqual(["key-1", "key-2"]);
    expect(await c.upload(BLOBS)).toBe(3);
    expect(fake.uploads).toHaveLength(1);
    const [upload] = fake.uploads;
    expect([upload.method, upload.path, upload.headers.host]).toEqual(["POST", "/files", new URL(fake.url).host]);
    expect(upload.headers).toMatchObject({ authorization: "Bearer entra-token", "x-session-key": "key-1", "x-origin": "ORIGIN-1", "x-total-length": "14" });
    expect(upload.headers["content-type"]).toMatch(/^multipart\/mixed; boundary=[^\s;]+$/);
    expect(upload.wellFormed).toBe(true);
    expect(upload.parts.map((part) => part.headers)).toEqual(BLOBS.map(({ key, bytes }) => ({ "content-type": "application/octet-stream", "content-length": String(bytes.length), "x-key": key })));
    expect(upload.parts.map((part) => [...part.bytes])).toEqual(BLOBS.map(({ bytes }) => [...bytes]));
    // The session's store has them under their keys, and the store of the other session has none.
    expect([...fake.stores.keys()]).toEqual(["key-1"]);
    expect([...fake.stores.get("key-1")!.keys()]).toEqual(BLOBS.map(({ key }) => key));
  });

  it("says how many parts it took, which `upload` resolves to", async () => {
    const c = await connect();
    fake.uploadedPartsCount = 2;
    expect(await c.upload(BLOBS)).toBe(2);
  });

  it("takes blobs with an answer of success that names no count: `upload` resolves to the number of blobs sent", async () => {
    const c = await connect();
    for (const text of ["{}", "<html>ok</html>", "", `{"uploadedPartsCount":"2"}`]) {
      fake.uploadText = text;
      expect(await c.upload(BLOBS)).toBe(3);
    }
    expect(fake.uploads.map((upload) => upload.answered)).toEqual([200, 200, 200, 200]);
  });

  it("takes an upload on the host that the answer to the session init names for the session, at /files", async () => {
    const host = await fakeAugLoop();
    try {
      fake.sessionUrlBase = addressOn(host);
      const c = await connect();
      expect(await c.upload(BLOBS)).toBe(3);
      expect(fake.uploads).toHaveLength(0);
      expect(host.uploads.map((upload) => [upload.method, upload.path, upload.sessionKey])).toEqual([["POST", "/files", "key-1"]]);
    } finally {
      await host.close();
    }
  });

  it("takes an upload on the host of the session's slice when no answer to a session init named an address for the session", async () => {
    const slice = await fakeAugLoop();
    try {
      // The fake names the session's slice at `<url>slice`: on the other server.
      fake.url = slice.url;
      const c = await connect();
      expect(await c.upload(BLOBS)).toBe(3);
      expect(fake.uploads).toHaveLength(0);
      expect(slice.uploads.map((upload) => [upload.method, upload.path, upload.sessionKey])).toEqual([["POST", "/files", "key-1"]]);
    } finally {
      await slice.close();
    }
  });

  it.each([
    ["the address that the answer to the session init names for the session is an https: one", { sessionUrlBase: "https://slice.invalid/v2/session" }],
    ["no answer named an address for the session and the address of its slice is a wss: one", { url: "wss://slice.invalid/" }],
  ])("takes an upload over https when %s", async (_when, addresses) => {
    Object.assign(fake, addresses);
    const c = await connect();
    const sent = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response(`{"uploadedPartsCount":3}`));
    expect(await c.upload(BLOBS)).toBe(3);
    expect(sent.mock.calls.map(([url]) => String(url))).toEqual(["https://slice.invalid/files"]);
  });

  it("takes an upload on the host that the answer to the first session init named, after a reconnect whose answer names the same slice and no address for the session", async () => {
    const host = await fakeAugLoop();
    try {
      fake.sessionUrlBase = addressOn(host);
      const c = await connect();
      await reconnect();
      expect(fake.paths).toEqual(["/", "/slice"]);
      expect(await c.upload(BLOBS)).toBe(3);
      expect(fake.uploads).toHaveLength(0);
      expect(host.uploads.map((upload) => [upload.method, upload.path, upload.sessionKey])).toEqual([["POST", "/files", "key-1"]]);
    } finally {
      await host.close();
    }
  });

  it("takes an upload on the host that a reconnect's answer names for the session, and not on the host that the answer to the first session init named", async () => {
    const host = await fakeAugLoop();
    try {
      fake.sessionUrlBase = addressOn(fake);
      fake.reconnectSessionUrlBase = addressOn(host);
      const c = await connect();
      await reconnect();
      expect(await c.upload(BLOBS)).toBe(3);
      expect(fake.uploads).toHaveLength(0);
      expect(host.uploads.map((upload) => [upload.method, upload.path, upload.sessionKey])).toEqual([["POST", "/files", "key-1"]]);
    } finally {
      await host.close();
    }
  });

  it("takes an upload on the host of the session's new slice, and not on the host that the answer to the first session init named, after a reconnect whose answer names another slice and no address for the session", async () => {
    const slice = await fakeAugLoop();
    try {
      fake.sessionUrlBase = addressOn(fake);
      const c = await connect();
      fake.url = slice.url; // the reconnect's answer names the session's slice on the other server
      await reconnect();
      expect(await c.upload(BLOBS)).toBe(3);
      expect(fake.uploads).toHaveLength(0);
      expect(slice.uploads.map((upload) => [upload.method, upload.path, upload.sessionKey])).toEqual([["POST", "/files", "key-1"]]);
    } finally {
      await slice.close();
    }
  });

  it.each([
    ["is no URL", "/v2/session"],
    ["begins with a host and a port and has no scheme", "host.example:443/v2/session"],
    ["is a file: URL", "file:///v2/session"],
  ])("gets no request when the address that the answer to the session init named for the session %s: the session opens, and an upload rejects", async (_what, address) => {
    fake.sessionUrlBase = address;
    const c = await connect();
    expect(c.alive).toBe(true);
    const sent = vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("a request was sent"));
    await expect(c.upload(BLOBS)).rejects.toThrow(`AugLoop: the session's address is no http, https, ws or wss URL (${address})`);
    expect(sent).not.toHaveBeenCalled();
  });

  it("takes no blobs on a closed connection: no request is sent", async () => {
    const c = await connect();
    c.close();
    await expect(c.upload(BLOBS)).rejects.toThrow(/not connected/);
    expect(fake.uploads).toHaveLength(0);
  });

  /** A session whose token is asked for a second time by `upload`, and that second ask, which the test answers. */
  const connectedForUpload = async () => {
    let asked = 0;
    let answer!: (token: string) => void;
    const c = await connect(() => (++asked === 1 ? Promise.resolve("entra-token") : new Promise<string>((resolve) => { answer = resolve; })));
    return { c, asked: () => asked, answer: (token: string) => answer(token) };
  };

  it("takes no blobs when the connection was closed while the upload's token was being fetched: the upload rejects before the token has come, and no request is sent", async () => {
    const { c, asked, answer } = await connectedForUpload();
    const uploading = c.upload(BLOBS);
    uploading.catch(() => {});
    await fake.until(() => asked() === 2, "the upload's ask for a token");
    c.close();
    await expect(uploading).rejects.toThrow(/not connected/);
    answer("entra-token");
    await new Promise((r) => setTimeout(r, 20)); // time for a request with that token to arrive, if one were sent
    expect(fake.uploads).toHaveLength(0);
  });

  it("takes no blobs when the caller aborted while the upload's token was being fetched: the upload rejects before the token has come, and no request is sent", async () => {
    const { c, asked, answer } = await connectedForUpload();
    const stop = new AbortController();
    const uploading = c.upload(BLOBS, stop.signal);
    uploading.catch(() => {});
    await fake.until(() => asked() === 2, "the upload's ask for a token");
    stop.abort(new Error("the caller's own reason"));
    await expect(uploading).rejects.toMatchObject({ name: "AbortError" });
    answer("entra-token");
    await new Promise((r) => setTimeout(r, 20)); // time for a request with that token to arrive, if one were sent
    expect(fake.uploads).toHaveLength(0);
    expect(c.alive).toBe(true);
  });

  it("takes no blobs for a caller that has aborted already: no token is asked for, and no request is sent", async () => {
    const { c, asked } = await connectedForUpload();
    await expect(c.upload(BLOBS, AbortSignal.abort(new Error("the caller's own reason")))).rejects.toMatchObject({ name: "AbortError" });
    expect(asked()).toBe(1);
    expect(fake.uploads).toHaveLength(0);
  });

  it.each(["a\r\nx-key: b", "a\nb", "a\rb"])("takes none of an upload's blobs when a blob's key has a line break (%j): the upload rejects, no token is asked for, and no request is sent", async (key) => {
    const { c, asked } = await connectedForUpload();
    await expect(c.upload([...BLOBS, { key, bytes: new Uint8Array(1) }])).rejects.toThrow(`AugLoop: a blob's key has a line break (${JSON.stringify(key)})`);
    expect(asked()).toBe(1);
    expect(fake.uploads).toHaveLength(0);
  });

  it("gets no request for an upload of no blobs: `upload` resolves to 0 without asking for a token, and rejects for a caller that has aborted already and on a closed connection", async () => {
    const { c, asked } = await connectedForUpload();
    expect(await c.upload([])).toBe(0);
    await expect(c.upload([], AbortSignal.abort())).rejects.toMatchObject({ name: "AbortError" });
    c.close();
    await expect(c.upload([])).rejects.toThrow(/not connected/);
    expect(asked()).toBe(1);
    expect(fake.uploads).toHaveLength(0);
  });

  describe("an upload that fails", () => {
    afterEach(() => { vi.useRealTimers(); });

    /** An open session, and from then on timers that run only when the test advances them: the waits between an upload's tries are 500 ms and 1 s. */
    const connected = async () => {
      const c = await connect();
      vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
      return c;
    };
    /** Advance the timers by `ms`, 10 ms at a time: the requests and their answers arrive meanwhile. */
    const pass = async (ms: number) => {
      for (let passed = 0; passed < ms; passed += 10) await vi.advanceTimersByTimeAsync(10);
    };
    /** Advance the timers, 10 ms at a time, until `check` holds or `limit` ms have passed. Resolves to the time that passed. */
    const passUntil = async (check: () => boolean, limit = 10_000) => {
      let passed = 0;
      for (; !check() && passed < limit; passed += 10) await vi.advanceTimersByTimeAsync(10);
      return passed;
    };
    /** How an upload ended, once it has ended: the number of parts taken, or the error. */
    const outcomeOf = (uploading: Promise<number>) => {
      const outcome: { taken?: number; error?: Error; settled: boolean } = { settled: false };
      uploading.then((taken) => Object.assign(outcome, { taken, settled: true }), (error: Error) => Object.assign(outcome, { error, settled: true }));
      return outcome;
    };

    /** From then on a request gets no answer: it ends when the signal that it was sent with aborts, and never when it was sent without one. */
    const unanswered = () => vi.spyOn(globalThis, "fetch").mockImplementation((_url, init) => new Promise<Response>((_resolve, reject) => {
      const signal = init?.signal;
      signal?.addEventListener("abort", () => reject(signal.reason), { once: true });
    }));

    it("is tried again 500 ms after an HTTP 500, and resolves with the second try's answer", async () => {
      const c = await connected();
      fake.uploadAnswer = () => (fake.uploads.length === 0 ? 500 : 200);
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      const waited = await passUntil(() => fake.uploads.length === 2);
      expect(waited).toBeGreaterThanOrEqual(500);
      expect(waited).toBeLessThan(1_000);
      await passUntil(() => outcome.settled);
      expect(outcome.taken).toBe(3);
      expect(fake.uploads.map((upload) => upload.answered)).toEqual([500, 200]);
      // The second request has the headers and the parts of the first, and the store has the three blobs.
      expect(fake.uploads[1]).toEqual({ ...fake.uploads[0], answered: 200 });
      expect(fake.stores.get("key-1")!.size).toBe(3);
    });

    it("is tried again on the host that a reconnect's answer named after the first try", async () => {
      const slice = await fakeAugLoop();
      try {
        const c = await connected();
        // The session's socket closes during the first try, and the reconnect's answer names the session's slice on the other server.
        fake.uploadAnswer = () => { fake.url = slice.url; fake.drop(); return 500; };
        const outcome = outcomeOf(c.upload(BLOBS));
        await passUntil(() => fake.uploads.length === 1);
        while (!c.connectedSince) await vi.advanceTimersByTimeAsync(0); // the reconnect ends before the wait for the second try does
        await passUntil(() => outcome.settled);
        expect(outcome.taken).toBe(3);
        expect(fake.uploads.map((upload) => upload.answered)).toEqual([500]);
        expect(slice.uploads.map((upload) => [upload.method, upload.path, upload.sessionKey, upload.answered])).toEqual([["POST", "/files", "key-1", 200]]);
      } finally {
        await slice.close();
      }
    });

    it("is tried again after a try that got no answer, and after one that got an HTTP 407, which `fetch` reports as no answer", async () => {
      const c = await connected();
      fake.uploadAnswer = () => (["reset", 407, 200] as const)[fake.uploads.length];
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      expect(await passUntil(() => fake.uploads.length === 2)).toBeGreaterThanOrEqual(500);
      await passUntil(() => outcome.settled);
      expect(outcome.taken).toBe(3);
      expect(fake.uploads.map((upload) => upload.answered)).toEqual(["reset", 407, 200]);
    });

    it.each([["no signal", undefined], ["a signal", new AbortController().signal]])("is tried again after a try whose answer didn't come within 30 s, when its caller has %s", async (_what, signal) => {
      const c = await connected();
      const limit = new AbortController();
      const limits = vi.spyOn(AbortSignal, "timeout").mockReturnValueOnce(limit.signal);
      const sent = unanswered();
      const outcome = outcomeOf(c.upload(BLOBS, signal));
      await passUntil(() => sent.mock.calls.length === 1);
      expect(limits.mock.calls).toEqual([[30_000]]);
      sent.mockRestore(); // the next try's request goes to the fake, which answers it
      limit.abort(new DOMException("The operation was aborted due to timeout", "TimeoutError"));
      expect(await passUntil(() => fake.uploads.length === 1)).toBeGreaterThanOrEqual(500);
      await passUntil(() => outcome.settled);
      expect(outcome.taken).toBe(3);
    });

    it("rejects after three tries that each got an HTTP 500, the third 1 s after the second, and names the status", async () => {
      const c = await connected();
      fake.uploadAnswer = () => 500;
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      expect(await passUntil(() => fake.uploads.length === 2)).toBeGreaterThanOrEqual(500);
      const waited = await passUntil(() => fake.uploads.length === 3);
      expect(waited).toBeGreaterThanOrEqual(1_000);
      expect(waited).toBeLessThan(2_000);
      await passUntil(() => outcome.settled, 400); // no wait follows the last try
      expect(outcome.error?.message).toBe("AugLoop: HTTP 500 putting 3 blob(s) into the session's store");
      await pass(2_500);
      expect(fake.uploads).toHaveLength(3);
      expect(fake.stores.size).toBe(0);
    });

    it("rejects after three tries that got no answer, and names the failure", async () => {
      const c = await connected();
      fake.uploadAnswer = () => "reset";
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => outcome.settled);
      expect(outcome.error?.message).toMatch(/^AugLoop: fetch failed \([^)]+\) putting 3 blob\(s\) into the session's store$/);
      expect(fake.uploads.map((upload) => upload.answered)).toEqual(["reset", "reset", "reset"]);
    });

    it.each([403, 600])("rejects at once on an HTTP %d: a status that is no 5xx is not tried again", async (status) => {
      const c = await connected();
      fake.uploadAnswer = () => status;
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      await passUntil(() => outcome.settled, 400);
      expect(outcome.error?.message).toBe(`AugLoop: HTTP ${status} putting 3 blob(s) into the session's store`);
      await pass(2_500);
      expect(fake.uploads).toHaveLength(1);
    });

    it("rejects at once on an HTTP 302 and names the status: no request is sent to the address that the answer names", async () => {
      const c = await connected();
      // A request to that address would be answered with a success that names no count, as one for a web page is.
      fake.uploadAnswer = (upload) => (upload.path === "/files" ? 302 : 200);
      fake.uploadLocation = "/page";
      fake.uploadText = "<html>a page</html>";
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      await passUntil(() => outcome.settled, 400);
      expect(outcome.error?.message).toBe("AugLoop: HTTP 302 putting 3 blob(s) into the session's store");
      await pass(2_500);
      expect(fake.uploads.map((upload) => upload.path)).toEqual(["/files"]);
    });

    it.each([403, 600])("rejects at once on an HTTP %d whose text doesn't come whole, and names the status", async (status) => {
      const c = await connected();
      fake.uploadAnswer = () => status;
      fake.uploadBreaksOff = true;
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      await passUntil(() => outcome.settled, 400);
      expect(outcome.error?.message).toBe(`AugLoop: HTTP ${status} putting 3 blob(s) into the session's store`);
      await pass(2_500);
      expect(fake.uploads).toHaveLength(1);
    });

    it.each([500, 599, 200])("is tried again after an HTTP %d whose text doesn't come whole", async (status) => {
      const c = await connected();
      fake.uploadAnswer = () => (fake.uploads.length === 0 ? status : 200);
      fake.uploadBreaksOff = true;
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      fake.uploadBreaksOff = false;
      expect(await passUntil(() => fake.uploads.length === 2)).toBeGreaterThanOrEqual(500);
      await passUntil(() => outcome.settled);
      expect(outcome.taken).toBe(3);
      expect(fake.uploads.map((upload) => upload.answered)).toEqual([status, 200]);
    });

    it("rejects when the connection was closed before a try's answer came, also when that answer is a success", async () => {
      const c = await connected();
      // This `fetch` ignores its signal, so its answer comes although the connection has closed.
      const sent = vi.spyOn(globalThis, "fetch").mockImplementation(async () => { c.close(); return new Response(`{"uploadedPartsCount":3}`); });
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => outcome.settled, 400);
      expect(outcome.error?.message).toBe("AugLoop: the connection closed during the upload");
      expect(sent).toHaveBeenCalledTimes(1);
    });

    it("rejects without another try when the connection is closed during a try that has had no answer yet, and doesn't wait for that answer", async () => {
      const c = await connected();
      const sent = unanswered();
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => sent.mock.calls.length === 1);
      expect(outcome.settled).toBe(false);
      c.close();
      await passUntil(() => outcome.settled, 100);
      expect(outcome.error?.message).toBe("AugLoop: the connection closed during the upload");
      await pass(2_500);
      expect(sent).toHaveBeenCalledTimes(1);
    });

    it("rejects without another try when its caller aborts during the wait between two tries, and doesn't wait for that wait's end", async () => {
      const c = await connected();
      fake.uploadAnswer = () => 500;
      const stop = new AbortController();
      const outcome = outcomeOf(c.upload(BLOBS, stop.signal));
      await passUntil(() => fake.uploads.length === 1);
      await pass(250); // the client has the answer, and half of its wait has passed
      expect(outcome.settled).toBe(false);
      stop.abort(new Error("the caller's own reason"));
      await passUntil(() => outcome.settled, 100); // the abort ends the wait
      expect(outcome.error?.name).toBe("AbortError");
      await pass(2_500);
      expect(fake.uploads).toHaveLength(1);
    });

    it("rejects without another try when its caller aborts during a try, with an AbortError whatever the caller's reason", async () => {
      const c = await connected();
      const stop = new AbortController();
      fake.uploadAnswer = () => { stop.abort(new Error("the caller's own reason")); return 500; };
      const outcome = outcomeOf(c.upload(BLOBS, stop.signal));
      await passUntil(() => outcome.settled, 400);
      expect(outcome.error?.name).toBe("AbortError");
      await pass(2_500);
      expect(fake.uploads).toHaveLength(1);
    });

    it("rejects with an AbortError when its caller aborts during the third try", async () => {
      const c = await connected();
      const stop = new AbortController();
      fake.uploadAnswer = () => { if (fake.uploads.length === 2) stop.abort(); return 500; };
      const outcome = outcomeOf(c.upload(BLOBS, stop.signal));
      await passUntil(() => outcome.settled);
      expect(outcome.error?.name).toBe("AbortError");
      expect(fake.uploads).toHaveLength(3);
    });

    it("rejects without another try when its caller aborts during a try that has had no answer yet, and doesn't wait for that answer", async () => {
      const c = await connected();
      const sent = unanswered();
      const stop = new AbortController();
      const outcome = outcomeOf(c.upload(BLOBS, stop.signal));
      await passUntil(() => sent.mock.calls.length === 1);
      expect(outcome.settled).toBe(false);
      stop.abort(new Error("the caller's own reason"));
      await passUntil(() => outcome.settled, 100);
      expect(outcome.error?.name).toBe("AbortError");
      await pass(2_500);
      expect(sent).toHaveBeenCalledTimes(1);
    });

    it("rejects without another try when the connection is closed during the wait between two tries", async () => {
      const c = await connected();
      fake.uploadAnswer = () => 500;
      const outcome = outcomeOf(c.upload(BLOBS));
      await passUntil(() => fake.uploads.length === 1);
      await pass(250);
      expect(outcome.settled).toBe(false);
      c.close();
      await passUntil(() => outcome.settled, 100); // the close ends the wait
      expect(outcome.error?.message).toMatch(/not connected/);
      await pass(2_500);
      expect(fake.uploads).toHaveLength(1);
    });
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

  it("doesn't get an ask again that the server hadn't answered when the socket closed, and gets on its new socket one that was made meanwhile", async () => {
    fake.reconnectDelayMs = 50;
    const c = await connect();
    const asks = () => fake.of("Internal_GetAnnotationsRequestMessage").map((m) => [m.messageId, m.socketNumber]);
    const unanswered = c.ask("My_Annotation", "My_Signal", [], { n: 1 }); // the fake answers no ask
    await fake.until(() => asks().length === 1, "the first ask");
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
    const waiting = c.ask("My_Annotation", "My_Signal", [], { n: 2 });
    await fake.until(() => asks().some(([messageId]) => messageId === waiting), "the ask that waited");
    expect(asks()).toEqual([[unanswered, 1], [waiting, 2]]);
    // It waited until the annotations were activated again.
    const order = fake.received.filter((m) => m.socketNumber === 2).map((m) => m.H_.T_.replace("AugLoop_Session_Protocol_", ""));
    expect(order).toEqual(["SessionInitMessage", "AnnotationActivationMessage", "AnnotationActivationMessage", "Internal_GetAnnotationsRequestMessage"]);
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

  it("is tried ten times while an upload goes on over it", async () => {
    // The upload goes on until the connection closes: its token never comes.
    let asked = 0;
    const c = await connect(() => (++asked === 1 ? Promise.resolve("entra-token") : new Promise<string>(() => {})));
    c.upload([{ key: "text;5;5;0", bytes: new Uint8Array(Buffer.from("hello")) }]).catch(() => {});
    let closed = false;
    c.listen(() => {}, () => { closed = true; });
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      fake.refusedConnects = 100;
      fake.drop();
      while (!closed) await vi.advanceTimersByTimeAsync(100);
      expect(fake.connectsRefused).toBe(10);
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

  describe("opened with another idle time (idleCloseMs)", () => {
    beforeEach(() => { vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout", "setInterval", "clearInterval", "Date"] }); });
    afterEach(() => { vi.useRealTimers(); });

    const opened = async (idleCloseMs: number, getToken: () => Promise<string> = async () => "entra-token") => {
      let c: AugLoopConnection | undefined;
      void AugLoopConnection.open({ client: CLIENT, getToken, idleCloseMs }).then((connection) => { c = connection; open.push(connection); });
      while (!c) await vi.advanceTimersByTimeAsync(1);
      return c;
    };
    const minutes = async (n: number) => { for (let i = 0; i < n * 4; i++) await vi.advanceTimersByTimeAsync(15_000); };
    const BLOB = [{ key: "text;5;5;0", bytes: new Uint8Array(Buffer.from("hello")) }];

    it("closes itself after that time without a turn, when it is shorter than 10 minutes", async () => {
      const c = await opened(2 * 60_000);
      await minutes(1.75);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    });

    it("stays open past 10 minutes when that time is longer, and closes itself after it", async () => {
      const c = await opened(25 * 60_000);
      await minutes(10.5);
      expect(c.alive).toBe(true);
      await minutes(14.25);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    });

    it("counts that time from the end of a turn, and from the end of an upload", async () => {
      const c = await opened(25 * 60_000);
      const letGo = c.hold();
      await minutes(30);
      expect(c.alive).toBe(true);
      letGo();
      await minutes(20);
      expect(c.alive).toBe(true);
      expect(await c.upload(BLOB)).toBe(1);
      await minutes(24.75);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    });

    it("stays open during an upload that takes longer than that time, and counts the time from the upload's end", async () => {
      const c = await opened(1_000);
      // Three tries: the second 0.5 s after the answer to the first, and the third 1 s after the answer to the second.
      fake.uploadAnswer = () => (fake.uploads.length < 2 ? 500 : 200);
      let outcome: number | Error | undefined;
      void c.upload(BLOB).then((taken) => { outcome = taken; }, (error: Error) => { outcome = error; });
      for (let passed = 0; outcome === undefined && passed < 10_000; passed += 10) await vi.advanceTimersByTimeAsync(10);
      expect(outcome).toBe(1);
      expect(fake.uploads).toHaveLength(3);
      expect(c.alive).toBe(true);
      await vi.advanceTimersByTimeAsync(750);
      expect(c.alive).toBe(true);
      await vi.advanceTimersByTimeAsync(500);
      expect(c.alive).toBe(false);
    });

    it("counts that time from the end of an upload that was refused", async () => {
      const c = await opened(2 * 60_000);
      await minutes(1.5);
      fake.uploadAnswer = () => 403;
      await expect(c.upload(BLOB)).rejects.toThrow("AugLoop: HTTP 403 putting 1 blob(s) into the session's store");
      await minutes(1.75);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    });

    it("counts that time from the end of an upload whose token couldn't be got, for which no request was sent", async () => {
      let asked = 0;
      const c = await opened(2 * 60_000, () => (++asked === 1 ? Promise.resolve("entra-token") : Promise.reject(new Error("no token"))));
      await minutes(1.5);
      await expect(c.upload(BLOB)).rejects.toThrow("no token");
      expect(fake.uploads).toHaveLength(0);
      await minutes(1.75);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    });

    it("stays open while an upload's token is being fetched, and counts that time from the caller's abort when the token never comes", async () => {
      let asked = 0;
      const c = await opened(2 * 60_000, () => (++asked === 1 ? Promise.resolve("entra-token") : new Promise<string>(() => {})));
      const stop = new AbortController();
      c.upload(BLOB, stop.signal).catch(() => {});
      await minutes(3);
      expect([asked, c.alive]).toEqual([2, true]);
      stop.abort();
      await minutes(1.75);
      expect(c.alive).toBe(true);
      await minutes(0.5);
      expect(c.alive).toBe(false);
    });

    it("takes a time that is no number above 0 as the default, 10 minutes", async () => {
      // The last one is a string, which only a caller in JavaScript can pass: compared with a number, it counts as 60,000.
      for (const time of [0, -1, Number.NaN, "60000" as unknown as number]) {
        const c = await opened(time);
        await minutes(9.75);
        expect(c.alive).toBe(true);
        await minutes(0.5);
        expect(c.alive).toBe(false);
      }
    });

    it("counts a time above the longest delay that a timer can have as that delay: opened with `Infinity`, it is open an hour later", async () => {
      const timers = vi.spyOn(globalThis, "setTimeout");
      const c = await opened(Infinity);
      const idleTime = timers.mock.lastCall?.[1]; // the idle time's timer is the last one that is set when a session opens
      vi.restoreAllMocks();
      expect(idleTime).toBe(2 ** 31 - 1);
      await minutes(60);
      expect(c.alive).toBe(true);
    });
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
