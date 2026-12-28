import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { AetherSession, containerConfig, resetRuntimeEndpoint, resetRuntimeTracking, runtimeCatalog, runtimeEffort, runtimeFailure, runtimeModelEfforts, sseEvents, textItems, trackRuntimeConversations } from "./aether.js";
import { RuntimeLedger } from "./runtime-ledger.js";

const RUNTIME = "https://runtime.test";
const token = `h.${Buffer.from(JSON.stringify({ tid: "t1", oid: "o1" })).toString("base64url")}.s`;

interface Call {
  url: string;
  method: string;
  headers: Record<string, string>;
  body?: any;
}

/** A scripted runtime: each subscribe answers with the next stream, built from the posted message's ID. */
function fakeRuntime(streams: Array<(mid: string) => string[]>, modelsResponse: (init: RequestInit) => Response | Promise<Response> = () => Response.json({ models: [{ id: "opus-5.5" }, { id: "sonnet-5.5" }], auto_health_buckets: ["anthropic"] })) {
  const calls: Call[] = [];
  let mid = "";
  const fetchImpl = vi.fn(async (input: string | URL, init: RequestInit = {}) => {
    const url = String(input);
    const headers = Object.fromEntries(Object.entries((init.headers ?? {}) as Record<string, string>).map(([k, v]) => [k.toLowerCase(), v]));
    const call: Call = { url, method: init.method ?? "GET", headers, body: init.body ? JSON.parse(String(init.body)) : undefined };
    calls.push(call);
    if (url.endsWith("/v1/routing")) return Response.json({ endpoint: RUNTIME, geo: "unitedstates" });
    if (url === `${RUNTIME}/v1/prewarm`) return Response.json({ status: "accepted" });
    if (call.method === "DELETE" && url.startsWith(`${RUNTIME}/v1/conversations/`)) return new Response(null, { status: 204 });
    if (url === `${RUNTIME}/v1/models`) return modelsResponse(init);
    if (url === `${RUNTIME}/v1/messages` && /model=gpt-gone/.test(headers["x-container-config"] ?? "")) {
      return Response.json({ detail: { type: "error", code: "MODEL_NOT_IN_CATALOG", message: "Model 'gpt-gone:copilot' is not a known catalog entry.", model: "gpt-gone:copilot" } }, { status: 400 });
    }
    if (url === `${RUNTIME}/v1/messages`) {
      mid = call.body.messageId;
      return Response.json({ id: "100-2", messageId: mid, streamId: "s1", status: "accepted" }, { status: 202 });
    }
    if (url === `${RUNTIME}/v1/subscribe`) {
      const chunks = (streams.shift() ?? (() => []))(mid);
      const encoder = new TextEncoder();
      return new Response(new ReadableStream({
        start(controller) {
          for (const c of chunks) controller.enqueue(encoder.encode(c));
          controller.close();
        },
      }), { headers: { "content-type": "text/event-stream" } });
    }
    return new Response("not found", { status: 404 });
  });
  return { calls, fetchImpl };
}

let seq = 0;
const ev = (event: string, data: unknown, id = `seq:${++seq}`) => `id: ${id}\r\nevent: ${event}\r\ndata: ${JSON.stringify(data)}\r\n\r\n`;

/** One run: text from an earlier run first (not this one's), then this run's deltas, cost and end. */
const answered = (deltas: string[], end: Record<string, unknown> = { st: "ok", tc: 0 }) => (mid: string) => [
  `event: session\ndata: {"sid":"x"}\n\n`,
  ev("q", { mid }),
  ev("dx", { t: "an earlier run's tail" }),
  ev("rl", { st: "started", mid }),
  ...deltas.map((t) => ev("dx", { t })),
  ev("cq", { d: 0.25, r: mid, m: "gpt-6.2-sol" }),
  ev("cq", { d: 9, r: "someone-else" }),
  ev("fr", { stop: "end_turn", mid: `${mid}:2:abc`, content: deltas.join("") }),
  ev("uv", { type: "session_stop", id: `${mid}:3:def` }),
  ev("rl", { ...end, mid }),
];

async function drain(stream: AsyncIterable<string>): Promise<string[]> {
  const out: string[] = [];
  for await (const d of stream) out.push(d);
  return out;
}

beforeEach(() => {
  seq = 0;
  resetRuntimeEndpoint();
});
afterEach(() => vi.unstubAllGlobals());

describe("AetherSession", () => {
  it("streams a Cowork run's text, with its credits, and nothing from an earlier run", async () => {
    const { calls, fetchImpl } = fakeRuntime([answered(["Hel", "lo"])]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const stream = await session.run("hi", "gpt-6.2-sol");
    expect(await drain(stream)).toEqual(["Hel", "lo"]);
    expect(stream.fullText).toBe("Hello");
    expect(stream.credits).toBe(0.25);
    expect(stream.result).toEqual({ value: "Success" });
    expect(session.turnCount).toBe(1);

    const message = calls.find((c) => c.url.endsWith("/v1/messages"))!;
    expect(message.body).toMatchObject({ content: [{ text: "hi", type: "text" }], conversationId: `t1:o1:${session.conversationId}`, queue: true, role: "user" });
    expect(message.headers["x-container-config"]).toBe("renderUi=true;durableArtifactsEnabled=true;acceptLanguage=en-us;model=gpt-6.2-sol:copilot");
    expect(message.headers["x-container-type"]).toBeUndefined();
    // The stream is read from the message on, so only this turn comes back.
    expect(calls.find((c) => c.url.endsWith("/v1/subscribe"))!.headers["last-event-id"]).toBe("100-2");
  });

  it("opens Code sessions with its container, the runtime's model ID and the request's effort, prewarming each conversation once", async () => {
    const { calls, fetchImpl } = fakeRuntime([answered(["a"]), answered(["b"]), answered(["c"])]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "code", getToken: async () => token });
    await drain(await session.run("one", "claude-opus-5.5", undefined, true, [], undefined, { reasoningEffort: "high" }));
    await drain(await session.run("two", "claude-opus-5.5"));
    session.newConversation();
    await drain(await session.run("three", "claude-opus-5.5"));

    const messages = calls.filter((c) => c.url.endsWith("/v1/messages"));
    expect(messages[0].headers["x-container-type"]).toBe("copilot");
    expect(messages[0].headers["x-container-config"]).toBe("appGenerationEnabled=true;appGenerationConnectorsEnabled=true;model=opus-5.5;reasoningEffort=high");
    expect(messages[1].headers["x-container-config"]).toMatch(/reasoningEffort=medium$/);
    expect(messages[0].body.conversationId).toMatch(/^code-[0-9a-f-]{36}$/);
    expect(messages[1].body.conversationId).toBe(messages[0].body.conversationId);
    expect(messages[2].body.conversationId).not.toBe(messages[0].body.conversationId);
    expect(calls.filter((c) => c.url.endsWith("/v1/prewarm"))).toHaveLength(2);
  });

  it("reads a long prompt's refusal as too long, and any other failure as a failed turn", async () => {
    const refusal = { st: "fail", code: "engine.v2_refusal", err: "This request couldn't be completed." };
    const { fetchImpl } = fakeRuntime([answered([], refusal), answered([], refusal)]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const long = await session.run("x".repeat(500_000));
    await drain(long);
    expect(long.result).toMatchObject({ value: "InvalidRequest", errorCode: "InputTokenLimitExceeded" });
    const short = await session.run("hi");
    await drain(short);
    expect(short.result).toMatchObject({ value: "InternalError", errorCode: "engine.v2_refusal" });
    expect(short.turnState).toBe("Failed");
  });

  it("counts the run's charge when it lands just after the run ends, not only the title's", async () => {
    const { fetchImpl } = fakeRuntime([(mid) => [
      ev("rl", { st: "started", mid }),
      ev("cq", { d: 0.01, r: mid, t: mid, m: "claude-haiku-5-5" }), // the title, under the message's ID
      ev("dx", { t: "1, 2, 3" }),
      ev("rl", { st: "ok", mid }),
      ev("cq", { d: 2.5, r: mid, t: "run-1", m: "claude-sonnet-5-5" }),
      ev("cq", { d: 0.004, r: mid, t: "run-1", m: "claude-haiku-5-5" }), // a later follow-up suggestion: not waited for
    ]]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "code", getToken: async () => token });
    const stream = await session.run("Count to 3.", "claude-sonnet-5.5");
    expect(await drain(stream)).toEqual(["1, 2, 3"]);
    expect(stream.credits).toBe(2.51);
  });

  it("deletes a conversation it leaves, after a while, unless M365_SAVE_HISTORY=1", async () => {
    const { calls, fetchImpl } = fakeRuntime([answered(["a"]), answered(["b"]), answered(["c"])]);
    vi.stubGlobal("fetch", fetchImpl);
    // By default the delete waits: another request may still be reading a run there.
    const patient = new AetherSession({ mode: "cowork", getToken: async () => token });
    await drain(await patient.run("zero"));
    patient.newConversation();
    await new Promise((r) => setTimeout(r, 20));
    expect(calls.filter((c) => c.method === "DELETE")).toHaveLength(0);

    const session = new AetherSession({ mode: "code", getToken: async () => token, discardDelayMs: 0 });
    session.newConversation(); // never used: nothing to delete
    await drain(await session.run("one"));
    const first = session.conversationId;
    session.newConversation();
    await vi.waitFor(() => expect(calls.filter((c) => c.method === "DELETE").map((c) => c.url)).toEqual([`${RUNTIME}/v1/conversations/${first}`]));
    expect(calls.find((c) => c.method === "DELETE")!.headers["x-container-type"]).toBe("copilot");
    process.env.M365_SAVE_HISTORY = "1";
    try {
      await drain(await session.run("two"));
      session.close();
      await new Promise((r) => setTimeout(r, 20));
      expect(calls.filter((c) => c.method === "DELETE")).toHaveLength(1);
    } finally {
      delete process.env.M365_SAVE_HISTORY;
    }
  });

  it("deletes once what proxies no longer running left, keeps a running one's, and lists its own until they're deleted", async () => {
    const { calls, fetchImpl } = fakeRuntime([answered(["a"])]);
    vi.stubGlobal("fetch", fetchImpl);
    const dir = mkdtempSync(join(tmpdir(), "runtime-ledger-"));
    try {
      const now = Date.now();
      const gone = new RuntimeLedger(dir, 2147483647); // no such process
      gone.add({ session: "c1", mode: "cowork", at: now });
      gone.add({ session: "code-c2", mode: "code", at: now });
      gone.add({ session: "too-old", mode: "cowork", at: now - 8 * 24 * 3_600_000 });
      gone.stop();
      const running = new RuntimeLedger(dir, process.ppid);
      running.add({ session: "theirs", mode: "cowork", at: now });
      running.stop();

      expect(await trackRuntimeConversations({ dir, getToken: async () => token })).toBe(2);
      expect(await trackRuntimeConversations({ dir, getToken: async () => token })).toBe(2);
      const deletes = calls.filter((c) => c.method === "DELETE");
      expect(deletes.map((c) => c.url)).toEqual([`${RUNTIME}/v1/conversations/c1`, `${RUNTIME}/v1/conversations/code-c2`]);
      expect(deletes[1].headers["x-container-type"]).toBe("copilot");
      const theirs = readdirSync(dir);
      expect(theirs).toEqual([expect.stringMatching(`^${process.ppid}-`)]);

      const session = new AetherSession({ mode: "cowork", getToken: async () => token, discardDelayMs: 0 });
      await drain(await session.run("hi"));
      const [file] = readdirSync(dir).filter((name) => !theirs.includes(name));
      const own = JSON.parse(readFileSync(join(dir, file), "utf8"));
      expect(own.conversations.map((e: { session: string }) => e.session)).toEqual([session.conversationId]);
      session.close();
      await vi.waitFor(() => expect(readdirSync(dir)).toEqual(theirs));
    } finally {
      resetRuntimeTracking();
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("deletes dead same-namespace leftovers at once even when a container file requires waiting, and deduplicates sessions", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const { calls, fetchImpl } = fakeRuntime([]);
    vi.stubGlobal("fetch", fetchImpl);
    const dir = mkdtempSync(join(tmpdir(), "runtime-ledger-"));
    try {
      const now = Date.now();
      const gone1 = new RuntimeLedger(dir, 2147483647);
      gone1.add({ session: "dup-session", mode: "cowork", at: now });
      gone1.stop();
      const gone2 = new RuntimeLedger(dir, 2147483646);
      gone2.add({ session: "dup-session", mode: "cowork", at: now });
      gone2.stop();
      writeFileSync(
        join(dir, `${process.pid}-container.json`),
        JSON.stringify({ pid: process.pid, where: "another container", written: now, conversations: [{ session: "container-left", mode: "code", at: now }] }),
      );

      const swept = trackRuntimeConversations({ dir, getToken: async () => token });
      // Immediate dead same-namespace leftover is deleted before the 5-minute wait finishes.
      await vi.waitFor(() => expect(calls.filter((c) => c.method === "DELETE").map((c) => c.url)).toEqual([`${RUNTIME}/v1/conversations/dup-session`]));

      await vi.advanceTimersByTimeAsync(5 * 60_000);
      expect(await swept).toBe(2);
      expect(calls.filter((c) => c.method === "DELETE").map((c) => c.url)).toEqual([
        `${RUNTIME}/v1/conversations/dup-session`,
        `${RUNTIME}/v1/conversations/container-left`,
      ]);
    } finally {
      resetRuntimeTracking();
      vi.useRealTimers();
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("reports each tool call the runtime's agent starts as reasoning, and only this run's", async () => {
    const { fetchImpl } = fakeRuntime([(mid) => [
      ev("ts", { tid: "c0", tn: "Bash", d: "an earlier run's step" }),
      ev("rl", { st: "started", mid }),
      ev("tho", { kind: "tool_call", tool: "web_search" }),
      ev("ts", { tid: "c1", tn: "mcp__core__web_search", d: "Node.js  LTS\nmajor", inp: "{}" }),
      ev("tx", { tid: "c1", tn: "mcp__core__web_search", ok: true, dur: 400 }),
      ev("ts", { tid: "c2", tn: "Bash", d: "x".repeat(300) }),
      ev("ts", { tid: "c3", tn: "Read" }),
      ev("dx", { t: "Done." }),
      ev("fr", { stop: "end_turn", mid: `${mid}:2:abc`, content: "Done." }),
      ev("rl", { st: "ok", tc: 3, mid }),
    ]]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const steps: string[] = [];
    const stream = await session.run("hi", "gpt-6.2-sol", undefined, false, [], undefined, { onReasoning: (d) => steps.push(d) });
    expect(await drain(stream)).toEqual(["Done."]);
    expect(steps).toEqual(["- web_search: Node.js LTS major\n", `- Bash: ${"x".repeat(199)}…\n`, "- Read\n"]);
    expect(stream.agentToolCalls).toBe(3);
  });

  it("keeps subscribing while each subscription brings something new", async () => {
    let events: string[] = [];
    // The stream closes after every second event: five subscriptions, more than a limit on all of them would allow.
    const { calls, fetchImpl } = fakeRuntime(Array.from({ length: 5 }, (_, i) => (mid: string) => {
      if (i === 0) events = answered(["a", "b", "c"])(mid).slice(3); // from `rl started` on: 9 events
      return events.slice(0, 2 * (i + 1));
    }));
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const stream = await session.run("hi");
    expect(await drain(stream)).toEqual(["a", "b", "c"]);
    expect(stream.result).toEqual({ value: "Success" });
    expect(calls.filter((c) => c.url.endsWith("/v1/subscribe"))).toHaveLength(5);
  }, 15_000);

  it("stops when the request is aborted while it waits to subscribe again", async () => {
    const ac = new AbortController();
    const { calls, fetchImpl } = fakeRuntime([(mid) => {
      setTimeout(() => ac.abort(), 100); // during the wait after this stream closes
      return answered(["a"])(mid).slice(0, 5);
    }]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const stream = await session.run("hi", "gpt-6.2-sol", ac.signal);
    expect(await drain(stream)).toEqual(["a"]);
    expect(stream.result).toBeNull();
    expect(calls.filter((c) => c.url.endsWith("/v1/subscribe"))).toHaveLength(1);
  });

  it("answers a model the catalog doesn't have with a refusal the handler turns into a 400", async () => {
    const { calls, fetchImpl } = fakeRuntime([]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const stream = await session.run("hi", "gpt-gone");
    expect(await drain(stream)).toEqual([]);
    expect(stream.result).toMatchObject({ value: "InvalidRequest", errorCode: "ModelNotInCatalog" });
    expect(session.turnCount).toBe(0);
    expect(calls.some((c) => c.url.endsWith("/v1/subscribe"))).toBe(false);
  });

  it("reads the runtime's catalog once per ten minutes, and gives null when it can't", async () => {
    const { calls, fetchImpl } = fakeRuntime([]);
    vi.stubGlobal("fetch", fetchImpl);
    expect(await runtimeCatalog(async () => token)).toEqual(["opus-5.5", "sonnet-5.5"]);
    expect(await runtimeCatalog(async () => token)).toEqual(["opus-5.5", "sonnet-5.5"]);
    expect(calls.filter((c) => c.url.endsWith("/v1/models"))).toHaveLength(1);
    resetRuntimeEndpoint();
    vi.stubGlobal("fetch", fakeRuntime([], () => new Response("down", { status: 503 })).fetchImpl);
    expect(await runtimeCatalog(async () => token)).toBeNull();
    expect(await runtimeModelEfforts("opus-5.5", async () => token)).toBeNull();
  });

  it("sends Codex's ultra as the model's highest effort, and lowers one the model doesn't take, by the catalog", async () => {
    // The catalog of Dec 15 2026: GPT-6.2 Sol (substrate) stops at xhigh, the others go to max.
    const models = () => Response.json({ models: [
      { id: "gpt-6.2-sol-substrate", supported_effort_levels: ["low", "medium", "high", "xhigh"] },
      { id: "gpt-6.2-astra", supported_effort_levels: ["low", "medium", "high", "xhigh", "max"] },
    ] });
    const { calls, fetchImpl } = fakeRuntime([answered(["a"]), answered(["b"]), answered(["c"])], models);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    await drain(await session.run("one", "gpt-6.2-astra", undefined, true, [], undefined, { reasoningEffort: "ultra" }));
    await drain(await session.run("two", "gpt-6.2-sol-substrate", undefined, true, [], undefined, { reasoningEffort: "ultra" }));
    await drain(await session.run("three", "gpt-6.2-sol-substrate", undefined, true, [], undefined, { reasoningEffort: "max" }));
    const efforts = calls.filter((c) => c.url.endsWith("/v1/messages")).map((c) => /reasoningEffort=(\w+)/.exec(c.headers["x-container-config"])?.[1]);
    expect(efforts).toEqual(["max", "xhigh", "xhigh"]);
    expect(calls.filter((c) => c.url.endsWith("/v1/models"))).toHaveLength(1);
  });

  it("gives a model's catalog levels as a copy, and null for a model with none or one not listed", async () => {
    const models = () => Response.json({ models: [
      { id: "gpt-6.2-sol-substrate", supported_effort_levels: ["low", "medium", "high", "xhigh"] },
      { id: "opus-5.5" },
    ] });
    const { calls, fetchImpl } = fakeRuntime([], models);
    vi.stubGlobal("fetch", fetchImpl);
    const levels = await runtimeModelEfforts("gpt-6.2-sol-substrate", async () => token);
    expect(levels).toEqual(["low", "medium", "high", "xhigh"]);
    levels!.pop();
    expect(await runtimeModelEfforts("gpt-6.2-sol-substrate", async () => token)).toEqual(["low", "medium", "high", "xhigh"]);
    expect(await runtimeModelEfforts("opus-5.5", async () => token)).toBeNull();
    expect(await runtimeModelEfforts("gpt-unknown", async () => token)).toBeNull();
    expect(calls.filter((c) => c.url.endsWith("/v1/models"))).toHaveLength(1);
  });

  it("sends ultra as max when the catalog can't be read", async () => {
    const { calls, fetchImpl } = fakeRuntime([answered(["a"])], () => new Response("down", { status: 503 }));
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    expect(await drain(await session.run("one", "gpt-6.2-astra", undefined, true, [], undefined, { reasoningEffort: "ultra" }))).toEqual(["a"]);
    const message = calls.find((c) => c.url.endsWith("/v1/messages"))!;
    expect(message.headers["x-container-config"]).toMatch(/;reasoningEffort=max$/);
  });

  it("doesn't fetch the catalog for an effort the runtime has no level for", async () => {
    const { calls, fetchImpl } = fakeRuntime([answered(["a"]), answered(["b"])]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    await drain(await session.run("one", "opus-5.5", undefined, true, [], undefined, { reasoningEffort: "turbo" }));
    await drain(await session.run("two", "opus-5.5", undefined, true, [], undefined, { reasoningEffort: "   " }));
    expect(calls.filter((c) => c.url.endsWith("/v1/models"))).toHaveLength(0);
    const configs = calls.filter((c) => c.url.endsWith("/v1/messages")).map((c) => c.headers["x-container-config"]);
    expect(configs).toHaveLength(2);
    for (const config of configs) expect(config).not.toContain("reasoningEffort");
  });

  it("lets a turn stop waiting for the catalog on its own abort, while another turn waiting on the same fetch goes on", async () => {
    let release!: () => void;
    const released = new Promise<void>((resolve) => { release = resolve; });
    const models = async () => {
      await released;
      return Response.json({ models: [{ id: "gpt-6.2-sol-substrate", supported_effort_levels: ["low", "medium", "high", "xhigh"] }] });
    };
    const { calls, fetchImpl } = fakeRuntime([answered(["b"])], models);
    vi.stubGlobal("fetch", fetchImpl);
    const stop = new AbortController();
    const first = new AetherSession({ mode: "cowork", getToken: async () => token }).run("one", "gpt-6.2-sol-substrate", stop.signal, true, [], undefined, { reasoningEffort: "max" });
    const second = new AetherSession({ mode: "cowork", getToken: async () => token }).run("two", "gpt-6.2-sol-substrate", undefined, true, [], undefined, { reasoningEffort: "ultra" });
    await vi.waitFor(() => expect(calls.filter((c) => c.url.endsWith("/v1/models"))).toHaveLength(1));
    stop.abort();
    await expect(first).rejects.toMatchObject({ name: "AbortError" });
    release();
    expect(await drain(await second)).toEqual(["b"]);
    expect(calls.filter((c) => c.url.endsWith("/v1/models"))).toHaveLength(1);
    expect(calls.filter((c) => c.url.endsWith("/v1/prewarm"))).toHaveLength(1); // the aborted turn stopped before it
    const efforts = calls.filter((c) => c.url.endsWith("/v1/messages")).map((c) => /reasoningEffort=(\w+)/.exec(c.headers["x-container-config"])?.[1]);
    expect(efforts).toEqual(["xhigh"]);
  });

  it("gives up on a catalog that doesn't answer in 10 s", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const silent = (init: RequestInit) => new Promise<Response>((_, reject) => init.signal?.addEventListener("abort", () => reject(init.signal!.reason)));
      vi.stubGlobal("fetch", fakeRuntime([], silent).fetchImpl);
      const levels = runtimeModelEfforts("opus-5.5", async () => token);
      await vi.advanceTimersByTimeAsync(9_999);
      let settled = false;
      void levels.then(() => { settled = true; });
      await vi.advanceTimersByTimeAsync(0);
      expect(settled).toBe(false);
      await vi.advanceTimersByTimeAsync(1);
      expect(await levels).toBeNull();
    } finally {
      vi.useRealTimers();
    }
  });

  it("subscribes again when the stream ends before the run, without repeating what it read", async () => {
    const full = answered(["Hel", "lo"]);
    let first: string[] = [];
    const { calls, fetchImpl } = fakeRuntime([
      (mid) => (first = full(mid)).slice(0, 5), // closes after "Hel"
      () => first, // the replay from the message: every event again, same numbers
    ]);
    vi.stubGlobal("fetch", fetchImpl);
    const session = new AetherSession({ mode: "cowork", getToken: async () => token });
    const stream = await session.run("hi");
    expect(await drain(stream)).toEqual(["Hel", "lo"]);
    expect(stream.result).toEqual({ value: "Success" });
    const subscribes = calls.filter((c) => c.url.endsWith("/v1/subscribe"));
    expect(subscribes.map((c) => c.headers["last-event-id"])).toEqual(["100-2", "100-2"]);
  });
});

describe("agent runtime helpers", () => {
  it("parses server-sent events split anywhere, CRLF or LF, skipping keep-alives", async () => {
    const raw = ": keep-alive\r\n\r\nid: seq:1\r\nevent: dx\r\ndata: {\"t\":\"a\"}\r\n\r\nevent: fr\ndata: line1\ndata: line2\n\n";
    const chunks = [raw.slice(0, 7), raw.slice(7, 40), raw.slice(40, 41), raw.slice(41)].map((s) => new TextEncoder().encode(s));
    async function* body() { yield* chunks; }
    const events = [];
    for await (const e of sseEvents(body())) events.push(e);
    expect(events).toEqual([
      { id: "seq:1", event: "dx", data: "{\"t\":\"a\"}" },
      { id: null, event: "fr", data: "line1\nline2" },
    ]);
  });

  it("cuts text into the runtime's 1M-character items", () => {
    expect(textItems("").map((i) => i.text)).toEqual([""]);
    expect(textItems("y".repeat(2_000_000)).map((i) => i.text.length)).toEqual([999_000, 999_000, 2_000]);
  });

  it("maps failures and builds container configs", () => {
    expect(runtimeFailure(undefined, undefined, 10)).toEqual({ value: "InternalError", errorCode: "agent_runtime_failure", message: undefined });
    expect(containerConfig("cowork", "sonnet-5.5", "max")).toBe("renderUi=true;durableArtifactsEnabled=true;acceptLanguage=en-us;model=sonnet-5.5:copilot;reasoningEffort=max");
  });

  it("maps effort names onto the runtime's, Codex's ultra included, with and without the model's levels", () => {
    expect(runtimeEffort("minimal")).toBe("low");
    expect(runtimeEffort(" High ")).toBe("high");
    expect(runtimeEffort("ultra")).toBe("max");
    expect(runtimeEffort("turbo")).toBeNull();
    expect(runtimeEffort(undefined)).toBeNull();
    const sol = ["low", "medium", "high", "xhigh"];
    expect(runtimeEffort("ultra", sol)).toBe("xhigh");
    expect(runtimeEffort("max", sol)).toBe("xhigh");
    expect(runtimeEffort("medium", sol)).toBe("medium");
    expect(runtimeEffort("low", ["high", "max"])).toBe("high");
    expect(runtimeEffort("medium", ["low", "high", "max"])).toBe("low");
    // A list with no level this knows counts as none; listed levels are read case- and space-blind.
    expect(runtimeEffort("high", ["unknown"])).toBe("high");
    expect(runtimeEffort("ultra", ["unknown"])).toBe("max");
    expect(runtimeEffort("max", ["HIGH", "XHIGH"])).toBe("xhigh");
    expect(runtimeEffort("ultra", [" High ", "XHIGH"])).toBe("xhigh");
  });
});
