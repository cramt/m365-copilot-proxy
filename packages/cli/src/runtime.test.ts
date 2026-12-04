import { beforeAll, describe, expect, it } from "vitest";
import type { SseEvent } from "@m365-copilot/core";
import { CliError } from "./errors.js";
import { loadCore } from "./lazy.js";
import { RuntimeClient, conversationFor, readRun, type RecordedRequest } from "./runtime.js";

// The client imports core on first use; that takes seconds on a busy machine, so not inside a test.
beforeAll(() => loadCore(), 60_000);

const TID = "11111111-2222-4333-8444-555555555555";
const OID = "66666666-7777-4888-9999-000000000000";
const KEY = "3f6c2d1a-8b4e-4c7a-9d2f-5e1b0a7c4d93";

function jwt(claims: Record<string, unknown>): string {
  const b64 = (v: unknown) => Buffer.from(JSON.stringify(v)).toString("base64url");
  return `${b64({ alg: "none" })}.${b64(claims)}.sig`;
}

function ev(event: string, data: unknown): SseEvent {
  return { id: null, event, data: JSON.stringify(data) };
}

async function* events(list: SseEvent[]): AsyncGenerator<SseEvent> {
  for (const e of list) yield e;
}

/** Events that then stay open, as the runtime's stream does between keep-alives. */
async function* openEnded(list: SseEvent[]): AsyncGenerator<SseEvent> {
  yield* events(list);
  await new Promise(() => {});
}

type Numbered = [seq: number, event: string, data: unknown];

/** A /v1/subscribe answer on the wire: numbered events, then the end of the stream unless `open`. */
function sseResponse(list: Numbered[], { open = false, signal }: { open?: boolean; signal?: AbortSignal | null } = {}): Response {
  const text = list.map(([seq, event, data]) => `id: seq:${seq}\nevent: ${event}\ndata: ${JSON.stringify(data)}\n\n`).join("");
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      controller.enqueue(new TextEncoder().encode(text));
      if (!open) controller.close();
      else signal?.addEventListener("abort", () => { try { controller.error(new Error("aborted")); } catch {} }, { once: true });
    },
  });
  return new Response(body, { headers: { "content-type": "text/event-stream" } });
}

describe("readRun", () => {
  it("folds one run: text after its start, the agent's steps, its credits and how it ended", async () => {
    const state = await readRun(events([
      ev("dx", { t: "an earlier run's tail" }),
      ev("rl", { st: "started", mid: "m1" }),
      ev("ti", { title: "Regional Sales" }),
      ev("dx", { t: "South " }),
      ev("ts", { tn: "mcp__core__web_search", d: "south sales  2026" }),
      ev("ts", { tn: "Bash", d: "Reading your data" }),
      ev("dx", { t: "declined." }),
      ev("cq", { d: 0.01, r: "m1", t: "m1" }),
      ev("rl", { st: "ok", mid: "m1", tc: 2 }),
      ev("cq", { d: 12.5, r: "m1", t: "run-1" }),
    ]), { messageId: "m1", follow: true });
    expect(state).toMatchObject({
      status: "completed",
      text: "South declined.",
      title: "Regional Sales",
      toolCalls: 2,
      credits: 12.51,
      steps: [{ tool: "web_search", detail: "south sales 2026" }, { tool: "Bash", detail: "Reading your data" }],
    });
  });

  it("takes the final message when it holds more than the deltas did", async () => {
    const state = await readRun(events([
      ev("rl", { st: "started", mid: "m1" }),
      ev("dx", { t: "Part" }),
      ev("fr", { mid: "m1:3:ab", content: "Part one and part two." }),
      ev("rl", { st: "ok", mid: "m1" }),
    ]), { messageId: "m1", follow: true });
    expect(state.text).toBe("Part one and part two.");
  });

  it("reads a conversation back as its latest run", async () => {
    const state = await readRun(events([
      ev("rl", { st: "started", mid: "m1" }),
      ev("dx", { t: "first answer" }),
      ev("rl", { st: "ok", mid: "m1" }),
      ev("rl", { st: "started", mid: "m2" }),
      ev("dx", { t: "second " }),
      ev("ts", { tn: "Bash", d: "x" }),
      ev("dx", { t: "answer" }),
      ev("rl", { st: "fail", mid: "m2", code: "engine.v2_refusal", err: "couldn't be completed" }),
    ]));
    expect(state).toMatchObject({ messageId: "m2", status: "failed", text: "second answer", steps: [{ tool: "Bash" }], error: { code: "engine.v2_refusal" } });
  });

  it("without --wait, stops once a replay goes quiet and reports a run still going", async () => {
    const state = await readRun(openEnded([ev("rl", { st: "started", mid: "m1" }), ev("dx", { t: "working" })]), { caughtUpMs: 20 });
    expect(state).toMatchObject({ status: "in_progress", text: "working", error: null });
  });

  it("reads back the latest of several charged runs, with or without --wait (a --session follow-up)", async () => {
    // Every real run has its charge (`cq`); reading back used to stop at the first charged run.
    const history = [
      ev("q", { mid: "m1" }), ev("rl", { st: "started", mid: "m1" }), ev("dx", { t: "first answer" }), ev("cq", { d: 5, r: "m1", t: "run-1" }), ev("rl", { st: "ok", mid: "m1" }),
      ev("q", { mid: "m2" }), ev("rl", { st: "started", mid: "m2" }), ev("dx", { t: "second answer" }), ev("cq", { d: 7, r: "m2", t: "run-2" }), ev("rl", { st: "ok", mid: "m2" }),
    ];
    for (const follow of [false, true]) {
      const state = await readRun(openEnded(history), { follow, caughtUpMs: 30 });
      expect(state, `follow=${follow}`).toMatchObject({ messageId: "m2", status: "completed", text: "second answer", credits: 7 });
    }
  });

  it("reports a follow-up queued after the last run as queued, not the run before it", async () => {
    const state = await readRun(openEnded([
      ev("q", { mid: "m1" }), ev("rl", { st: "started", mid: "m1" }), ev("dx", { t: "first answer" }), ev("rl", { st: "ok", mid: "m1" }),
      ev("q", { mid: "m2" }),
    ]), { caughtUpMs: 30 });
    expect(state).toMatchObject({ messageId: "m2", status: "queued", text: "" });
  });

  it("keeps following a quiet run while keep-alives come, without losing the next event, and stops when they don't", async () => {
    async function* slowRun(): AsyncGenerator<SseEvent> {
      yield ev("rl", { st: "started", mid: "m1" });
      await new Promise((r) => setTimeout(r, 250)); // the agent runs a tool; only keep-alives meanwhile
      yield ev("dx", { t: "done" });
      yield ev("rl", { st: "ok", mid: "m1" });
    }
    const alive = await readRun(slowRun(), { messageId: "m1", follow: true, idleMs: 80, lastActivity: () => Date.now() });
    expect(alive).toMatchObject({ status: "completed", text: "done", error: null });
    const silent = await readRun(slowRun(), { messageId: "m1", follow: true, idleMs: 80, lastActivity: () => 0 });
    expect(silent).toMatchObject({ status: "in_progress", error: { code: "stream_idle" } });
  });
});

describe("conversationFor", () => {
  it("names Cowork conversations by tenant, user and key, and Code ones by their code- key", () => {
    expect(conversationFor(KEY, { tid: TID, oid: OID })).toEqual({ mode: "cowork", key: KEY, conversationId: `${TID}:${OID}:${KEY}` });
    expect(conversationFor(`${TID}:${OID}:${KEY}`, { tid: TID, oid: OID }).key).toBe(KEY);
    expect(conversationFor(`code-${KEY}`, { tid: TID, oid: OID })).toEqual({ mode: "code", key: `code-${KEY}`, conversationId: `code-${KEY}` });
    expect(() => conversationFor("not-an-id", { tid: TID, oid: OID })).toThrow(CliError);
  });
});

describe("RuntimeClient", () => {
  function client(calls: { url: string; init: RequestInit }[], reply: (url: string) => Response) {
    return new RuntimeClient({
      getToken: async () => jwt({ tid: TID, oid: OID }),
      endpoint: "https://rt.example",
      fetch: (async (url: string, init: RequestInit) => {
        calls.push({ url, init });
        return reply(url);
      }) as typeof fetch,
    });
  }

  it("sends a message with its attachments, and deletes a task with only the auth headers", async () => {
    const calls: { url: string; init: RequestInit }[] = [];
    const c = client(calls, (url) => (url.endsWith("/v1/messages") ? Response.json({ id: "17-0" }) : new Response(null, { status: 204 })));
    const conv = await c.open("code");
    const sent = await c.post(conv, "opus-5.5", "high", "hi", ["https://workspace/a.pdf"]);
    expect(sent.eventId).toBe("17-0");
    const post = calls[0];
    expect(JSON.parse(String(post.init.body))).toMatchObject({
      content: [{ type: "text", text: "hi" }, { type: "attachment", workspaceUrl: "https://workspace/a.pdf" }],
      conversationId: conv.key,
      queue: true,
      role: "user",
    });
    expect(post.init.headers).toMatchObject({
      "x-container-type": "copilot",
      "x-container-config": "appGenerationEnabled=true;appGenerationConnectorsEnabled=true;model=opus-5.5;reasoningEffort=high",
    });
    expect(await c.remove(conv)).toBe(true);
    const del = calls[1];
    expect(del.url).toBe(`https://rt.example/v1/conversations/${conv.key}`);
    expect(Object.keys(del.init.headers as object)).not.toContain("x-conversation-id");
  });

  it("records a dry run's requests, token redacted, without signing in or sending", async () => {
    const recorded: RecordedRequest[] = [];
    const c = new RuntimeClient({
      dryRun: recorded,
      getToken: async () => { throw new Error("no sign-in on a dry run"); },
      fetch: (async () => { throw new Error("no network on a dry run"); }) as typeof fetch,
    });
    const conv = await c.open("cowork");
    await c.prewarm(conv, "opus-5.5", "high");
    await c.post(conv, "opus-5.5", "high", "x".repeat(400));
    expect(recorded.map((r) => `${r.method} ${r.url.replace(/^https:\/\/[^/]+/, "")}`)).toEqual(["POST /v1/prewarm", "POST /v1/messages"]);
    expect(recorded[1].headers.authorization).toBe("Bearer <redacted>");
    expect(JSON.stringify(recorded[1].body)).toContain("(400 chars)");
  });

  describe("eventsResuming", () => {
    const RUN: Numbered[] = [
      [1, "rl", { st: "started", mid: "m1" }],
      [2, "dx", { t: "Hel" }],
      [3, "dx", { t: "lo" }],
      [4, "rl", { st: "ok", mid: "m1", tc: 0 }],
      [5, "cq", { d: 3, r: "m1", t: "run-1" }],
    ];

    function streaming(answer: (n: number, signal?: AbortSignal | null) => Response) {
      const subscribes: string[] = [];
      const c = new RuntimeClient({
        getToken: async () => jwt({ tid: TID, oid: OID }),
        endpoint: "https://rt.example",
        fetch: (async (_url: string, init: RequestInit) => {
          subscribes.push((init.headers as Record<string, string>)["last-event-id"]);
          return answer(subscribes.length, init.signal);
        }) as typeof fetch,
      });
      return { c, subscribes };
    }

    async function follow(c: RuntimeClient) {
      const conv = await c.open("cowork");
      const ac = new AbortController();
      try {
        return await readRun(c.eventsResuming(conv, "17-0", ac.signal, undefined, 5), { messageId: "m1", follow: true, signal: ac.signal });
      } finally {
        ac.abort();
      }
    }

    it("subscribes again when the stream drops mid-run, skipping what the replay repeats", async () => {
      // The first connection ends after the run's first word; the next replays the run from the message.
      const { c, subscribes } = streaming((n, signal) => sseResponse(n === 1 ? RUN.slice(0, 2) : RUN, { open: n > 1, signal }));
      expect(await follow(c)).toMatchObject({ status: "completed", text: "Hello", credits: 3, error: null });
      expect(subscribes).toEqual(["17-0", "17-0"]);
    });

    it("gives up after subscriptions that bring nothing new, and says the stream closed", async () => {
      const { c, subscribes } = streaming(() => sseResponse(RUN.slice(0, 2)));
      expect(await follow(c)).toMatchObject({ status: "in_progress", text: "Hel", error: { code: "stream_closed" } });
      expect(subscribes).toHaveLength(5);
    });

    it("throws a refusal instead of subscribing again (the task was deleted)", async () => {
      const { c } = streaming((n) => (n === 1 ? sseResponse(RUN.slice(0, 2)) : Response.json({ detail: "not found" }, { status: 404 })));
      await expect(follow(c)).rejects.toThrow(/HTTP 404/);
    });
  });
});
