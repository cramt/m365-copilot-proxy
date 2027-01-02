import { afterEach, describe, expect, it, vi } from "vitest";

// The line that the session writes to the debug log when a turn of the `chat`
// backend ends (hypotheses §86 F273). `scripts/concurrent-turns.mjs` reads it as
// the turn's end, and the turn budget must not read it as a turn that was sent.

// In place of `ws`: it answers the SignalR handshake and sends the scripted
// server frames once the chat request is sent. A script entry `"error"` is a socket error.
const fake = vi.hoisted(() => {
  const RS = "\x1e";
  const state = { script: [] as unknown[], closeBeforeHandshake: false, lines: [] as string[] };
  class FakeWs {
    static OPEN = 1;
    readyState = 1;
    private handlers: Record<string, ((...a: any[]) => void)[]> = {};
    constructor(public url: string) {
      setTimeout(() => (state.closeBeforeHandshake ? this.close() : this.emit("open")), 0);
    }
    on(ev: string, fn: (...a: any[]) => void) {
      (this.handlers[ev] ??= []).push(fn);
      return this;
    }
    emit(ev: string, ...a: any[]) {
      for (const fn of this.handlers[ev] ?? []) fn(...a);
    }
    send(data: string) {
      for (const f of data.split(RS).filter(Boolean)) {
        const frame = JSON.parse(f);
        if (frame.protocol === "json") setTimeout(() => this.emit("message", Buffer.from("{}" + RS)), 0);
        if (frame.target !== "chat") continue;
        state.script.forEach((s, i) => setTimeout(() => {
          if (this.readyState !== 1) return;
          if (s === "error") this.emit("error", new Error("boom"));
          else this.emit("message", Buffer.from(JSON.stringify(s) + RS));
        }, i + 1));
      }
    }
    close() {
      if (this.readyState === 3) return;
      this.readyState = 3;
      setTimeout(() => this.emit("close"), 5); // the other side closes some time after the turn's end
    }
    terminate() {
      this.close();
    }
  }
  return { state, FakeWs };
});
vi.mock("ws", () => ({ default: fake.FakeWs }));
// The session's lines, as the debug log would have them after the time, the level and the component.
vi.mock("./log.js", async (original) => ({
  ...(await original<typeof import("./log.js")>()),
  createLogger: (component: string) => ({
    info: (...args: unknown[]) => { if (component === "session") fake.state.lines.push(args.join(" ")); },
    error: () => {},
    debug: () => {},
  }),
}));

import { CopilotSession } from "./session.js";
import { parseEvents } from "./turn-budget.js";

const b64 = (o: object) => Buffer.from(JSON.stringify(o)).toString("base64url");
const TOKEN = `${b64({ alg: "none" })}.${b64({ aud: "https://substrate.office.com/sydney", iss: "test", oid: "oid-1", tid: "tid-1", exp: 9999999999 })}.sig`;
// A reply comes as an update at a cursor, and the turn's last frame is the item with its result.
const reply = (text: string) => ({ type: 1, target: "update", arguments: [{ cursor: { j: "$['m1'].adaptiveCards[0].body[0].text", p: -1 }, messages: [{ author: "bot", text, contentOrigin: "DeepLeo", messageId: "m1" }] }] });
const done = (text: string, result: object = { value: "Success" }) => ({ type: 2, invocationId: "0", item: { messages: text ? [{ author: "bot", text, messageId: "m1" }] : [], result } });
const ended = () => fake.state.lines.filter((l) => /^Turn \d+ ended: /.test(l));
const settle = () => new Promise((r) => setTimeout(r, 20));

async function turn(script: unknown[], session = new CopilotSession()) {
  fake.state.script = script;
  const stream = await session.chat(TOKEN, "hi", "gpt-5.5");
  let text = "";
  let failed: Error | undefined;
  try { for await (const d of stream) text += d; } catch (e) { failed = e as Error; }
  return { text, failed };
}

describe("the line for a `chat` turn's end", () => {
  afterEach(() => {
    fake.state.lines.length = 0;
    fake.state.closeBeforeHandshake = false;
  });

  it("is written once for a turn, at the frame that ends it and before the socket's close, with the result and the reply's length", async () => {
    const session = new CopilotSession();
    const { text } = await turn([reply("pong"), done("pong")], session);
    expect(text).toBe("pong");
    // The request has its whole reply here, and the socket has not closed yet.
    expect(ended()).toEqual(["Turn 0 ended: Success, 4 chars"]);
    expect(fake.state.lines.some((l) => l.startsWith("WS closed"))).toBe(false);
    await settle();
    expect(fake.state.lines.filter((l) => l.startsWith("WS closed"))).toEqual(["WS closed, answer length: 4"]);
    expect(ended()).toHaveLength(1);
    // The conversation's next turn has the next number.
    await turn([reply("pong again"), done("pong again")], session);
    expect(ended()).toEqual(["Turn 0 ended: Success, 4 chars", "Turn 1 ended: Success, 10 chars"]);
    // Each number is the one in the line that began the turn.
    expect(fake.state.lines.filter((l) => l.startsWith("Chat turn")).map((l) => l.slice(0, 12))).toEqual(["Chat turn 0:", "Chat turn 1:"]);
  });

  it("names a result that is no Success with its error code", async () => {
    await turn([done("", { value: "Throttled", errorCode: "PerUserThrottled", message: "Too many requests." })]);
    expect(ended()).toEqual(["Turn 0 ended: Throttled (PerUserThrottled), 0 chars"]);
  });

  it("names the error of a turn that a socket error ends, and the one of a socket that closes before the handshake", async () => {
    const { failed } = await turn(["error"]);
    expect(failed?.message).toBe("WebSocket error: boom");
    expect(ended()).toEqual(["Turn 0 ended: error: WebSocket error: boom, 0 chars"]);
    fake.state.lines.length = 0;
    fake.state.closeBeforeHandshake = true;
    // `rejects.toThrow` also passes for a promise that is rejected with no error at all.
    await expect(new CopilotSession().chat(TOKEN, "hi", "gpt-5.5")).rejects.toMatchObject({ message: "WebSocket closed before handshake" });
    expect(ended()).toEqual(["Turn 0 ended: error: WebSocket closed before handshake, 0 chars"]);
  });

  it("is no turn for the turn budget, which counts the line that begins a turn", async () => {
    await turn([reply("pong"), done("pong")]);
    const asLogged = fake.state.lines.map((l) => `[2026-01-05T10:00:00.000Z] [INFO] [session] ${l}`).join("\n");
    expect(asLogged).toContain("[session] Turn 0 ended: Success, 4 chars");
    expect(parseEvents(asLogged).map((e) => e.line)).toEqual(["[2026-01-05T10:00:00.000Z] [INFO] [session] Chat turn"]);
  });
});
