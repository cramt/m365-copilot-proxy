import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from "vitest";

// A stand-in for `ws`: answers the SignalR handshake, records what the session
// sends, and plays the scripted server frames once the chat_request arrives.
const fake = vi.hoisted(() => {
  const RS = "\x1e";
  const state = { sockets: [] as any[], script: [] as unknown[] };
  class FakeWs {
    static OPEN = 1;
    readyState = 1;
    sent: any[] = [];
    private handlers: Record<string, ((...a: any[]) => void)[]> = {};
    constructor(public url: string, public opts: { headers: Record<string, string> }) {
      state.sockets.push(this);
      setTimeout(() => this.emit("open"), 0);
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
        this.sent.push(frame);
        if (frame.protocol === "json") setTimeout(() => this.emit("message", Buffer.from("{}" + RS)), 0);
        const rid = frame.item?.type === "chat_request"
          ? frame.item.chatStreamRequest.requestId
          : frame.target === "chat" ? frame.arguments[0].message.requestId : null;
        if (rid) {
          state.script.forEach((s, i) => setTimeout(() => {
            if (this.readyState === 1) this.emit("message", Buffer.from(JSON.stringify(s).replaceAll("$RID", rid) + RS));
          }, i + 1));
        }
      }
    }
    close() {
      if (this.readyState === 3) return;
      this.readyState = 3;
      this.emit("close");
    }
  }
  return { state, FakeWs };
});
vi.mock("ws", () => ({ default: fake.FakeWs }));

import { allowancesLeft, resetMetering } from "./metering.js";
import { CopilotSession, readMetering } from "./session.js";

const b64 = (o: object) => Buffer.from(JSON.stringify(o)).toString("base64url");
const TOKEN = `${b64({ alg: "none" })}.${b64({ aud: "https://substrate.office.com/sydney", iss: "test", oid: "oid-1", tid: "tid-1", exp: 9999999999 })}.sig`;

const item = (it: object) => ({ type: 2, invocationId: "1", item: it });
const part = (argument: object, requestId = "$RID") => item({ type: "message_part", target: "update", requestId, argument });
const cursor = (id: string) => ({ j: `$['${id}'].adaptiveCards[0].body[0].text`, p: -1 });
const restate = (id: string, requestId = "$RID") => part({ cursor: cursor(id), messages: [{ author: "bot", text: "", contentOrigin: "DeepLeo", messageId: id }] }, requestId);
const endOf = (requestId: string) => item({ type: "request_end", requestId, outcome: { category: "Success" } });
const end = endOf("$RID");

async function turn(session: CopilotSession, script: unknown[], text = "hi") {
  fake.state.script = script;
  const stream = await session.chat(TOKEN, text, "gpt-6.1-sol");
  const streamed: string[] = [];
  for await (const d of stream) streamed.push(d);
  const ws = fake.state.sockets[fake.state.sockets.length - 1];
  const items = ws.sent.filter((f: any) => f.type === 2).map((f: any) => f.item);
  return { stream, streamed, ws, items };
}

describe("CopilotSession over StreamHub", () => {
  beforeAll(() => { process.env.M365_TRANSPORT = "streamhub"; });
  afterAll(() => { delete process.env.M365_TRANSPORT; });
  afterEach(() => { fake.state.sockets.length = 0; });

  it("keeps a restated message's text once — the live long-answer shape", async () => {
    // 2026-11-11 dump (GPT-6.1 Sol, 250-word story): deltas, then a second
    // cursor frame restating the message as "" and ONE delta with the whole text.
    const { stream, streamed, ws, items } = await turn(new CopilotSession(), [
      item({ type: "network_info", networkInfo: {} }),
      part({ messages: [{ author: "bot", text: "Putting it together…", messageType: "Progress", contentOrigin: "EarlyProgress", messageId: "p1" }] }),
      part({ throttling: { maxNumUserMessagesInConversation: 600, numUserMessagesInConversation: 1, numLongDocSummaryUserMessagesInConversation: 0 } }),
      restate("m1"),
      part({ w: "Every evening, " }),
      part({ w: "Mara climbed" }),
      restate("m1"),
      part({ w: "Every evening, Mara climbed the stairs." }),
      part({ patches: [{ op: "replace", path: "/m1/metadata", value: {} }], isLastUpdate: true }),
      item({ type: "answer_complete", requestId: "$RID" }),
      end,
    ]);

    expect(stream.fullText).toBe("Every evening, Mara climbed the stairs.");
    expect(streamed.join("")).toBe("Every evening, Mara climbed the stairs.");
    expect(stream.result).toEqual({ value: "Success" });
    expect(stream.throttle).toEqual({ current: 1, max: 600 });

    const url = new URL(ws.url);
    expect(url.host).toBe("substrate.svc.cloud.microsoft");
    expect(url.pathname).toBe("/m365Copilot/StreamHub/oid-1@tid-1");
    expect(url.searchParams.get("disableMemory")).toBe("1");
    expect(url.searchParams.get("XRoutingParameterSessionKey")).toBe("oid-1");
    expect(url.searchParams.get("scenario")).toBe("officeweb");
    expect(ws.opts.headers.Origin).toBe("https://copilot.cloud.microsoft");
    expect(ws.sent.some((f: any) => f.type === 4 && f.target === "stream" && f.invocationId === "1")).toBe(true);
    expect(items.map((i: any) => i.type)).toEqual(["subscribe", "chat_request"]);
    const req = items[1].chatStreamRequest;
    expect(req.tone).toBe("Gpt_61_Sol_Reasoning");
    expect(req.streamingMode).toBe("ConciseV2");
    expect(req.message.text).toBe("hi");
    expect(req.gpts).toEqual([{ id: "bizchat-as-gpt-scenario", source: "BuiltInAgents" }]);
  });

  it("leaves out the BizChat entry under M365_WORK_IQ=0, as the web client's Work IQ switch does (§64 F182)", async () => {
    process.env.M365_WORK_IQ = "0";
    try {
      const { items } = await turn(new CopilotSession(), [restate("a"), part({ w: "one" }), end]);
      expect(items[1].chatStreamRequest).not.toHaveProperty("gpts");
    } finally {
      delete process.env.M365_WORK_IQ;
    }
  });

  it("subscribes to the same topic with action create on every turn, keeps the conversation, and skips its replay", async () => {
    const session = new CopilotSession();
    const first = await turn(session, [restate("a"), part({ w: "one" }), end]);
    // Live: re-subscribing replays the earlier turn's items, its request_end too.
    const second = await turn(session, [
      restate("a", "turn-1"), part({ w: "one" }, "turn-1"), endOf("turn-1"),
      restate("b"), part({ w: "two" }), end,
    ]);

    // The web client resuming a conversation on a fresh socket: `create` again.
    expect(first.items[0]).toMatchObject({ type: "subscribe", action: "create" });
    expect(second.items[0]).toMatchObject({ type: "subscribe", action: "create", topicId: first.items[0].topicId });
    expect(second.items[1].topicId).toBe(first.items[0].topicId);
    expect(first.items[1].chatStreamRequest.isStartOfSession).toBe(true);
    expect(second.items[1].chatStreamRequest.isStartOfSession).toBe(false);
    expect(second.items[1].chatStreamRequest.conversationId).toBe(first.items[1].chatStreamRequest.conversationId);
    expect(second.stream.fullText).toBe("two");
  });

  it("ends the turn on an error item instead of waiting for the server to close", async () => {
    // An unknown tone: the server answers with this item and holds the socket ~120 s.
    const { stream, ws } = await turn(new CopilotSession(), [
      item({ type: "error", errorCategory: "InvalidRequest", errorCode: "InvalidNote", message: "Sorry, I wasn't able to respond to that.", detail: "System.ArgumentException" }),
    ]);

    expect(stream.result).toEqual({ value: "InvalidRequest", errorCode: "InvalidNote", message: "Sorry, I wasn't able to respond to that." });
    expect(stream.fullText).toBe("");
    expect(ws.readyState).toBe(3);
  });

  it("reads a refused turn's reason from request_end's outcome.code", async () => {
    // Live (GPT-6.1 Sol under OfficeWebIncludedCopilot): an apology message, then this.
    const { stream } = await turn(new CopilotSession(), [
      item({
        type: "request_end",
        requestId: "$RID",
        outcome: {
          category: "InvalidRequest",
          code: "InputTokenLimitExceeded",
          message: "Sorry, I wasn't able to respond to that.",
          error: "Microsoft.TuringBot.Common.InputTokenLimitExceededException … prompt is too long",
        },
      }),
    ]);
    expect(stream.result).toEqual({ value: "InvalidRequest", errorCode: "InputTokenLimitExceeded", message: "Sorry, I wasn't able to respond to that." });
  });

  it("asks for the StreamHub 1.1 items that end a turn", async () => {
    const { ws } = await turn(new CopilotSession(), [end]);
    expect(new URL(ws.url).searchParams.get("variants")!.split(",")).toContain("streamhub11");
  });

  it("returns the model's own text where the final snapshot lost a [Type]: (live edit-config shape)", async () => {
    // Codex edit-config, live: a partial delta, a restatement, then the
    // final snapshot with `[regex]:` gone — run as is, it emptied config.json.
    const raw = "```powershell\n$u = [regex]::Replace($c, '3000', '8080')\n";
    const { stream, streamed } = await turn(new CopilotSession(), [
      restate("m1"),
      part({ w: raw }),
      restate("m1"),
      part({ messages: [{ author: "bot", text: "```powershell\n$u = :Replace($c, '3000', '8080')\nSet-Content config.json $u\n```", contentOrigin: "DeepLeo", messageId: "m1" }], isLastUpdate: true }),
      end,
    ]);
    expect(stream.fullText).toBe(raw + "Set-Content config.json $u\n```");
    expect(streamed.join("")).toBe(stream.fullText);
  });

  it("closes the turn after EndOfRequest when request_end never comes", async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    try {
      fake.state.script = [
        restate("m1"),
        part({ w: "done" }),
        // Live shape: the EndOfRequest message has no author.
        part({ messages: [{ author: null, messageType: "EndOfRequest", messageId: "e1" }] }),
      ];
      const stream = await new CopilotSession().chat(TOKEN, "hi", "gpt-6.1-sol");
      await vi.advanceTimersByTimeAsync(20);
      const ws = fake.state.sockets[fake.state.sockets.length - 1];
      expect(ws.readyState).toBe(1);
      await vi.advanceTimersByTimeAsync(5_000);
      expect(ws.readyState).toBe(3);
      expect(stream.fullText).toBe("done");
    } finally {
      vi.useRealTimers();
    }
  });

  it("bases cursor restarts on the adaptive card text rather than m.text (#134 Cause 1)", async () => {
    // StreamHub: m.text holds "[(" while the cursor's card holds "["; deltas extend "[".
    const { stream, streamed } = await turn(new CopilotSession(), [
      part({
        cursor: cursor("m1"),
        messages: [{ author: "bot", text: "[(", contentOrigin: "DeepLeo", messageId: "m1", adaptiveCards: [{ body: [{ text: "[" }] }] }],
      }),
      part({ w: "(3, 2), (17, 12), (99, 70)" }),
      part({ patches: [{ op: "replace", path: "/m1/adaptiveCards", value: [{ body: [{ text: "[(3, 2), (17, 12), (99, 70)]" }] }] }], isLastUpdate: true }),
      end,
    ]);
    expect(stream.fullText).toBe("[(3, 2), (17, 12), (99, 70)]");
    expect(streamed.join("")).toBe("[(3, 2), (17, 12), (99, 70)]");
  });

  it("picks up a final character delivered only in a StreamHub adaptiveCards replace patch (#134 Cause 2)", async () => {
    // StreamHub Claude_Fable / Gpt_5_5_Reasoning: deltas stop one character short; final "]" only in patches.
    const partial = "\\[\n(3,2),\\ (17,12),\\ (99,70)\n\\";
    const full = `${partial}]`;
    const { stream, streamed } = await turn(new CopilotSession(), [
      restate("m1"),
      part({ w: partial }),
      part({ patches: [{ op: "replace", path: "/m1/adaptiveCards", value: [{ body: [{ text: full }] }] }], isLastUpdate: true }),
      end,
    ]);
    expect(stream.fullText).toBe(full);
    expect(streamed.join("")).toBe(full);
  });

  it("ignores StreamHub adaptiveCards replace patches on Progress messages", async () => {
    const { stream } = await turn(new CopilotSession(), [
      part({ messages: [{ author: "bot", text: "Thinking…", messageType: "Progress", contentOrigin: "EarlyProgress", messageId: "p1" }] }),
      restate("m1"),
      part({ w: "Answer." }),
      part({ patches: [{ op: "replace", path: "/p1/adaptiveCards", value: [{ body: [{ text: "Thinking… done" }] }] }], isLastUpdate: true }),
      end,
    ]);
    expect(stream.fullText).toBe("Answer.");
  });

  it("restores [word]: tokens stripped from a StreamHub adaptiveCards replace patch via deltas", async () => {
    const raw = "```powershell\n$u = [regex]::Replace($c, '3000', '8080')\nSet-Content config.json $";
    const { stream } = await turn(new CopilotSession(), [
      restate("m1"),
      part({ w: raw }),
      part({ patches: [{ op: "replace", path: "/m1/adaptiveCards", value: [{ body: [{ text: "```powershell\n$u = :Replace($c, '3000', '8080')\nSet-Content config.json $u\n```" }] }] }], isLastUpdate: true }),
      end,
    ]);
    expect(stream.fullText).toBe(raw + "u\n```");
  });
});

describe("CopilotSession over Chathub", () => {
  beforeAll(() => { process.env.M365_TRANSPORT = "chathub"; });
  afterAll(() => { delete process.env.M365_TRANSPORT; });
  afterEach(() => { fake.state.sockets.length = 0; });

  const chathubUpdate = (arg: object) => ({ type: 1, target: "update", arguments: [arg] });
  const chathubMsg = (text: string, id = "m1") => ({
    author: "bot",
    text,
    messageId: id,
    contentOrigin: "DeepLeo",
    adaptiveCards: [{ type: "AdaptiveCard", version: "1.0", body: [{ type: "TextBlock", text, wrap: true }] }],
  });
  const chathubDone = (text: string, id = "m1") => ({ type: 2, item: { result: { value: "Success" }, messages: [{ author: "bot", text, messageId: id }] } });

  it("bases cursor deltas on card text when Chathub puts a leading '(' or '<' in m.text (#134 Cause 1)", async () => {
    const first = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [{ author: "bot", text: "(", messageId: "m1", adaptiveCards: [{ body: [{ text: "" }] }] }] }),
      chathubUpdate({ writeAtCursor: "(3" }),
      chathubUpdate({ writeAtCursor: ", 2), (17, 12), (99, 70)" }),
      chathubDone("(3, 2), (17, 12), (99, 70)"),
    ]);
    expect(first.stream.fullText).toBe("(3, 2), (17, 12), (99, 70)");
    expect(first.streamed.join("")).toBe("(3, 2), (17, 12), (99, 70)");

    const second = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [{ author: "bot", text: "<", messageId: "m1", adaptiveCards: [{ body: [{ text: "" }] }] }] }),
      chathubUpdate({ writeAtCursor: "<document" }),
      chathubUpdate({ writeAtCursor: ">notlar.docx</document>" }),
      chathubDone("<document>notlar.docx</document>"),
    ]);
    expect(second.stream.fullText).toBe("<document>notlar.docx</document>");
    expect(second.streamed.join("")).toBe("<document>notlar.docx</document>");
  });

  it("takes a reply once when a second cursor restates it empty and deltas re-send it (live 2026-12-19, #225)", async () => {
    // Live gpt-5.5 shape: head snapshot, delta, empty second cursor, full-text delta, final snapshot.
    const withDelta = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("PING")] }),
      chathubUpdate({ writeAtCursor: "7" }),
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("")] }),
      chathubUpdate({ writeAtCursor: "PING7" }),
      chathubUpdate({ messages: [chathubMsg("PING7")], isLastUpdate: true }),
      chathubDone("PING7"),
    ]);
    expect(withDelta.streamed.join("")).toBe("PING7");
    expect(withDelta.stream.fullText).toBe("PING7");

    // Live claude-opus-5.5 shape (#225): full head snapshot with 0 prior deltas, empty second cursor, full-text delta.
    const zeroPriorDeltas = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("PING7")] }),
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("")] }),
      chathubUpdate({ writeAtCursor: "PING7" }),
      chathubUpdate({ messages: [chathubMsg("PING7")], isLastUpdate: true }),
      chathubDone("PING7"),
    ]);
    expect(zeroPriorDeltas.streamed.join("")).toBe("PING7");
    expect(zeroPriorDeltas.stream.fullText).toBe("PING7");
  });

  it("streams only the new suffix when the re-sent delta after an empty second cursor extends earlier text", async () => {
    const { stream, streamed } = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("Every evening, ")] }),
      chathubUpdate({ writeAtCursor: "Mara climbed" }),
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("")] }),
      chathubUpdate({ writeAtCursor: "Every evening, Mara climbed the stairs." }),
      chathubUpdate({ messages: [chathubMsg("Every evening, Mara climbed the stairs.")], isLastUpdate: true }),
      chathubDone("Every evening, Mara climbed the stairs."),
    ]);
    expect(streamed).toEqual(["Every evening, ", "Mara climbed", " the stairs."]);
    expect(stream.fullText).toBe("Every evening, Mara climbed the stairs.");
  });

  it("preserves [word]: tokens stripped from isLastUpdate after an empty second cursor (live 2026-12-20)", async () => {
    // Live claude-opus-5.5 shape: deltas carry `[idx]:\n    `, empty second cursor,
    // re-sent delta carries the unstripped text, and isLastUpdate strips `[idx]:\n    `.
    const full = "(alpha)\n$u = [regex]::Replace($c, '3000', '8080')\nfor node in buckets[idx]:\n    print(node)";
    const stripped = "(alpha)\n$u = [regex]::Replace($c, '3000', '8080')\nfor node in bucketsprint(node)";
    const { stream, streamed } = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("(alpha)\n$u")] }),
      chathubUpdate({ writeAtCursor: " = [regex]::Repl" }),
      chathubUpdate({ writeAtCursor: "ace($c, '3000'," }),
      chathubUpdate({ writeAtCursor: " '8080')\nfor node in" }),
      chathubUpdate({ writeAtCursor: " buckets[idx]:" }),
      chathubUpdate({ writeAtCursor: "\n    print(node)" }),
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("")] }),
      chathubUpdate({ writeAtCursor: full }),
      chathubUpdate({ messages: [chathubMsg(stripped)], isLastUpdate: true }),
      chathubDone(stripped),
    ]);
    expect(streamed.join("")).toBe(full);
    expect(stream.fullText).toBe(full);
  });

  it("does not restart on a shorter non-empty second cursor so deltas continue past stripped text", async () => {
    // The continuation after the shorter non-empty cursor exceeds the 8 stripped
    // characters (`[regex]:`), so restarting there would let the stripped run
    // outgrow the earlier run and lose `[regex]:` in `finalText` as well as stop
    // streaming the continuation.
    const { stream, streamed } = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("$u = [regex]::Replace($c, ")] }),
      chathubUpdate({ writeAtCursor: "'3000', " }),
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("$u = :Replace($c, '3000', ")] }),
      chathubUpdate({ writeAtCursor: "'8080')\nSet-Content f $u" }),
      chathubDone("$u = :Replace($c, '3000', '8080')\nSet-Content f $u"),
    ]);
    expect(streamed).toEqual(["$u = [regex]::Replace($c, ", "'3000', ", "'8080')\nSet-Content f $u"]);
    expect(stream.fullText).toBe("$u = [regex]::Replace($c, '3000', '8080')\nSet-Content f $u");
  });

  it("restarts only the targeted message when an empty second cursor arrives on a multi-message turn", async () => {
    const { stream, streamed } = await turn(new CopilotSession(), [
      chathubUpdate({ cursor: cursor("m1"), messages: [chathubMsg("Checking files.", "m1")] }),
      chathubUpdate({ cursor: cursor("m2"), messages: [chathubMsg("```bash\nls", "m2")] }),
      chathubUpdate({ cursor: cursor("m2"), messages: [chathubMsg("", "m2")] }),
      chathubUpdate({ writeAtCursor: "```bash\nls\n```" }),
      chathubUpdate({ messages: [chathubMsg("Checking files.", "m1"), chathubMsg("```bash\nls\n```", "m2")], isLastUpdate: true }),
      chathubDone("```bash\nls\n```", "m2"),
    ]);
    expect(streamed).toEqual(["Checking files.", "\n\n```bash\nls", "\n```"]);
    expect(stream.fullText).toBe("Checking files.\n\n```bash\nls\n```");
  });
});

describe("claude-auto is sent over StreamHub without M365_TRANSPORT (§62)", () => {
  afterEach(() => {
    fake.state.sockets.length = 0;
    delete process.env.M365_TRANSPORT;
  });

  it("opens StreamHub under the paid scenario with the Claude_Auto tone, whatever M365_TRANSPORT says", async () => {
    for (const transport of [undefined, "chathub"]) {
      if (transport) process.env.M365_TRANSPORT = transport;
      fake.state.script = [restate("m1"), part({ w: "pong" }), end];
      const stream = await new CopilotSession().chat(TOKEN, "hi", "claude-auto");
      for await (const _ of stream) { /* drain */ }
      const ws = fake.state.sockets[fake.state.sockets.length - 1];
      const url = new URL(ws.url);
      expect(url.pathname).toContain("/m365Copilot/StreamHub/");
      expect(url.searchParams.get("scenario")).toBe("OfficeWebPaidCopilot");
      expect(url.searchParams.get("licenseType")).toBe("Premium");
      const request = ws.sent.find((f: any) => f.item?.type === "chat_request").item.chatStreamRequest;
      expect(request.tone).toBe("Claude_Auto");
      expect(request.gpts).toEqual([{ id: "bizchat-as-gpt-scenario", source: "BuiltInAgents" }]);
      expect(stream.fullText).toBe("pong");
    }
  });

  it("keeps another model on Chathub", async () => {
    fake.state.script = [{ type: 2, item: { result: { value: "Success" }, messages: [{ author: "bot", text: "pong", messageId: "m1" }] } }];
    const stream = await new CopilotSession().chat(TOKEN, "hi", "claude-opus");
    for await (const _ of stream) { /* drain */ }
    const ws = fake.state.sockets[fake.state.sockets.length - 1];
    expect(new URL(ws.url).pathname).toContain("/m365Copilot/Chathub/");
  });
});

describe("thinking levels (§73)", () => {
  afterEach(() => {
    fake.state.sockets.length = 0;
    delete process.env.M365_TRANSPORT;
  });

  /** The chat request a turn for this model sends: StreamHub's chatStreamRequest or Chathub's arguments. */
  async function request(model: string, reasoningEffort?: string) {
    fake.state.script = process.env.M365_TRANSPORT === "streamhub"
      ? [restate("m1"), part({ w: "pong" }), end]
      : [{ type: 2, item: { result: { value: "Success" }, messages: [{ author: "bot", text: "pong", messageId: "m1" }] } }];
    const stream = await new CopilotSession().chat(TOKEN, "hi", model, undefined, { reasoningEffort });
    for await (const _ of stream) { /* drain */ }
    const ws = fake.state.sockets[fake.state.sockets.length - 1];
    return ws.sent.find((f: any) => f.item?.type === "chat_request")?.item.chatStreamRequest
      ?? ws.sent.find((f: any) => f.target === "chat").arguments[0];
  }

  it("sends the request's effort as thinkingLevel beside the tone, over StreamHub and Chathub", async () => {
    process.env.M365_TRANSPORT = "streamhub";
    expect(await request("gpt-6.3-astra", "max")).toMatchObject({ tone: "Gpt_63_Astra_Reasoning", thinkingLevel: "max" });
    delete process.env.M365_TRANSPORT;
    expect(await request("claude-fable", "low")).toMatchObject({ tone: "Claude_Fable", thinkingLevel: "low" });
  });

  it("sends none without an effort, or for a tone without levels", async () => {
    expect(await request("gpt-6.3-astra")).not.toHaveProperty("thinkingLevel");
    expect(await request("gpt-6.2-astra", "max")).not.toHaveProperty("thinkingLevel");
  });
});

describe("the metering map (§78 F237)", () => {
  afterEach(() => {
    fake.state.sockets.length = 0;
    resetMetering();
    for (const name of ["M365_TRANSPORT", "M365_SCENARIO", "M365_LICENSE_TYPE", "M365_SAVE_HISTORY"]) delete process.env[name];
  });

  const word = { ClaudeOpus55QueryDailyWord: 38, ClaudeOpus55QueryWeeklyWord: 44 };
  const metering = { ClaudeOpusQueryDaily: { remainingAllowance: 40 }, ClaudeOpus55QueryDailyWord: { remainingAllowance: 38 }, ClaudeOpus55QueryWeeklyWord: { remainingAllowance: 44 } };
  const throttling = { numUserMessagesInConversation: 1, maxNumUserMessagesInConversation: 600, metering };

  it("readMetering sends one turn on the paid scenario over Chathub, in a temporary chat, whatever the environment says", async () => {
    Object.assign(process.env, { M365_TRANSPORT: "streamhub", M365_SCENARIO: "OfficeWebIncludedCopilot", M365_LICENSE_TYPE: "Starter", M365_SAVE_HISTORY: "1" });
    // As M365 answered it on 2026-12-22: no model's reply, and the map in the final item.
    fake.state.script = [{
      type: 2,
      item: {
        result: { value: "InvalidRequest", errorCode: "InputTokenLimitExceeded", message: "Sorry, I wasn't able to respond to that." },
        turnState: "Failed", throttling,
        messages: [{ author: "bot", text: "Sorry, I wasn't able to respond to that.", messageId: "m1", contentOrigin: "BotConnection" }],
      },
    }];
    const deleteChat = vi.fn(async () => true);
    expect(await readMetering(TOKEN, deleteChat)).toEqual({ ClaudeOpusQueryDaily: 40, ...word });
    expect(fake.state.sockets).toHaveLength(1);
    const [ws] = fake.state.sockets;
    // M365 stores a temporary chat too: the turn's own chat is deleted afterwards, by the ID that its
    // connection named.
    expect(deleteChat).toHaveBeenCalledTimes(1);
    expect(deleteChat).toHaveBeenCalledWith(new URL(ws.url).searchParams.get("ConversationId"));
    expect(new URL(ws.url).searchParams.get("ConversationId")).toMatch(/^[0-9a-f-]{36}$/);
    const url = new URL(ws.url);
    expect(url.pathname).toContain("/m365Copilot/Chathub/");
    expect(Object.fromEntries(["scenario", "licenseType", "disableMemory"].map((k) => [k, url.searchParams.get(k)]))).toEqual({ scenario: "OfficeWebPaidCopilot", licenseType: "Premium", disableMemory: "1" });
    expect(ws.sent.find((f: any) => f.target === "chat").arguments[0].tone).toBe("Grok_Auto");
    expect(allowancesLeft("word")).toEqual(word);
  });

  it("readMetering has the turn's chat deleted when the turn fails once it had a connection: M365 can have stored it", async () => {
    fake.state.script = [];
    const deleteChat = vi.fn(async () => true);
    const reading = readMetering(TOKEN, deleteChat);
    reading.catch(() => {});
    await vi.waitFor(() => expect(fake.state.sockets[0]?.sent.some((f: any) => f.target === "chat")).toBe(true));
    const [ws] = fake.state.sockets;
    ws.emit("error", new Error("read ECONNRESET"));
    await expect(reading).rejects.toThrow("WebSocket error: read ECONNRESET");
    expect(deleteChat).toHaveBeenCalledTimes(1);
    expect(deleteChat).toHaveBeenCalledWith(new URL(ws.url).searchParams.get("ConversationId"));
  });

  it("is taken from any turn that carries one", async () => {
    fake.state.script = [{ type: 2, item: { result: { value: "Success" }, throttling, messages: [{ author: "bot", text: "pong", messageId: "m1" }] } }];
    const stream = await new CopilotSession().chat(TOKEN, "hi", "claude-opus");
    for await (const _ of stream) { /* drain */ }
    expect(stream.metering).toEqual({ ClaudeOpusQueryDaily: 40, ...word });
    expect(allowancesLeft("word")).toEqual(word);
  });

  // §78 F239: a map asked for as a turn ended came 2.2 s later without that turn.
  it("counts as of the time its turn was sent", async () => {
    fake.state.script = [{ type: 2, item: { result: { value: "Success" }, throttling, messages: [{ author: "bot", text: "pong", messageId: "m1" }] } }];
    const sent = Date.parse("2026-12-23T23:59:59Z");
    vi.useFakeTimers({ toFake: ["Date"], now: sent });
    try {
      const stream = await new CopilotSession().chat(TOKEN, "hi", "claude-opus");
      vi.setSystemTime(sent + 2000); // the final item comes on the next UTC day
      for await (const _ of stream) { /* drain */ }
      expect(allowancesLeft("word", sent)).toEqual(word);
      expect(allowancesLeft("word")).toBeNull();
    } finally {
      vi.useRealTimers();
    }
  });
});
