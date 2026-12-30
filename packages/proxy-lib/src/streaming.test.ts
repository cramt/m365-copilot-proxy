import { describe, it, expect, vi, afterEach, beforeEach } from "vitest";

// Replace core's ModelSession with a scripted fake so we can exercise the handler's
// streaming path with no auth/WebSocket. Everything else in core stays real.
const scripted: {
  deltas: string[];
  fullText?: string;
  /** Script an upstream `result` (e.g. Throttled) on a turn with no content. */
  result?: { value: string; errorCode?: string; message?: string } | null;
  runs: number;
  /** Text of every run() call, in order. */
  texts: string[];
  /** Per-call overrides, consumed front-first (e.g. a Disengaged turn, then an answer). `deltas` sends the
   *  turn's text in those pieces, where a turn otherwise arrives as one; `fails` ends its stream with an error;
   *  `unsent` is a turn that the session refuses without sending it, and so doesn't count; `hold` keeps the
   *  turn going, with nothing of its reply sent yet, until it resolves. */
  queue: Array<{ fullText: string; hold?: Promise<void>; conversationLost?: boolean; unsent?: boolean; deltas?: string[]; fails?: Error; onRun?: (signal?: AbortSignal) => void; messageType?: string | null; contentOrigin?: string; apology?: boolean; result?: { value: string; errorCode?: string; message?: string }; metering?: Record<string, number>; throttle?: { current: number; max: number } | null; turnState?: string; reasoning?: string[] }>;
  /** The model argument of every run() call, in order. */
  models: string[];
  /** The `useAgent` argument of every run() call, in order. */
  agentFlags: Array<boolean | undefined>;
  /** The image data URLs of every run() call, in order. */
  images: string[][];
  /** How many times the handler rotated to a fresh conversation. */
  newConversations: number;
  /** Held open to keep a turn silent while a test advances the clock (heartbeat tests). */
  gate: Promise<void> | null;
  /** The abort signal of every run() call, in order. */
  signals: Array<AbortSignal | undefined>;
  /** What is known of an Office app's allowance; null: what core knows. */
  usedUp?: { window: "day" | "week"; resetsAt: Date; message: string } | null;
  /** Whether an Office app's model contract refuses every model. */
  refusedByContract?: boolean;
  /** Deltas yielded by the last run() before its signal aborted it (the Stop), or null if it ran out. */
  stoppedAfter: number | null;
  /** Make `fullText` grow with the deltas yielded so far, like the real stream's composed answer. */
  liveFullText?: boolean;
  /** What awaitTurnBudget (M365_AVOID_THROTTLING) throws before every turn, or null to let it through. */
  budgetHold: Error | null;
  /** The options of every awaitTurnBudget call, in order. */
  awaitTurnBudgetCalls: Array<{ maxWaitMs?: number; signal?: AbortSignal }>;
  /** The `waitForBudget` argument of every run() call, in order (one function per call). */
  budgetWaits: Array<(() => Promise<unknown>) | undefined>;
  /** The M365 conversation id of every run() call, in order (unique per conversation). */
  convs: string[];
  ids: number;
  /** Replies to the parts of a long turn (replay.ts), consumed front-first; past them a part gets "OK". */
  partQueue: Array<{ fullText: string; messageType?: string | null; contentOrigin?: string; apology?: boolean; result?: { value: string; errorCode?: string; message?: string }; throttle?: { current: number; max: number } | null; turnState?: string; reasoning?: string[] }>;
  /** The chain of thought a turn without a queue entry hands to `onReasoning`, piece by piece. */
  reasoning: string[];
  /** How many times the handler re-checked the tool agent (refreshAgent). */
  refreshAgents: number;
  /** The `turn` options of every run() call, in order. */
  turns: Array<{ reasoningEffort?: string } | undefined>;
} = { reasoning: [], deltas: [], runs: 0, texts: [], queue: [], agentFlags: [], newConversations: 0, models: [], images: [], gate: null, signals: [], stoppedAfter: null, budgetHold: null, awaitTurnBudgetCalls: [], budgetWaits: [], convs: [], ids: 0, partQueue: [], refreshAgents: 0, turns: [] };

vi.mock("@m365-copilot/core", async (importActual) => {
  const actual = await importActual<typeof import("@m365-copilot/core")>();
  let sessionsMade = 0;
  class FakeModelSession {
    readonly uid = ++sessionsMade;
    turnCount = 0;
    conversationId = `conv-${++scripted.ids}`;
    reset() {}
    newConversation() { this.conversationId = `conv-${++scripted.ids}`; this.turnCount = 0; scripted.newConversations++; }
    async refreshAgent() { scripted.refreshAgents++; return false; }
    async run(text: string, model?: string, signal?: AbortSignal, useAgent?: boolean, images: string[] = [], waitForBudget?: () => Promise<unknown>, turn?: { onReasoning?: (delta: string) => void; reasoningEffort?: string }) {
      if (scripted.gate) await scripted.gate;
      scripted.budgetWaits.push(waitForBudget);
      scripted.turns.push(turn);
      scripted.models.push(model ?? "");
      scripted.images.push(images);
      scripted.signals.push(signal);
      scripted.stoppedAfter = null;
      this.turnCount++; // like the real session: later requests go down the delta path
      scripted.runs++;
      scripted.texts.push(text);
      scripted.convs.push(this.conversationId);
      scripted.agentFlags.push(useAgent);
      servedBy.push(this.uid);
      // A part of a long turn (replay.ts) is acknowledged, as the model does, without using up the queue.
      const isPart = /^\[(?:Earlier conversation, part|This message is too long to send at once)/.test(text);
      const next: (typeof scripted.queue)[number] | undefined = isPart ? (scripted.partQueue.shift() ?? { fullText: "OK" }) : scripted.queue.shift();
      if (next?.unsent) this.turnCount--;
      next?.onRun?.(signal);
      const deltas = next ? (next.deltas ?? (next.fullText ? [next.fullText] : [])) : scripted.deltas;
      // The chain of thought arrives ahead of the answer, as the real session hands it on.
      const thoughts = next ? (next.reasoning ?? []) : scripted.reasoning;
      for (const t of thoughts) turn?.onReasoning?.(t);
      const full = next ? next.fullText : (scripted.fullText ?? deltas.join(""));
      const yielded: string[] = [];
      const stream = {
        get fullText() { return scripted.liveFullText ? yielded.join("") : full; },
        hasContent: full.length > 0,
        result: next?.result ?? scripted.result ?? { value: "Success" },
        metering: next?.metering ?? null,
        images: [],
        // M365's message count for the conversation, as the real server keeps it.
        throttle: next?.throttle !== undefined ? next.throttle : { current: this.turnCount, max: 600 },
        contentOrigin: next?.contentOrigin ?? "Claude",
        apology: next?.apology ?? false,
        messageType: (next?.messageType ?? null) as string | null,
        messageId: "m1",
        scores: null,
        turnCount: 1,
        turnState: next?.turnState ?? "Completed",
        reasoning: thoughts.join(""),
        async *[Symbol.asyncIterator]() {
          if (next?.hold) await next.hold;
          for (const d of deltas) {
            await Promise.resolve(); // yield to the event loop between deltas
            // Like the real session: an aborted signal sends Stop and the turn ends.
            if (signal?.aborted) { scripted.stoppedAfter = yielded.length; return; }
            yielded.push(d);
            yield d;
          }
          if (next?.fails) throw next.fails;
        },
      };
      return stream;
    }
  }
  // awaitTurnBudget reads the account's real logs; script its verdict instead.
  async function awaitTurnBudget(opts: { maxWaitMs?: number; signal?: AbortSignal } = {}) {
    scripted.awaitTurnBudgetCalls.push(opts);
    if (scripted.budgetHold) throw scripted.budgetHold;
    return { waitedMs: 0 };
  }
  // The agent runtime's session: the same scripted turns, recorded per backend,
  // with what the runtime's stream differs in (no Chat message count; credits).
  class FakeAetherSession extends FakeModelSession {
    readonly mode: string;
    constructor(options: { mode: string }) {
      super();
      this.mode = options.mode;
    }
    override async run(text: string, model?: string, signal?: AbortSignal, useAgent?: boolean, images: string[] = [], waitForBudget?: () => Promise<unknown>, turn?: { onReasoning?: (delta: string) => void }) {
      runtimeRuns.push({ mode: this.mode, model: model ?? "", useAgent, turn, text });
      return Object.assign(await super.run(text, model, signal, useAgent, images, waitForBudget, turn), { throttle: null, credits: 0.5, agentToolCalls: runtimeToolCalls });
    }
    close() { runtimeClosed.push(this.conversationId); }
  }
  // The session of an Office app's agent: the same scripted turns, recorded apart, with what
  // its stream differs in (no Chathub message count; a lost conversation).
  class FakeOfficeAgentSession extends FakeModelSession {
    readonly app: { backend: string; name: string };
    constructor(app: { backend: string; name: string }) {
      super();
      this.app = app;
    }
    override async run(text: string, model?: string, signal?: AbortSignal, useAgent?: boolean, images: string[] = [], waitForBudget?: () => Promise<unknown>, turn?: { onReasoning?: (delta: string) => void; onConversationLost?: () => void }) {
      const next = scripted.queue[0];
      const record = { app: this.app.backend, conversation: this.conversationId, model: model ?? "", useAgent, images, turn, text, yielded: 0 };
      officeAgentRuns.push(record);
      const stream = Object.assign(await super.run(text, model, signal, useAgent, images, waitForBudget, turn), {
        throttle: null,
        contentOrigin: `${this.app.name}/${model}`,
        conversationLost: next?.conversationLost ?? false,
      });
      // Like the real session: a turn that ended unsent for its lost conversation has no result.
      if (next?.conversationLost && next.unsent) Object.assign(stream, { result: null, turnState: "Failed" });
      // Like the real session: the lost conversation is known from the turn's first annotation, before the reply.
      if (next?.conversationLost) turn?.onConversationLost?.();
      const pieces = stream[Symbol.asyncIterator].bind(stream);
      stream[Symbol.asyncIterator] = async function* () {
        for await (const d of pieces()) {
          record.yielded++;
          yield d;
        }
      };
      return stream;
    }
  }
  // A refresh of an allowance's counts can send a turn: count the times the handler asks for one instead.
  const refreshOfficeAgentAllowance = (app: { backend: string }, model: string) => { allowanceReads.push(`${model}(${app.backend})`); };
  // The counts refuse a model once the app's contract has answered, which the fake session doesn't ask: a test says what they say.
  const officeAgentUsedUp: typeof actual.officeAgentUsedUp = (...args) => scripted.usedUp ?? actual.officeAgentUsedUp(...args);
  const officeAgentRefuses = () => scripted.refusedByContract === true;
  // The debug log is off in the tests: keep the INFO lines that this package's modules give it.
  const createLogger: typeof actual.createLogger = (component) => ({ ...actual.createLogger(component), info: (...args) => { logged.push(args.join(" ")); } });
  return { ...actual, createLogger, ModelSession: FakeModelSession, AetherSession: FakeAetherSession, OfficeAgentSession: FakeOfficeAgentSession, awaitTurnBudget, refreshOfficeAgentAllowance, officeAgentUsedUp, officeAgentRefuses };
});

/** Every INFO line that this package's modules gave the debug log, in order. */
const logged: string[] = [];

/** The model of every request that had the counts of an Office app's allowance refreshed, in order. */
const allowanceReads: string[] = [];

/** Every run() on a fake session of an Office app's agent, in order. */
const officeAgentRuns: Array<{ app: string; conversation: string; model: string; useAgent?: boolean; images: string[]; turn: unknown; text: string; yielded: number }> = [];

/** Every run() on a fake agent-runtime session, in order. */
const runtimeRuns: Array<{ mode: string; model: string; useAgent?: boolean; turn: unknown; text: string }> = [];
/** The tool calls the fake runtime's own agent reports on each turn. */
let runtimeToolCalls = 0;
/** The conversation of every fake agent-runtime session the pool dropped (close()), in order. */
const runtimeClosed: string[] = [];

/** Which fake ModelSession (by creation order) served every run() call, in order. */
const servedBy: number[] = [];

const { handleChatCompletion, SessionPool, ChatCompletionRequest } = await import("./index.js");
const { resetAgentRoutes, resetPriorityAccessState, noteRequestOutcome, isDegradationBackoff, TurnBudgetHold, noteWebSearchOverflow, toneUsesWebSearch, resetWebSearchOverflow } = await import("@m365-copilot/core");

// The proxy remembers a priority-access wall and degradation backoff for the
// process; reset both between tests so one test's refusal/throttle doesn't
// stall or 429 the next test (the fake numbers distinct conversation ids).
afterEach(() => {
  resetPriorityAccessState();
  noteRequestOutcome(false, "");
});

/** One request on a fresh pool with a fake clock: an empty upstream turn makes
 *  the handler wait 2 s before each quick retry, and that wait is the handler's
 *  own pacing, not what these tests check. */
async function respond(body: ReturnType<typeof ChatCompletionRequest.parse>): Promise<Response> {
  vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
  try {
    const pending = handleChatCompletion(body, new SessionPool());
    await vi.runAllTimersAsync();
    return await pending;
  } finally {
    vi.useRealTimers();
  }
}

/** Drive one streaming request and collect the ordered content-delta strings. */
async function streamContents(deltas: string[], fullText?: string): Promise<string[]> {
  scripted.deltas = deltas;
  scripted.fullText = fullText;
  const body = ChatCompletionRequest.parse({
    model: "m365-copilot",
    stream: true,
    messages: [{ role: "user", content: "hello" }],
  });
  const res = await handleChatCompletion(body, new SessionPool());
  expect(res.status).toBe(200);
  const text = await res.text();

  const contents: string[] = [];
  for (const line of text.split("\n")) {
    if (!line.startsWith("data: ")) continue;
    const payload = line.slice(6);
    if (payload === "[DONE]") continue;
    const chunk = JSON.parse(payload);
    const c = chunk.choices?.[0]?.delta?.content;
    if (typeof c === "string" && c.length > 0) contents.push(c);
  }
  return contents;
}

describe("incremental streaming (non-tool path)", () => {
  it("forwards deltas as separate chunks, not one buffered blob", async () => {
    const contents = await streamContents(["Hello", ", ", "world", "!"]);
    // Genuinely incremental: each delta is its own chunk.
    expect(contents.length).toBeGreaterThan(1);
    // Lossless and in-order: reconstructs the full answer exactly once.
    expect(contents.join("")).toBe("Hello, world!");
  });

  it("emits the trailing remainder once when the final text outruns the delta stream", async () => {
    // Deltas cover a prefix ("Hello wor"); the authoritative full text is longer —
    // the renderer must send the "ld" tail exactly once, never re-send the prefix.
    const contents = await streamContents(["Hello ", "wor"], "Hello world");
    expect(contents.join("")).toBe("Hello world");
    // No duplicated prefix.
    expect(contents.join("").match(/Hello/g)?.length).toBe(1);
  });
});

describe("keepalive on a silent turn (tool turns are buffered, so the stream can be quiet for minutes)", () => {
  it("sends a data chunk, not an SSE comment, so a client's last-chunk clock keeps ticking", async () => {
    // A stream carrying only comments looks alive at the socket but dead to a client that
    // measures liveness by data chunks: it warns "no stream output" and can trip its stale
    // watchdog, reconnecting (and re-sending the turn) mid-flight.
    scripted.deltas = ["listo"];
    scripted.fullText = "listo";
    let release!: () => void;
    scripted.gate = new Promise<void>((r) => { release = r; });
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout", "setInterval", "clearInterval"] });
    try {
      const body = ChatCompletionRequest.parse({
        model: "m365-copilot",
        stream: true,
        messages: [{ role: "user", content: "hello" }],
      });
      const pending = handleChatCompletion(body, new SessionPool()).then((res) => res.text());
      await vi.advanceTimersByTimeAsync(16_000); // the turn has said nothing yet
      release();
      const text = await pending;

      // At least one heartbeat, and it is a no-op data chunk (empty delta, no finish
      // marker). A client that resets its liveness clock on data chunks sees the turn
      // as live; the comment this replaced (`: keepalive`) it does not see at all.
      const beats = text
        .split("\n")
        .filter((l) => l.startsWith("data: ") && l !== "data: [DONE]")
        .map((l) => JSON.parse(l.slice(6)))
        .filter((c) => c.choices?.[0]?.finish_reason === null && Object.keys(c.choices[0].delta ?? {}).length === 0);
      expect(beats.length).toBeGreaterThan(0);

      // The heartbeat is a no-op: the turn's own text is still emitted exactly once.
      const contents = text
        .split("\n")
        .filter((l) => l.startsWith("data: ") && l !== "data: [DONE]")
        .map((l) => JSON.parse(l.slice(6)).choices?.[0]?.delta?.content)
        .filter((c) => typeof c === "string" && c.length > 0);
      expect(contents.join("")).toBe("listo");
    } finally {
      scripted.gate = null;
      vi.useRealTimers();
    }
  });
});

/** Drive one streaming request and collect content deltas AND error chunks. */
async function streamRaw(
  deltas: string[],
  fullText?: string,
): Promise<{ contents: string[]; errors: any[] }> {
  scripted.deltas = deltas;
  scripted.fullText = fullText;
  const body = ChatCompletionRequest.parse({
    model: "claude-opus",
    stream: true,
    messages: [{ role: "user", content: "hello" }],
  });
  const res = await handleChatCompletion(body, new SessionPool());
  const text = await res.text();

  const contents: string[] = [];
  const errors: any[] = [];
  for (const line of text.split("\n")) {
    if (!line.startsWith("data: ")) continue;
    const payload = line.slice(6);
    if (payload === "[DONE]") continue;
    const chunk = JSON.parse(payload);
    const c = chunk.choices?.[0]?.delta?.content;
    if (typeof c === "string" && c.length > 0) contents.push(c);
    if (chunk.error) errors.push(chunk.error);
  }
  return { contents, errors };
}

describe("priority-access exhaustion on the streaming path", () => {
  const REFUSAL =
    "You've used your available priority access to the Opus model for today. " +
    "You can choose another available model or wait until tomorrow to use the Opus model again.";

  it("never leaks the refusal to the client as content", async () => {
    // Chunked the way M365 actually streams it — the gate must hold the head.
    const deltas = REFUSAL.match(/.{1,12}/g)!;
    const { contents } = await streamRaw(deltas);
    expect(contents.join("")).not.toContain("priority access");
    expect(contents.join("")).toBe("");
  });

  it("emits a machine-readable error chunk, not just prose", async () => {
    const { errors } = await streamRaw(REFUSAL.match(/.{1,12}/g)!);
    expect(errors).toHaveLength(1);
    // A streaming client must be able to tell a quota wall from a transient
    // upstream blip without string-matching the message.
    expect(errors[0].code).toBe("priority_access_exhausted");
    expect(errors[0].type).toBe("rate_limit_error");
    expect(errors[0].retry_after).toBeGreaterThan(0);
  });

  it("still streams an ordinary answer that merely starts with \"You\"", async () => {
    const { contents, errors } = await streamRaw(["You", "r code ", "has a bug."]);
    expect(errors).toHaveLength(0);
    expect(contents.join("")).toBe("Your code has a bug.");
  });
});

describe("a tool call the proxy can't read", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const UNCLOSED = "Let me look at the files.\n```bash\nls -la";

  async function ask(replies: string[]) {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = replies.map((fullText) => ({ fullText }));
    const body = ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream: false, tools, messages: [{ role: "user", content: `list files ${Math.random()}` }] });
    const msg = (await (await handleChatCompletion(body, new SessionPool())).json()).choices[0].message;
    scripted.queue = [];
    return msg;
  }
  afterEach(() => { delete process.env.M365_NO_FENCE_RETRY; });

  it("asks for it again, saying what was wrong, and runs the call it gets", async () => {
    const msg = await ask([UNCLOSED, "```bash\nls -la\n```"]);
    expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "ls -la" });
    expect(scripted.texts).toHaveLength(2);
    expect(scripted.texts[1]).toContain("couldn't be read as a tool call — its closing ``` never came on a line of its own");
  });

  it("says beside that call what the first reply said, not its answer to the re-ask (§64 F181)", async () => {
    const msg = await ask([UNCLOSED, "Here it is again, closed.\n```bash\nls -la\n```"]);
    expect(msg.content).toBe("Let me look at the files.");
  });

  it("keeps the lead-in to the damaged call after an example block (#198)", async () => {
    const first = "The script prints this:\n```python\nprint(1)\n```\nRunning it:\n```bash\npython demo.py";
    const msg = await ask([first, "Here it is again.\n```bash\npython demo.py\n```"]);
    expect(scripted.texts).toHaveLength(2);
    expect(msg.content).toBe("The script prints this:\n```python\nprint(1)\n```\nRunning it:");
    expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "python demo.py" });
  });

  it("asks once: when the answer can't be read either, the first reply goes out as text", async () => {
    const msg = await ask([UNCLOSED, "Sorry, here it is:\n```bash\nls -la", "```bash\nls\n```"]);
    expect(msg.tool_calls).toBeUndefined();
    expect(scripted.texts).toHaveLength(2);
    expect(msg.content).toBe(UNCLOSED);
  });

  it("passes on the first reply when the answer to the re-ask has no call (#172)", async () => {
    // `claude-auto`'s live answer. Before #172 the client got it in place of the README.
    const readme = "Here is the README:\n```text\n# Readme\n```bash\nnpm i\n```\nThen run npm test.\n";
    const msg = await ask([readme, "That `bash` block was part of the README text you asked me to send back, not a command for you to run. Nothing needed to run, and the task is done."]);
    expect(scripted.texts).toHaveLength(2);
    expect(msg.tool_calls).toBeUndefined();
    expect(msg.content).toBe(readme);
    // Instructions that end in an example whose closer never came: the same.
    const setup = "To set up the project, install its dependencies and then run the tests:\n\n```bash\nnpm install\nnpm test\n";
    const again = await ask([setup, "I didn't mean to run anything. That reply was the text you asked for, so there's nothing to run."]);
    expect(scripted.texts).toHaveLength(2);
    expect(again.content).toBe(setup);
  });

  it("doesn't force a call after asking again, whatever the answer to that was", async () => {
    // The re-ask told the model it could reply without the call; a confab retry
    // on that reply would force the call anyway (review, #71).
    const msg = await ask([UNCLOSED, "I don't have access to your project files or the ability to run commands here.", "```bash\nls\n```"]);
    expect(msg.tool_calls).toBeUndefined();
    expect(scripted.texts).toHaveLength(2);
  });

  it("asks again for a call inside a block that never closed, not for an example in one that did (#139)", async () => {
    const inside = "The fix:\n```python\nx = 1\n```bash\nsed -i s/a/b/ f.py && pytest\n```";
    const msg = await ask([inside, "```bash\nsed -i s/a/b/ f.py && pytest\n```"]);
    expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "sed -i s/a/b/ f.py && pytest" });
    expect(scripted.texts).toHaveLength(2);
    expect(scripted.texts[1]).toContain("couldn't be read as a tool call — it was inside a ```python block that was never closed");
    await ask(["Save this as README.md:\n```markdown\n# Readme\n```bash\nnpm i\n```\n```"]);
    expect(scripted.texts).toHaveLength(1);
  });

  it("passes on a Markdown document that never closed, not the answer to a question about its example", async () => {
    // Its ```bash example isn't asked about: that spends a turn, and before #172 the client got the model's reply to it instead of the document.
    const readme = "Here is the README:\n```markdown\n# Readme\n```bash\nnpm i\n```\nThen run npm test.\n";
    const msg = await ask([readme, "That block was an example in the README, not a command to run."]);
    expect(scripted.texts).toHaveLength(1);
    expect(msg.tool_calls).toBeUndefined();
    expect(msg.content).toContain("# Readme");
  });

  it("doesn't ask when nothing in the reply was a tool call, or when turned off", async () => {
    await ask(["Done. The function is:\n\n```python\ndef f():\n    return 1"]);
    expect(scripted.texts).toHaveLength(1);
    process.env.M365_NO_FENCE_RETRY = "1";
    await ask([UNCLOSED, "```bash\nls\n```"]);
    expect(scripted.texts).toHaveLength(1);
  });

  it("asks again instead of running a write block with an empty required body, and skips a retracted one (#200)", async () => {
    const piTools = [
      { type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } },
      { type: "function", function: { name: "write", parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } }, required: ["path", "content"] } } },
    ];
    const run = async (replies: string[], pool = new SessionPool(), messages?: unknown[]) => {
      scripted.result = null;
      scripted.texts = [];
      scripted.queue = replies.map((fullText) => ({ fullText }));
      const body = ChatCompletionRequest.parse({
        model: "gpt-5.6-think-deeper",
        stream: false,
        tools: piTools,
        messages: messages ?? [{ role: "user", content: `create file ${Math.random()}` }],
      });
      const msg = (await (await handleChatCompletion(body, pool)).json()).choices[0].message;
      scripted.queue = [];
      return msg;
    };

    // Lone empty write block: re-asked instead of writing content: "".
    const retried = await run([
      "I'll create the file.\n\n```write\npath: README.md\n```",
      "```write\npath: README.md\n\n# Readme\n```",
    ]);
    expect(scripted.texts).toHaveLength(2);
    expect(scripted.texts[1]).toContain("couldn't be read as a tool call — its content is empty");
    expect(retried.tool_calls).toHaveLength(1);
    expect(retried.tool_calls[0].function.name).toBe("write");
    expect(JSON.parse(retried.tool_calls[0].function.arguments)).toEqual({ path: "README.md", content: "# Readme" });
    expect(retried.content).toBe("I'll create the file.");

    // Retracted empty write followed by a real bash call: skips the empty write, runs bash in one turn,
    // and does not report a dropped second call on the next request.
    const retracted = [
      "I'll create SAMPLE.md now.",
      "",
      "```write",
      "path: SAMPLE.MD",
      "```",
      "",
      "Wait — let me do this correctly in one shot:",
      "",
      "```bash",
      "printf 'hello\\n' > SAMPLE.md",
      "```",
    ].join("\n");
    const pool = new SessionPool();
    const prompt = { role: "user", content: `create sample ${Math.random()}` };
    const skipped = await run([retracted], pool, [prompt]);
    expect(scripted.texts).toHaveLength(1);
    expect(skipped.tool_calls).toHaveLength(1);
    expect(skipped.tool_calls[0].function.name).toBe("bash");
    expect(JSON.parse(skipped.tool_calls[0].function.arguments)).toEqual({ command: "printf 'hello\\n' > SAMPLE.md" });

    const followUp = await run(["Done."], pool, [
      prompt,
      { role: "assistant", content: skipped.content, tool_calls: skipped.tool_calls },
      { role: "tool", tool_call_id: skipped.tool_calls[0].id, content: "" },
    ]);
    expect(followUp.content).toBe("Done.");
    expect(scripted.texts[0]).not.toContain("only the first of the");

    // With M365_INJECT_REPLY_TOOL=1 and long prose, a retracted empty write ahead of bash is not
    // misread as a two-call prose document either.
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    try {
      const withReplyBlock = [
        "```reply",
        "I will create SAMPLE.md with a clean example directory listing and then inspect its first lines. ".repeat(4),
        "```",
        "",
        "```write",
        "path: SAMPLE.MD",
        "```",
        "",
        "Wait — let me do this correctly in one shot:",
        "",
        "```bash",
        "printf 'hello\\n' > SAMPLE.md",
        "```",
      ].join("\n");
      const msg = await run([withReplyBlock]);
      expect(scripted.texts).toHaveLength(1);
      expect(msg.tool_calls).toHaveLength(1);
      expect(msg.tool_calls[0].function.name).toBe("bash");
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "printf 'hello\\n' > SAMPLE.md" });
    } finally {
      vi.unstubAllEnvs();
    }
  });

  it("runs after an Apology retry and still sends the closed call through the [Type]: guard", async () => {
    const psTools = [{ type: "function", function: { name: "exec_command", description: "Runs a PowerShell command", parameters: { type: "object", properties: { cmd: { type: "string" } }, required: ["cmd"] } } }];
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [
      { fullText: "Sorry, it looks like I can't chat about this.", contentOrigin: "DeepLeo", apology: true },
      { fullText: "```powershell\n$u = Get-Content a.txt" },
      { fullText: "```powershell\n$u = :Replace($c, '1', '2')\nSet-Content a.txt $u\n```" },
      { fullText: "```powershell\n$u = [System.Text.RegularExpressions.Regex]::Replace($c, '1', '2')\nSet-Content a.txt $u\n```" },
    ];
    const body = ChatCompletionRequest.parse({
      model: "gpt-6.1-sol",
      stream: false,
      tools: psTools,
      messages: [{ role: "user", content: `edit a.txt ${Math.random()}` }],
    });
    const msg = (await (await handleChatCompletion(body, new SessionPool())).json()).choices[0].message;
    scripted.queue = [];
    expect(scripted.texts).toHaveLength(4);
    expect(scripted.texts[2]).toContain("couldn't be read as a tool call");
    expect(scripted.texts[3]).toContain("didn't run your last command");
    expect(JSON.parse(msg.tool_calls[0].function.arguments).cmd).toContain("[System.Text.RegularExpressions.Regex]::Replace(");
  });
});

describe("the synthetic reply tool: its block is the model's text, and the calls are read with the request's own list", () => {
  const tools: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [{
    type: "function",
    function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } },
  }];

  beforeEach(() => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
    vi.stubEnv("M365_FRAMING_VARIANT", "baseline");
    vi.stubEnv("M365_NO_CONFAB_RETRY", "1");
    // The tests that enable the forcing retry script one forced turn: with another count
    // exported in the shell, a turn that they don't script gets the reply of another test.
    vi.stubEnv("M365_CONFAB_RETRIES", "1");
    scripted.texts = [];
    scripted.result = null;
  });
  afterEach(() => { vi.unstubAllEnvs(); scripted.queue = []; });

  async function ask(replies: Array<string | (typeof scripted.queue)[number]>, stream: boolean, requestTools: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = tools) {
    scripted.queue = replies.map(reply => (typeof reply === "string" ? { fullText: reply } : reply));
    const turnsBefore = scripted.texts.length;
    const response = await handleChatCompletion(ChatCompletionRequest.parse({
      model: "gpt-5.6-think-deeper", stream, tools: requestTools,
      messages: [{ role: "user", content: "inspect the files" }],
    }), new SessionPool());
    expect(response.status).toBe(200);
    const message = stream ? await streamed(response) : (await response.json()).choices[0].message;
    // One upstream turn for each scripted reply: a turn that the test didn't script would
    // get the reply that another test left behind, and a re-ask would go unnoticed.
    expect(scripted.texts.length - turnsBefore).toBe(replies.length);
    return message;
  }

  async function streamed(response: Response) {
    const chunks = (await response.text()).split("\n")
      .filter(line => line.startsWith("data: ") && line !== "data: [DONE]")
      .map(line => JSON.parse(line.slice(6)));
    expect(chunks.some(chunk => chunk.error)).toBe(false);
    const deltas = chunks.map(chunk => chunk.choices?.[0]?.delta).filter(Boolean);
    return {
      content: deltas.map(delta => delta.content ?? "").join("") || null,
      tool_calls: deltas.flatMap(delta => delta.tool_calls ?? []),
    };
  }

  for (const stream of [false, true]) {
    it(`keeps a nested example and drops the following instruction (#201), stream=${stream}`, async () => {
      const answer = "Example:\n```\n```bash\necho example\n```\n```";
      const msg = await ask([answer + "\nRun this to list the files.\n```bash\nls\n```"], stream);
      expect(msg.content).toBe(answer);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "ls" });
    });

    it(`keeps the example but drops the instruction to run the call (#201), stream=${stream}`, async () => {
      const answer = "Here is an example:\n```markdown\nYou can copy [1](https://example.com).\n```";
      const msg = await ask([answer + "\nRun this to list the files.\n```bash\nls\n```"], stream);
      expect(msg.content).toBe(answer);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "ls" });
    });

    it(`keeps the answer before a tool call, including its example and text past 800 characters (#201), stream=${stream}`, async () => {
      const answer = [
        "A fenced code block looks like this:",
        "````markdown", "```sh", "echo hello", "```", "````",
        "You open with three backticks and an optional language tag.",
        "The language tag selects highlighting. ".repeat(24).trim(),
        "Now the listing:",
      ].join("\n");
      const msg = await ask([answer + "\n```bash\nls\n```\nThe directory is empty."], stream);
      expect(msg.content).toBe(answer);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "ls" });
    });

    it(`uses the fresh conversation's text after a failed re-ask for an unclosed call (#194), stream=${stream}`, async () => {
      const first = "I'll list the files.\n\n```bash\nls";
      const failed = { fullText: "", messageType: "Disengaged" };
      const prose = await ask([first, failed, "No files found."], stream);
      expect(prose.content).toBe("No files found.");
      expect(prose.tool_calls ?? []).toHaveLength(0);

      const call = await ask([first, failed, "Checking the directory.\n\n```bash\npwd\n```"], stream);
      expect(call.content).toBe("Checking the directory.");
      expect(JSON.parse(call.tool_calls[0].function.arguments)).toEqual({ command: "pwd" });
    });

    for (const setting of ["flag", "variant"]) {
      it(`handles reply-only and mixed fences with ${setting}, stream=${stream}`, async () => {
        vi.stubEnv(setting === "flag" ? "M365_INJECT_REPLY_TOOL" : "M365_FRAMING_VARIANT", setting === "flag" ? "1" : "reply_tool");
        const reply = "```reply\nI will inspect the files first.\n```";
        const only = await ask([reply], stream);
        expect(only.content).toBe("I will inspect the files first.");
        expect(only.tool_calls ?? []).toHaveLength(0);
        expect(scripted.texts.at(-1)).toContain("```reply");
        const mixed = await ask([`${reply}\n\`\`\`bash\nls -la\n\`\`\``], stream);
        expect(mixed.content).toBe("I will inspect the files first.");
        expect(mixed.tool_calls).toHaveLength(1);
        expect(mixed.tool_calls[0].function.name).toBe("bash");
        expect(JSON.parse(mixed.tool_calls[0].function.arguments).command).toBe("ls -la");
      });
    }

    it(`keeps disabled fences literal and the JSON tolerance fallback, stream=${stream}`, async () => {
      const literal = "```reply\nThe answer is ready.\n```";
      expect((await ask([literal], stream)).content).toBe(literal);
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect((await ask(['{"tool":"reply","arguments":{"text":"The answer is ready."}}'], stream)).content).toBe("The answer is ready.");
    });

    it(`does not narrate a reply after the real call, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const msg = await ask(["```bash\nls\n```\n```reply\nThe files have been listed.\n```"], stream);
      expect(msg.content).toBeNull();
      expect(msg.tool_calls).toHaveLength(1);
    });

    it(`keeps narration filtering and its opt-out, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const reply = "```reply\nRun this to list the files.\n```\n```bash\nls\n```";
      expect((await ask([reply], stream)).content).toBeNull();
      vi.stubEnv("M365_NO_NARRATION", "1");
      expect((await ask(["```reply\nI will inspect the files.\n```\n```bash\nls\n```"], stream)).content).toBeNull();
    });

    it(`guards a damaged PowerShell call after reply and retains original narration, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const psTools: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [{ type: "function", function: { name: "exec_command", description: "Runs a PowerShell command", parameters: { type: "object", properties: { cmd: { type: "string" } } } } }];
      const first = "```reply\nI will update the port.\n```\n```powershell\n$u = :Replace($c, '1', '2')\nSet-Content a.txt $u\n```";
      const again = "```reply\nResending with the full type name.\n```\n```powershell\n$u = [System.Text.RegularExpressions.Regex]::Replace($c, '1', '2')\nSet-Content a.txt $u\n```";
      const msg = await ask([first, again], stream, psTools);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("didn't run your last command");
      expect(msg.content).toBe("I will update the port.");
      expect(JSON.parse(msg.tool_calls[0].function.arguments).cmd).toContain("[System.Text.RegularExpressions.Regex]::Replace(");
    });

    it(`fails closed when reply precedes a damaged retry too, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const damaged = "```reply\nI will update the port.\n```\n```powershell\n$u = :Replace($c, '1', '2')\nSet-Content a.txt $u\n```";
      scripted.queue = [{ fullText: damaged }, { fullText: damaged }];
      const response = await handleChatCompletion(ChatCompletionRequest.parse({
        model: "gpt-6.1-sol", stream,
        tools: [{ type: "function", function: { name: "exec_command", description: "Runs a PowerShell command", parameters: { type: "object", properties: { cmd: { type: "string" } } } } }],
        messages: [{ role: "user", content: "update the port" }],
      }), new SessionPool());
      if (stream) {
        const text = await response.text();
        expect(text).toContain('"type":"damaged_tool_call"');
        expect(text).not.toContain('"tool_calls"');
      } else {
        expect(response.status).toBe(502);
        expect((await response.json()).error.type).toBe("damaged_tool_call");
      }
      expect(scripted.texts).toHaveLength(2);
    });

    it(`passes on an answer whole when its reply block holds a code block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // `claude-sonnet`, Dec 2 2026: the fence scanner reads the sample's bare ``` line as the end of the reply block.
      const answer = "Here's a short sample:\n\n```\n M src/main.py\n?? notes.txt\n```\n\n` M` is a modified file and `??` an untracked one.";
      expect((await ask(["```reply\n" + answer + "\n```"], stream)).content).toBe(answer);
      // The same answer when the reply block's closing fence never came.
      expect((await ask(["```reply\n" + answer], stream)).content).toBe(answer);
      expect(scripted.texts).toHaveLength(2); // one turn each: no re-ask
    });

    it(`keeps the text beside a reply block, and every reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect((await ask(["The build failed on the lint step.\n\n```reply\nShall I fix the lint errors?\n```"], stream)).content)
        .toBe("The build failed on the lint step.\n\nShall I fix the lint errors?");
      expect((await ask(["```reply\nPart one.\n```\n\n```reply\nPart two.\n```"], stream)).content).toBe("Part one.\n\nPart two.");
    });

    // The output ceiling as the handler read it when it was loaded: 12,000 characters, or
    // M365_OUTPUT_CHAR_CEILING from the shell that runs the tests (with 0 nothing is measured).
    const ceiling = process.env.M365_OUTPUT_CHAR_CEILING !== undefined ? Number(process.env.M365_OUTPUT_CHAR_CEILING) : 12_000;
    it.skipIf(!(ceiling >= 100))(`measures the output ceiling on the reply as the model wrote it, with its reply block's fence lines, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const send = async (reply: string): Promise<{ finish: string; content: string }> => {
        scripted.queue = [{ fullText: reply }];
        const response = await handleChatCompletion(ChatCompletionRequest.parse({
          model: "gpt-5.6-think-deeper", stream, tools,
          messages: [{ role: "user", content: "explain the build" }],
        }), new SessionPool());
        if (!stream) {
          const choice = (await response.json()).choices[0];
          return { finish: choice.finish_reason, content: choice.message.content };
        }
        const chunks = (await response.text()).split("\n")
          .filter(line => line.startsWith("data: ") && line !== "data: [DONE]")
          .map(line => JSON.parse(line.slice(6)));
        return {
          finish: chunks.map(chunk => chunk.choices?.[0]?.finish_reason).filter(Boolean).at(-1),
          content: chunks.map(chunk => chunk.choices?.[0]?.delta?.content ?? "").join(""),
        };
      };
      const answer = (chars: number): string => `${"The build runs in three steps. ".repeat(Math.ceil(chars / 31)).slice(0, chars - 1)}.`;
      // The block's two fence lines are 13 of the reply's characters: this reply is 3 over the
      // ceiling, and its text is 10 under it. Without the option the fence lines go out with the
      // text, and the reply ends as "length".
      const over = await send(`\`\`\`reply\n${answer(ceiling - 10)}\n\`\`\``);
      expect(over.content).toBe(answer(ceiling - 10));
      expect(over.finish).toBe("length");
      // 7 under the ceiling with its fence lines.
      expect((await send(`\`\`\`reply\n${answer(ceiling - 20)}\n\`\`\``)).finish).toBe("stop");
      // A reply without a block is measured on its own text.
      expect((await send(answer(ceiling - 10))).finish).toBe("stop");
      expect((await send(answer(ceiling))).finish).toBe("length");
    });

    // pi reads a "length" stop below the model's `maxTokens` as a context overflow: it drops the
    // answer, and under `pi -p` it prints nothing (Dec 14 2026, a 12,151-char review lost).
    it.skipIf(!(ceiling >= 100))(`reports the client's output limit as reached on a "length" answer, stream=${stream}`, async () => {
      vi.stubEnv("M365_REPORT_USAGE", "");
      const send = async (reply: string, limits: { max_completion_tokens?: number | null; max_tokens?: number }, askUsage = true) => {
        scripted.queue = [{ fullText: reply }];
        const response = await handleChatCompletion(ChatCompletionRequest.parse({
          model: "gpt-5.6-think-deeper", stream, ...limits,
          ...(stream && askUsage ? { stream_options: { include_usage: true } } : {}),
          messages: [{ role: "user", content: "write the review" }],
        }), new SessionPool());
        if (!stream) {
          const json = await response.json();
          return { finish: json.choices[0].finish_reason, completion: json.usage.completion_tokens, content: json.choices[0].message.content };
        }
        const chunks = (await response.text()).split("\n")
          .filter(line => line.startsWith("data: ") && line !== "data: [DONE]")
          .map(line => JSON.parse(line.slice(6)));
        return {
          finish: chunks.map(chunk => chunk.choices?.[0]?.finish_reason).filter(Boolean).at(-1),
          completion: chunks.map(chunk => chunk.usage?.completion_tokens).filter(n => n !== undefined).at(-1),
          content: chunks.map(chunk => chunk.choices?.[0]?.delta?.content ?? "").join(""),
        };
      };
      const long = "A".repeat(ceiling + 151);
      const cut = await send(long, { max_completion_tokens: 16384 });
      expect(cut.finish).toBe("length");
      expect(cut.completion).toBe(16384);
      expect(cut.content).toBe(long);
      // The older name of the same limit.
      expect((await send(long, { max_tokens: 9000 })).completion).toBe(9000);
      // Usage not asked for (pi with supportsUsageInStreaming:false): a "length" answer still carries it.
      expect((await send(long, { max_completion_tokens: 16384 }, false)).completion).toBe(16384);
      if (stream) expect((await send("A short answer.", { max_completion_tokens: 16384 }, false)).completion).toBeUndefined();
      // No limit asked: the estimate stands.
      expect((await send(long, {})).completion).toBeLessThan(16384);
      // A limit under the reply's estimate: the estimate is reported.
      expect((await send(long, { max_tokens: 100 })).completion).toBe(Math.ceil(long.length / 4));
      // null is no limit; the older name counts then.
      expect((await send(long, { max_completion_tokens: null })).completion).toBe(Math.ceil(long.length / 4));
      expect((await send(long, { max_completion_tokens: null, max_tokens: 9000 })).completion).toBe(9000);
      // An answer under the ceiling keeps its estimate.
      const short = await send("A short answer.", { max_completion_tokens: 16384 });
      expect(short.finish).toBe("stop");
      expect(short.completion).toBeLessThan(100);
      // M365_REPORT_USAGE=0 keeps its zeros, limit or not.
      vi.stubEnv("M365_REPORT_USAGE", "0");
      expect((await send(long, { max_completion_tokens: 16384 })).completion).toBe(0);
    });

    it(`forces a call after a give-up written in a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      vi.stubEnv("M365_NO_CONFAB_RETRY", "");
      const msg = await ask(["```reply\nI can't access the files in this session. Please paste the contents of package.json.\n```", "```bash\ncat package.json\n```"], stream);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("ARE present on a real filesystem");
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("cat package.json");
    });

    it(`returns the 502 for a remote artifact named in a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      vi.stubEnv("M365_NO_CONFAB_RETRY", "");
      const artifact = "```reply\nUpdated the plan. Download it: sandbox:/mnt/data/plan.md\n```";
      scripted.queue = [{ fullText: artifact }, { fullText: artifact }];
      const response = await handleChatCompletion(ChatCompletionRequest.parse({
        model: "gpt-5.6-think-deeper", stream, tools,
        messages: [{ role: "user", content: "update the plan" }],
      }), new SessionPool());
      const text = await response.text();
      expect(text).toContain("file_mutation_without_local_tool");
      if (!stream) expect(response.status).toBe(502);
    });

    it(`asks again for a call that never closed after a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const msg = await ask(["```reply\nI'll write the file.\n```\n```bash\ncat > a.txt <<'EOF'\nhello", "```bash\ncat > a.txt <<'EOF'\nhello\nEOF\n```"], stream);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("couldn't be read as a tool call");
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("cat > a.txt <<'EOF'\nhello\nEOF");
      expect(msg.content).toBe("I'll write the file.");
    });

    it(`passes on the first reply when the re-ask is answered in a reply block (#172), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const readme = "Here is the README:\n```text\n# Readme\n```bash\nnpm i\n```\nThen run npm test.\n";
      const msg = await ask([readme, "```reply\nThat `bash` block was part of the README text you asked me to send back, not a command for you to run.\n```"], stream);
      expect(scripted.texts).toHaveLength(2);
      expect(msg.content).toBe(readme);
    });

    it(`passes on a call to the caller's own reply tool, stream=${stream}`, async () => {
      const own: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [...tools!, {
        type: "function",
        function: { name: "reply", description: "Post a reply in the thread", parameters: { type: "object", properties: { to: { type: "string" }, body: { type: "string" } } } },
      }];
      for (const option of ["", "1"]) {
        vi.stubEnv("M365_INJECT_REPLY_TOOL", option);
        const msg = await ask(["```reply\nto: #deploys\n\nDeployed to staging.\n```"], stream, own);
        expect(msg.tool_calls).toHaveLength(1);
        expect(msg.tool_calls[0].function.name).toBe("reply");
        expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ to: "#deploys", body: "Deployed to staging." });
      }
    });

    it(`doesn't show the reply tool to a request with an empty tool list, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      await ask(["HTTP 404 means Not Found."], stream, []);
      expect(scripted.texts.at(-1)).not.toContain("```reply");
    });

    it(`reads a reply block as text when the prompt showed the tool, whatever the option says afterwards, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // The option reads as off after the prompt was sent (M365_FRAMING_FILE can change it between two reads).
      const msg = await ask([{ fullText: "```reply\nThe answer is ready.\n```", onRun: () => vi.stubEnv("M365_INJECT_REPLY_TOOL", "") }], stream);
      expect(scripted.texts.at(-1)).toContain("```reply");
      expect(msg.content).toBe("The answer is ready.");
    });

    it(`sends the text of a reply block before the call, and not the block after it, with a code block inside, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const msg = await ask(["```reply\nIt prints this:\n```\nfoo\n```\nChecking the files next.\n```\n\n```bash\nls\n```\n```reply\nThe files are listed.\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("It prints this:\n```\nfoo\n```\nChecking the files next.");
    });

    // The calls beside a reply block are read with the request's own list, as without
    // the option: the block is text, and no call that the parser counts (hyp §69 F193).
    it(`runs a call that ends in native markup after a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // No closing fence: the parser reads such a call only when it has found no other call (§24 F57).
      const msg = await ask(["```reply\nI'll list the files.\n```\n\n```bash\nls -la\n</invoke>"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls -la");
      expect(msg.content).toBe("I'll list the files.");
      expect(scripted.texts).toHaveLength(1);
    });

    it(`runs a call in the JSON form, or in a tool_call block, after a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const json = '{"tool":"bash","arguments":{"command":"ls"}}';
      for (const call of [json, "```tool_call\n" + json + "\n```"]) {
        const msg = await ask(["```reply\nI'll list the files.\n```\n\n" + call], stream);
        expect(msg.tool_calls).toHaveLength(1);
        expect(msg.tool_calls[0].function.name).toBe("bash");
        expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      }
    });

    it(`runs the corrected copy of a restated call when the correction is in a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const cmd = (grep: string) => `cd /tmp/proj && rm logs/a.txt && for f in logs/*.txt; do mv "$f" "\${f%.txt}.log"; done && ls logs; grep -n '${grep}' index.html`;
      const said = "```reply\nOops, that closing fence is wrong. Here is the same command, correctly formatted:\n```";
      const msg = await ask(["```bash\n" + cmd("href\\|src") + "</bash>\n```\n\n" + said + "\n\n```bash\n" + cmd("href") + "\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe(cmd("href"));
    });

    // The first copy has no native markup, so the sentence in the reply block is the
    // only sign of a correction. The parser reads the calls without that block, and
    // reads the block for this one comparison (hyp §69 F193).
    it(`runs the corrected copy when only the reply block between the two copies says it is one, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const cmd = (grep: string) => `cd /tmp/proj && rm logs/a.txt && for f in logs/*.txt; do mv "$f" "\${f%.txt}.log"; done && ls logs; grep -n '${grep}' index.html`;
      const copies = (between: string) => "```bash\n" + cmd("href\\|src") + "\n```\n\n" + between + "\n\n```bash\n" + cmd("href") + "\n```";
      const said = "```reply\nOops, that pattern is wrong. Here is the same command, correctly formatted:\n```";
      const commands = (msg: any) => msg.tool_calls.map((call: any) => JSON.parse(call.function.arguments).command);
      expect(commands(await ask([copies(said)], stream))).toEqual([cmd("href")]);
      // With M365_ALLOW_MULTI_TOOL too: one call, and not both copies.
      vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
      expect(commands(await ask([copies(said)], stream))).toEqual([cmd("href")]);
      vi.stubEnv("M365_ALLOW_MULTI_TOOL", "");
      // After 328 characters of prose, or a heading, two calls would be a document. The two copies are one call.
      const plan = "The logs are plain text, so the viewer can read them once they are renamed. Two of the files are empty "
        + "and can go. Next I'll rename the rest to `.log`, delete the two empty ones, and point the index page at the "
        + "local copies, keeping a backup of the page first so the change is easy to undo if anything looks wrong.";
      let msg = await ask([plan + "\n\n" + copies(said)], stream);
      expect(commands(msg)).toEqual([cmd("href")]);
      expect(msg.content).toBe(plan);
      msg = await ask(["## Renaming the logs\n\n" + copies(said)], stream);
      expect(commands(msg)).toEqual([cmd("href")]);
      // The plan in a reply block too, as a model that uses the tool writes it.
      msg = await ask(["```reply\n" + plan + "\n```\n\n" + copies(said)], stream);
      expect(commands(msg)).toEqual([cmd("href")]);
      expect(msg.content).toBe(plan);
      // A block that names no correction leaves two calls, and the first one is passed on, as for prose.
      expect(commands(await ask([copies("```reply\nThen the same for the index page:\n```")], stream))).toEqual([cmd("href\\|src")]);
    });

    it(`doesn't tell the model that the corrected copy never ran, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const said = "```reply\nOops, that closing fence is wrong. Here is the same command, correctly formatted:\n```";
      const pool = new SessionPool();
      const messages: any[] = [{ role: "user", content: `list the files ${Math.random()}` }];
      const request = () => handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream: false, tools, messages }), pool);
      scripted.queue = [{ fullText: "```bash\nls -la\n```\n\n" + said + "\n\n```bash\nls -la\n```" }, { fullText: "Done." }];
      const calls = (await (await request()).json()).choices[0].message.tool_calls;
      expect(calls).toHaveLength(1);
      messages.push({ role: "assistant", content: null, tool_calls: calls });
      messages.push({ role: "tool", tool_call_id: calls[0].id, content: "a.txt" });
      await request();
      // Two calls would make the next prompt open with "(Note: only the first of the 2 tool calls in your previous reply was run".
      expect(scripted.texts.at(-1)).toContain("a.txt");
      expect(scripted.texts.at(-1)).not.toContain("(Note:");
    });

    describe(`the next request's note, and the text beside the call, for the call that was passed on (hyp §69 F193, F194), stream=${stream}`, () => {
      const tail = "This lists the files of the project so that the next step can read the ones that matter, and it prints each name on a "
        + "line of its own with its size and date.";
      const AFTER = "(Note: only the tool call in your previous reply was acted on; anything you wrote after it was written before its result existed.";
      const ASKED = "(Note: the tool block that the last note asked about was not run. ";
      // An answer's sample holds a tool block, more of the answer follows it, and a call stands after the block: for
      // the fence scanner alone the example is the reply's first tool block, and the proxy asks about it.
      const exampleText = "A fenced block looks like this:\n\n```\n```bash\necho example\n```\n```";
      const sample = "```reply\n" + exampleText + "\n\n" + tail + "\n```\n\n```bash\nls\n```";
      const declined = "That block was an example in my answer. I did not mean to run it.";

      /** One request with the upstream turns `replies`, and then the request that carries the result of the call
       *  that it returned: the first response's message, and the second request's prompt. */
      async function twoRequests(replies: string[], count = 1): Promise<{ first: any; prompt: string }> {
        const pool = new SessionPool();
        const messages: any[] = [{ role: "user", content: `list the files ${Math.random()}` }];
        const request = (streamed: boolean) => handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream: streamed, tools, messages }), pool);
        scripted.queue = [...replies, "Done."].map(fullText => ({ fullText }));
        const before = scripted.texts.length;
        const response = await request(stream);
        const first = stream ? await streamed(response) : (await response.json()).choices[0].message;
        expect(scripted.texts.length - before).toBe(replies.length);
        expect(first.tool_calls).toHaveLength(count);
        const calls = first.tool_calls.map((call: any) => ({ id: call.id, type: "function", function: call.function }));
        messages.push({ role: "assistant", content: first.content, tool_calls: calls });
        for (const call of calls) messages.push({ role: "tool", tool_call_id: call.id, content: "a.txt" });
        await request(false);
        expect(scripted.texts.length - before).toBe(replies.length + 1);
        expect(scripted.texts.at(-1)).toContain("a.txt");
        return { first, prompt: scripted.texts.at(-1)! };
      }
      const command = (message: any): string => JSON.parse(message.tool_calls[0].function.arguments).command;

      beforeEach(() => vi.stubEnv("M365_INJECT_REPLY_TOOL", "1"));

      it("says which block ran when the model answers the proxy's question without a call", async () => {
        const { first, prompt } = await twoRequests([sample, declined]);
        expect(scripted.texts.at(-2)).toContain("it could be a call, or a part of the text in your ```reply block");
        // The call after the block is passed on, with the answer ahead of it. Nothing follows that call: the text
        // after the scanner's first tool block, which is the example, is not what the note measures.
        expect(command(first)).toBe("ls");
        expect(first.content).toBe(exampleText + "\n\n" + tail);
        expect(prompt.startsWith(ASKED + "The tool call in your reply before that note was run. Here is the real output of that call:)")).toBe(true);
        expect(prompt).not.toContain("anything you wrote after it");
        expect(prompt).not.toContain("your previous reply");
      });

      it("counts the calls and the text after the call in the reply before the question", async () => {
        let { first, prompt } = await twoRequests([sample + "\n\n```bash\npwd\n```", declined]);
        expect(command(first)).toBe("ls");
        expect(prompt.startsWith(ASKED + "Only the first of the 2 tool calls in your reply before that note was run; the other one was not. Here is")).toBe(true);
        // One sentence and the sample in the block, the call, and then 157 characters.
        const short = "```reply\n" + exampleText + "\n```\n\n```bash\nls\n```\n\n" + tail;
        ({ first, prompt } = await twoRequests([short, declined]));
        expect(command(first)).toBe("ls");
        expect(first.content).toBe(exampleText);
        expect(prompt.startsWith(ASKED + "Only the tool call in your reply before that note was acted on; anything you wrote after it was written")).toBe(true);
      });

      it("keeps the text ahead of the reply's own call when the answer sends that call again", async () => {
        // The answer sends the call that stood after the block: its lead-in is the full answer ahead of it.
        let { first, prompt } = await twoRequests([sample, "The sample was an example. This is the call that I meant:\n\n```bash\nls\n```"]);
        expect(command(first)).toBe("ls");
        expect(first.content).toBe(exampleText + "\n\n" + tail);
        expect(prompt).not.toContain("(Note:");
        // The answer sends the block that the question was about: its lead-in is the text ahead of that block.
        ({ first, prompt } = await twoRequests([sample, "```bash\necho example\n```"]));
        expect(command(first)).toBe("echo example");
        expect(first.content).toBe("A fenced block looks like this:");
        expect(prompt).not.toContain("(Note:");
      });

      it("reports the invented result despite an earlier tag before the call", async () => {
        const reply = "Results use <tool_response>.\n\n```reply\nListing files.\n```\n\n```bash\nls\n```\n<tool_response>invented";
        const { first, prompt } = await twoRequests([reply]);
        expect(command(first)).toBe("ls");
        expect(prompt).toContain("including the <tool_response> you wrote yourself, did not happen");
      });

      it("finds the call after a block with words on its opening line", async () => {
        // The scanner reads that line as prose and finds no call in the reply as written. The note measures the
        // text after the call that was read.
        const words = "```reply I'll list the files now.\nThen I'll read the ones that matter.\n```\n\n```bash\nls\n```";
        expect((await twoRequests([words + "\n\n" + tail])).prompt.startsWith(AFTER)).toBe(true);
        expect((await twoRequests([words + "\n\n```reply\n" + tail + "\n```"])).prompt.startsWith(AFTER)).toBe(true);
        expect((await twoRequests([words])).prompt).not.toContain("(Note:");
      });

      it("measures the text after the call in the reply as written when the reply's first tool block is the call", async () => {
        const said = "```reply\nI'll list the files.\n```\n\n```bash\nls\n```";
        expect((await twoRequests([said])).prompt).not.toContain("(Note:");
        // A block after the call is text after the call, with its fence lines, as in the reply as written.
        expect((await twoRequests([said + "\n\n```reply\n" + tail + "\n```"])).prompt.startsWith(AFTER)).toBe(true);
        expect((await twoRequests([said + "\n\n" + tail])).prompt.startsWith(AFTER)).toBe(true);
        // So is a block after the call that never closed and holds a sample between bare fences: 127 characters,
        // of which the text that the calls are read in has 41.
        const open = "```bash\nls\n```\n\n  ```reply\n  The listing will look like this:\n  ```\nSure: ```reply\nfile1.txt and file2.txt, each on a line of its own.\nThat is all.\n```";
        expect((await twoRequests([open])).prompt.startsWith(AFTER)).toBe(true);
        // A result in a block after the call: the handler's reading makes no cut there, and the note still
        // says that the model wrote a result itself, as it does without the reply tool.
        const wroteResult = await twoRequests(["```bash\nls\n```\n\n```reply\n<tool_response tool=\"bash\">\nfile1\n</tool_response>\nThe files are listed.\n```"]);
        expect(wroteResult.prompt.startsWith("(Note: only the first tool call in your previous reply was actually run. Everything you wrote after it, including the <tool_response> you wrote yourself, did not happen.")).toBe(true);
        // A reply that the proxy doesn't ask about, though it is a document without the reply tool and has no call
        // there: both readings have the same first tool block. The call is passed on in one turn, and the note is
        // the one for a model's last reply.
        const example = "```reply\nA fenced block looks like this:\n\n```\n```bash\necho example\n```\n```\n\n" + tail + "\n\n" + tail + "\n```";
        const unasked = await twoRequests([said + "\n\n" + example]);
        expect(command(unasked.first)).toBe("ls");
        expect(unasked.prompt.startsWith(AFTER)).toBe(true);
        // With the example ahead of the call, the reply is asked about, whether it is a document without the
        // reply tool (the text after the call makes it one) or not: for the count the first tool block of that
        // reading is in the block, and a call that the count took into a block has the same fence lines.
        const asked = await twoRequests([sample + "\n\n" + tail, "The sample was an example. This is the call that I meant:\n\n```bash\nls\n```"]);
        expect(scripted.texts.at(-2)).toContain("it could be a call, or a part of the text in your ```reply block");
        expect(command(asked.first)).toBe("ls");
        expect(asked.first.content).toBe(exampleText + "\n\n" + tail);
        // When the model answers the question without a call, the reply that is a document without the reply tool
        // goes out as text: a request without the option runs nothing of it, so the call after the block is not
        // passed on either.
        const pool = new SessionPool();
        scripted.queue = [sample + "\n\n" + tail, declined].map(fullText => ({ fullText }));
        const response = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream, tools, messages: [{ role: "user", content: `list the files ${Math.random()}` }] }), pool);
        const text = stream ? await streamed(response) : (await response.json()).choices[0].message;
        expect(text.tool_calls ?? []).toHaveLength(0);
        expect(text.content).toBe("A fenced block looks like this:\n\n```\n```bash\necho example\n```\n```\n\n" + tail + "\n\n```bash\nls\n```\n\n" + tail);
        // Without the text after the call the reply is no document there: the example is that reading's call, and
        // after an answer without a call the call after the block is passed on.
        const kept = await twoRequests([sample, declined]);
        expect(command(kept.first)).toBe("ls");
        expect(kept.prompt.startsWith(ASKED)).toBe(true);
        // With the option off the reply is read with the fence scanner alone.
        vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
        const off = await twoRequests([sample]);
        expect(command(off.first)).toBe("echo example");
        expect(off.prompt.startsWith("(Note: only the first of the 2 tool calls in your previous reply was run; the other one was not. Anything you wrote after it")).toBe(true);
      });

      it("counts only prose after the last call passed on when reporting a batch", async () => {
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
        const first = "```bash\nls\n```";
        const last = "```bash\necho " + "x".repeat(130) + "\n```";
        const batch = first + "\n\n" + last;
        expect((await twoRequests([batch], 2)).prompt).not.toContain("(Note:");
        expect((await twoRequests([first + "\n\n```bash\npwd\n```\n\n" + last], 3)).prompt).not.toContain("(Note:");
        const fabricated = await twoRequests([batch + "\n\n<tool_response tool=\"bash\">invented</tool_response>"], 2);
        expect(fabricated.prompt).toContain("the tool calls in your previous reply were actually run");
        expect(fabricated.prompt).toContain("the <tool_response> you wrote yourself");
        const withProse = await twoRequests([batch + "\n\n" + tail], 2);
        expect(withProse.prompt).toContain("only the tool calls in your previous reply were acted on");

        vi.stubEnv("M365_ALLOW_MULTI_TOOL", "0");
        const dropped = await twoRequests([batch]);
        expect(dropped.prompt).toContain("only the first of the 2 tool calls");
        expect(dropped.prompt).not.toContain("Anything you wrote after it");
        const between = await twoRequests([first + "\n\n" + tail + "\n\n" + last]);
        expect(between.prompt).toContain("Anything you wrote after it");
      });

      it("counts both calls of a reply whose second call is in a block that never closed, for an off value of M365_ALLOW_MULTI_TOOL (#197)", async () => {
        // A call, and then a block that never closed with a tool block in its lines. The handler's reading has two
        // calls and passes on the first. Where every call is passed on, the reply is read as without the reply
        // tool, which has the first call alone, and the note then counts one call.
        const open = "```bash\nls\n```\n```reply Here is what a cut result looks like, and the command that printed it:\n"
          + "````markdown\n# Title\n```\n```bash\nrm -rf dist\n```\nDon't run it yet.";
        for (const value of ["0", "false", "off", "no"]) {
          vi.stubEnv("M365_ALLOW_MULTI_TOOL", value);
          const { first, prompt } = await twoRequests([open]);
          expect(command(first)).toBe("ls");
          expect(prompt.startsWith("(Note: only the first of the 2 tool calls in your previous reply was run; the other one was not.")).toBe(true);
        }
        for (const value of ["true", "on", "yes"]) {
          vi.stubEnv("M365_ALLOW_MULTI_TOOL", value);
          const { first, prompt } = await twoRequests([open]);
          expect(command(first)).toBe("ls");
          expect(prompt.startsWith(AFTER)).toBe(true);
        }
      });
    });

    describe(`a quoted tag, a document in a block, a later call and a question whose turn moved (hyp §69 F193, F194), stream=${stream}`, () => {
      const commands = (message: any): string[] => (message.tool_calls ?? []).map((call: any) => JSON.parse(call.function.arguments).command);
      const quoted = "<tool_response tool=\"bash\">\nfile1\nfile2\n</tool_response>";

      beforeEach(() => vi.stubEnv("M365_INJECT_REPLY_TOOL", "1"));

      it("doesn't cut an answer at a tag that it quotes in a sample, and runs no example of it", async () => {
        // The answer shows a call and its result in a sample between bare fences. Ahead of the tag the block has
        // one bare fence, the sample's opening one: counted there alone, the block ends at it, the example is a
        // call ahead of the tag, and the reply is cut at the tag with the example passed on.
        const words = "```reply Here is how it looks\n```\n```bash\nls\n```\n" + quoted + "\n```\nThat is the listing.\n```";
        let msg = await ask([words], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe("Here is how it looks\n```\n```bash\nls\n```\n" + quoted + "\n```\nThat is the listing.");
        // Four examples in the sample: without the reply tool the cut reply is a document.
        msg = await ask(["```reply\nHere:\n```\n```bash\na\n```\n```bash\nb\n```\n```bash\nc\n```\n```bash\nd\n```\n" + quoted + "\n```\nDone.\n```"], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content.endsWith(quoted + "\n```\nDone.")).toBe(true);
        // One example: without the reply tool it is a call, so the proxy asks, and the answer goes out whole.
        msg = await ask(["```reply\nHere is how it looks:\n```\n```bash\nls\n```\n" + quoted + "\n```\nThat is the listing.\n```", "That block was an example."], stream);
        expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe("Here is how it looks:\n```\n```bash\nls\n```\n" + quoted + "\n```\nThat is the listing.");
        // A call that the model made, and then its own result: cut at the tag, as without the reply tool.
        msg = await ask(["```reply\nI'll list the files.\n```\n\n```bash\nls\n```\n" + quoted + "\n\nThe files are listed."], stream);
        expect(commands(msg)).toEqual(["ls"]);
        expect(msg.content).toBe("I'll list the files.");
      });

      it("reads the opening paragraph of an answer for the give-up checks when it is a document without the reply tool", async () => {
        vi.stubEnv("M365_NO_CONFAB_RETRY", "");
        const setup = (sentence: string) => "```reply\n# Setup\n\n" + sentence + " Install it:\n```\n```bash\nnpm install\n```\n```\nThen run it:\n```\n```bash\nnpm test\n```\n```\nThat is all.\n```";
        // Two samples with a tool block each: a document without the reply tool, whose opening paragraph alone is
        // read there. Read whole, the answer would get a forcing retry for a sentence of the document.
        for (const sentence of ["The script has been updated to count words.", "If you can't access the registry, use a mirror."]) {
          const msg = await ask([setup(sentence)], stream);
          expect(msg.tool_calls ?? []).toHaveLength(0);
          expect(msg.content).toContain(sentence);
          expect(msg.content.endsWith("That is all.")).toBe(true);
        }
        // A give-up in the opening paragraph is one.
        const gaveUp = "```reply\nI can't access your files, so please paste them here.\n\n## Setup\n```\n```bash\nnpm install\n```\n```\nThen run it:\n```\n```bash\nnpm test\n```\n```\nThat is all.\n```";
        expect(commands(await ask([gaveUp, "```bash\nls\n```"], stream))).toEqual(["ls"]);
        // An answer whose examples are blocks with a language name is no document without the reply tool: it is read whole.
        const nested = "```reply\n# Setup\n\nThe script has been updated to count words. Install it:\n```bash\nnpm install\n```\nThen run it:\n```bash\nnpm test\n```\nThat is all.\n```";
        expect(commands(await ask([nested, "```bash\nls\n```"], stream))).toEqual(["ls"]);
      });

      it("keeps the calls ahead of the one in question when the model answers with a call (M365_ALLOW_MULTI_TOOL)", async () => {
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
        // The second call reads two ways, and the first one reads one way. The question says that nothing ran.
        const reply = "```bash\nls\n```\n\n```reply\nAnd then:\n```\n```bash\npwd\n```\n```\ndone\n```";
        expect(commands(await ask([reply, "```bash\npwd\n```"], stream))).toEqual(["ls", "pwd"]);
        expect(commands(await ask([reply, "```bash\nls\n```\n\n```bash\npwd\n```"], stream))).toEqual(["ls", "pwd"]);
        expect(commands(await ask([reply, "That block was an example."], stream))).toEqual(["ls"]);
        // A result that the model wrote in a block after its first call ends what is passed on, as it does without
        // the reply tool: the call after it stays out.
        const wrote = "```bash\nls\n```\n\n```reply\n<tool_response tool=\"bash\">\nfile1\n</tool_response>\nNow the directory.\n```\n\n```bash\npwd\n```";
        expect(commands(await ask([wrote], stream))).toEqual(["ls"]);
      });

      it("passes on the fresh conversation's reply when the question's turn was re-sent there", async () => {
        const sample = "```reply\nHere is how it looks:\n```\n```bash\necho example\n```\n```\nNow the real one.\n```\n\n```bash\nls\n```";
        const disengaged = { fullText: "", messageType: "Disengaged" };
        // The fresh conversation doesn't hold the first reply: a call of it would get its result there.
        let msg = await ask([sample, disengaged, "Third reply, in prose."], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe("Third reply, in prose.");
        msg = await ask([sample, disengaged, "I'll print the directory.\n\n```bash\npwd\n```"], stream);
        expect(commands(msg)).toEqual(["pwd"]);
        expect(msg.content).toBe("I'll print the directory.");
        // In the conversation that holds it, an answer without a call leaves the first reply's call.
        msg = await ask([sample, "That block was an example."], stream);
        expect(commands(msg)).toEqual(["ls"]);
        expect(msg.content).toBe("Here is how it looks:\n```\n```bash\necho example\n```\n```\nNow the real one.");
      });
    });

    describe(`a call that the count alone has, a tilde block and a result that the model wrote (hyp §69 F192, F194), stream=${stream}`, () => {
      const commands = (message: any): string[] => (message.tool_calls ?? []).map((call: any) => JSON.parse(call.function.arguments).command);
      const QUESTION = "it could be a call, or a part of the text in your ```reply block";
      const declined = "That block was an example in my answer. I did not mean to run it.";

      beforeEach(() => vi.stubEnv("M365_INJECT_REPLY_TOOL", "1"));

      it("doesn't run an example from a tilde block that follows a reply block", async () => {
        // The tilde block holds two bare backtick fences and then a tool block. Counted as the reply block's own, the
        // two fences end that block inside the tilde block, and the tool block after them is a call.
        const guide = "~~~\nInstall:\n\n```\nnpm install\n```\n\nRemove the old build:\n\n```bash\nrm -rf dist\n```\n~~~";
        for (const off of ["", "1"]) {
          vi.stubEnv("M365_NO_FENCE_RETRY", off);
          const msg = await ask(["```reply\nHere is the guide. Don't run anything yet.\n```\n\n" + guide], stream);
          expect(msg.tool_calls ?? []).toHaveLength(0);
          expect(msg.content).toBe("Here is the guide. Don't run anything yet.\n\n" + guide);
        }
        // A second block that is written with tildes holds its backtick samples too.
        const msg = await ask(["```reply\nThe command lists the files.\n```\n\n~~~reply\nSummary.\n```\nfirst sample\n```\nThen:\n\n```sh\nls /tmp/x\n```\nDone.\n~~~"], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe("The command lists the files.\n\nSummary.\n```\nfirst sample\n```\nThen:\n\n```sh\nls /tmp/x\n```\nDone.");
      });

      it("reads a tilde block that never closed as without the reply tool: it asks, and passes no call of the count's on", async () => {
        // The tilde block opens on the line after the reply block's fence and has no closing fence, so its backtick
        // fences are counted, and the count has `rm -rf dist` as a call after the block. No reading of the fence
        // scanner has that call: it asks about the tool block.
        const guide = "~~~\nInstall:\n\n```\nnpm install\n```\n\n```bash\nrm -rf dist\n```";
        const open = "```reply\nHere is the guide.\n```\n" + guide;
        let msg = await ask([open, declined], stream);
        expect(scripted.texts.at(-1)).toContain("it was inside a ~~~ block that was never closed");
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(open);
        msg = await ask([open, "```bash\nls\n```"], stream);
        expect(commands(msg)).toEqual(["ls"]);
        vi.stubEnv("M365_NO_FENCE_RETRY", "1");
        msg = await ask([open], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(open);
        // With a blank line after the reply block's fence the block ends at that fence, and the count has no
        // call: the same question, and the answer goes out with the block's text in the block's place.
        vi.stubEnv("M365_NO_FENCE_RETRY", "");
        const spaced = "```reply\nHere is the guide.\n```\n\n" + guide;
        msg = await ask([spaced, declined], stream);
        expect(scripted.texts.at(-1)).toContain("it was inside a ~~~ block that was never closed");
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe("Here is the guide.\n\n" + guide);
      });

      it("ends a block at its fence when a blank line follows: the text after it stands beside the block", async () => {
        // `claude-sonnet`, Dec 13: one paragraph in the block, then a sentence, a sample between bare fences,
        // a sentence and the call. Counted to its last bare fence, the block would end at the sample's closing
        // fence, and the text beside the call would be the sample's lines and the last sentence.
        const sample = "```\na3f9c12 Fix typo in README\n8e21b04 Add word frequency feature\n```";
        const said = "`git log --oneline -5` prints the five most recent commits.";
        const live = "```reply\n" + said + "\n```\n\nHere's what the output looks like:\n\n" + sample + "\n\nNow let me run it in your project:\n\n```bash\ngit log --oneline -5\n```";
        for (const off of ["", "1"]) {
          vi.stubEnv("M365_NO_FENCE_RETRY", off);
          const msg = await ask([live], stream);
          expect(commands(msg)).toEqual(["git log --oneline -5"]);
          expect(msg.content).toBe(said + "\n\nHere's what the output looks like:\n\n" + sample + "\n\nNow let me run it in your project:");
        }
        vi.stubEnv("M365_NO_FENCE_RETRY", "");
        // The same answer without a call: the sample keeps its two fences.
        const answer = "```reply\n" + said + "\n```\n\nHere's what the output looks like:\n\n" + sample + "\n\nThe first column is the commit's hash.";
        let msg = await ask([answer], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(said + "\n\nHere's what the output looks like:\n\n" + sample + "\n\nThe first column is the commit's hash.");
        // A call whose opener follows prose on its line, after the block and a blank line: one turn.
        msg = await ask(["```reply\nI'll list the files.\n```\n\nRunning it: ```bash\nls\n```"], stream);
        expect(commands(msg)).toEqual(["ls"]);
        expect(msg.content).toBe("I'll list the files.\n\nRunning it:");
        // Without the blank line the count takes that line and the call's closing fence into the block, and the proxy asks.
        msg = await ask(["```reply\nI'll list the files.\n```\nRunning it: ```bash\nls\n```", "```bash\nls\n```"], stream);
        expect(scripted.texts.at(-1)).toContain(QUESTION);
        expect(commands(msg)).toEqual(["ls"]);
        expect(msg.content).toBe("I'll list the files.\nRunning it:");
      });

      it("asks about the call after a block with words on its opening line when a sample follows that call", async () => {
        // A sentence, the first call on the line after the block, a sample and a second call. The count takes the
        // first call and the sample into the block. As written, the scanner reads the opening line as prose and has
        // no call. With the words on their own line it has the first call: passed on unasked, the second command
        // would run without the first.
        const write = "cat > app.conf <<'EOF'\nport=8080\nEOF";
        const reply = "```reply I'll write the config and then check it.\n```\n```bash\n" + write + "\n```\n```\n(no output expected)\n```\n\n```bash\ncat app.conf\n```";
        let msg = await ask([reply, "```bash\n" + write + "\n```"], stream);
        expect(scripted.texts.at(-1)).toContain(QUESTION);
        expect(commands(msg)).toEqual([write]);
        expect(msg.content).toBe("I'll write the config and then check it.");
        // The model declines: the reading without the reply tool passes on no call of this reply, so none is run.
        msg = await ask([reply, declined], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe("I'll write the config and then check it.\n```\n```bash\n" + write + "\n```\n```\n(no output expected)\n\n```bash\ncat app.conf\n```");
        // Where the proxy can't ask, the reply goes out as a request without the option gets it.
        vi.stubEnv("M365_NO_FENCE_RETRY", "1");
        msg = await ask([reply], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(reply);
      });

      it("passes on the call after a block with words on its opening line in one turn when the scanner has it too", async () => {
        const msg = await ask(["```reply I'll run it now.\n```\n```bash\necho first\n```\n<tool_response>\n```\nout\n```\n</tool_response>\n\n```bash\necho second\n```"], stream);
        expect(commands(msg)).toEqual(["echo first"]);
        expect(msg.content).toBe("I'll run it now.");
      });

      it("passes on no call from the lines of a block that never closed, unless the reading without the reply tool has it", async () => {
        // The count skips the result element with its one fence, so the block never closed. The scanner ends the
        // block at that fence and reads the tool block after it as a call. Without the reply tool the opening line
        // is prose and the fence opens a block that holds the tool block: the proxy asks about it, there and here.
        const said = "```reply Here is what a cut result looks like, and the command that printed it:\n";
        const cut = said + "<tool_response tool=\"bash\">\n```\n</tool_response>\n```bash\nrm -rf dist\n```\nDon't run it yet.";
        let msg = await ask([cut, declined], stream);
        expect(scripted.texts.at(-1)).toContain("it was inside a ``` block that was never closed");
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(cut);
        // The bare fence after a longer opener that never closed ends the block for the scanner too. Without the
        // reply tool that reply is text, and no question follows it.
        const longer = said + "````markdown\n# Title\n```\n```bash\nrm -rf dist\n```\nDon't run it yet.";
        msg = await ask([longer], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(longer);
        // A block without words on its opening line: the second example has the first one's command, which the
        // reading without the reply tool has in its document, and that reading passes on no call.
        const twice = "```reply\n```\n```bash\nnpm run build\n```\n```\nHere is the layout, and the command that printed it:\n````markdown\n# Title\n```\n```bash\nnpm run build\n```\n```\n";
        msg = await ask([twice], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        // Where the proxy can't ask, the first reply is text as well.
        vi.stubEnv("M365_NO_FENCE_RETRY", "1");
        msg = await ask([cut], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(cut);
        vi.stubEnv("M365_NO_FENCE_RETRY", "");
        // A call ahead of such a block is not from its lines: the call after a block that closed goes out, as
        // it does when nothing follows it.
        msg = await ask(["```reply I'll check the file first.\n```\n```bash\ncat a.txt\n```\n```reply Then I'll report back\nwhat it holds."], stream);
        expect(commands(msg)).toEqual(["cat a.txt"]);
        expect(msg.content).toBe("I'll check the file first.");
        // A closer glued to a line ends a block that never closed for both readings: the call goes out.
        msg = await ask(["```reply Listing the files now\nin this directory.```\n```bash\nls\n```"], stream);
        expect(commands(msg)).toEqual(["ls"]);
        expect(msg.content).toBe("Listing the files now\nin this directory.");
        // With M365_ALLOW_MULTI_TOOL the call ahead of the block goes out alone, as without the reply tool.
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
        msg = await ask(["```bash\nls\n```\n" + longer], stream);
        expect(commands(msg)).toEqual(["ls"]);
      });

      it("with M365_ALLOW_MULTI_TOOL, passes on a later call of its own only when a reading of the scanner has it", async () => {
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
        // The count ends the block at the fence of the example that opens after prose on its line, and has the
        // tool block after it as a second call. The reading without the reply tool has the first call alone.
        const example = "```bash\nwc -l README.md\n```\n```reply\nHere is how the command works.\n~~~\n```\n~~~\nLine 1:  ```bash\nnpm run build\n```\nThe second form is shorter.\n```bash\nrm -rf dist\n```";
        let msg = await ask([example], stream);
        expect(commands(msg)).toEqual(["wc -l README.md"]);
        // After a block with words on its opening line, that reading has no call, and the reading with those words
        // on their own line has both calls: both go out.
        msg = await ask(["```bash\ngit status\n```\n\n```reply That should fix it.\nLet me check the directory too.\n```\n\n```bash\npwd\n```"], stream);
        expect(commands(msg)).toEqual(["git status", "pwd"]);
      });

      it("reads a reply with more than 64 reply blocks as it is written", async () => {
        const blocks = (n: number) => Array.from({ length: n }, (_, i) => "```reply\nPart " + i + ".\n```").join("\n\n");
        let msg = await ask([blocks(64)], stream);
        expect(msg.content).toBe(Array.from({ length: 64 }, (_, i) => "Part " + i + ".").join("\n\n"));
        msg = await ask([blocks(65)], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(blocks(65));
        // A call after them is read as without the reply tool: a block of code and then the call.
        msg = await ask([blocks(65) + "\n\n```bash\nls\n```"], stream);
        expect(commands(msg)).toEqual(["ls"]);
      });

      it("ends a block at its own fence when the result that the model wrote after its call holds a fenced block", async () => {
        // The block holds a code block, so the rule for a sentence and a call doesn't end it, and the two fences in
        // the result would move its counted end past the call: asked about, where a request without the option
        // gets the call in one turn.
        const result = "<tool_response>\n# Title\n\n```\nnpm install\n```\n</tool_response>";
        const session = "```reply\nI'll read the README. Its sections:\n```text\nintro, setup\n```\n```\n\n```bash\ncat README.md\n```\n" + result
          + "\n\n```reply\nNow the tests.\n```\n\n```bash\nnpm test\n```\n<tool_response>\nok\n</tool_response>";
        let msg = await ask([session], stream);
        expect(commands(msg)).toEqual(["cat README.md"]);
        expect(msg.content).toBe("I'll read the README. Its sections:\n```text\nintro, setup\n```");
        // The same with the call on the line after the block.
        msg = await ask(["```reply\nI'll read the README.\n```\n```bash\ncat README.md\n```\n" + result + "\n\n```bash\nnpm test\n```"], stream);
        expect(commands(msg)).toEqual(["cat README.md"]);
        expect(msg.content).toBe("I'll read the README.");
        // An answer that quotes such a result in its block is still one answer.
        const quoting = "A result can hold a fenced block:\n" + result + "\nThat is all.";
        msg = await ask(["```reply\n" + quoting + "\n```"], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(quoting);
        // An opening tag in one block and a closing tag in a later one are no element. Skipped as one, they take
        // the first block's fence and the call between the blocks with them, and the proxy asks about that call.
        const tags = "```reply\nA result starts with this line:\n<tool_response tool=\"bash\">\nI'll show one now.\n```\n\n```bash\ncat a.txt\n```\n\n```reply\nIt ends with </tool_response> on its own line.\n```";
        msg = await ask([tags], stream);
        expect(commands(msg)).toEqual(["cat a.txt"]);
        expect(msg.content).toBe("A result starts with this line:\n<tool_response tool=\"bash\">\nI'll show one now.");
      });

      it("passes on no call when the model declines and another tool block stands ahead of the reply's call", async () => {
        // An example in the answer's sample, then two calls with a sample of output between them. The count takes
        // the first call into the block, and the proxy asks about the example. The first call reads two ways too:
        // after an answer without a call, the second command would run without the first.
        const reply = "```reply\nHere's how the syntax works:\n\n```\n```bash\necho example\n```\n```\n\nNow I'll run the real commands.\n```\n\n"
          + "```bash\necho first\n```\n\n```\nexpected output\n```\n\n```bash\necho second\n```";
        let msg = await ask([reply, declined], stream);
        expect(scripted.texts.at(-1)).toContain(QUESTION);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content.startsWith("Here's how the syntax works:")).toBe(true);
        expect(msg.content.endsWith("```bash\necho second\n```")).toBe(true);
        expect(msg.content).not.toContain("```reply");
        // The model sends the call that it meant.
        msg = await ask([reply, "```bash\necho first\n```"], stream);
        expect(commands(msg)).toEqual(["echo first"]);
        // Without the sample of output both readings have the first call after the example: it is passed on.
        msg = await ask([reply.replace("```\nexpected output\n```\n\n", ""), declined], stream);
        expect(commands(msg)).toEqual(["echo first"]);
      });

      it("keeps the first reply's order when the answer sends an earlier call again (M365_ALLOW_MULTI_TOOL)", async () => {
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
        const reply = "```reply\nTwo steps.\n```\n\n```bash\nmkdir -p build\n```\n\n```bash\ncp a.txt build/\n```\n```reply\nYou could also list it:\n```\n```bash\nls build\n```\n```\n```";
        expect(commands(await ask([reply, "```bash\nmkdir -p build\n```"], stream))).toEqual(["mkdir -p build", "cp a.txt build/"]);
        expect(commands(await ask([reply, "```bash\ncp a.txt build/\n```\n\n```bash\nls build\n```"], stream))).toEqual(["mkdir -p build", "cp a.txt build/", "ls build"]);
      });

      it("sends the text ahead of the block that was asked about beside the call that the model sends again", async () => {
        const edit: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [
          { type: "function", function: { name: "str_replace", parameters: { type: "object", properties: { path: { type: "string" }, old_str: { type: "string" }, new_str: { type: "string" } } } } },
          { type: "function", function: { name: "read_file", parameters: { type: "object", properties: { path: { type: "string" } } } } },
        ];
        // The edit has no markers, and a later block holds an example that parses. Looked for in the reply with its
        // blocks replaced by their text, the first tool block is that example, and the text ahead of it follows the edit.
        const first = "```reply\nI'll edit the file.\n```\n\n```str_replace\npath: a.ts\nold line\nnew line\n```\n\n```reply\nThen you can verify with:\n```read_file\npath: a.ts\n```\n```";
        const again = "```str_replace\npath: a.ts\n<<<<<<< SEARCH\nold line\n=======\nnew line\n>>>>>>> REPLACE\n```";
        const msg = await ask([first, again], stream, edit);
        expect(scripted.texts.at(-1)).toContain("its SEARCH/REPLACE markers are missing");
        expect(msg.tool_calls[0].function.name).toBe("str_replace");
        expect(msg.content).toBe("I'll edit the file.");
      });

      it("sends the answer's text ahead of a block beside the call when the answer was in the JSON form", async () => {
        // The reply as written is one JSON object, which would go out whole as the text beside the call.
        const first = JSON.stringify({ tool: "reply", arguments: { text: "Run:\n```bash\nls" } });
        for (const option of ["1", ""]) {
          vi.stubEnv("M365_INJECT_REPLY_TOOL", option);
          const msg = await ask([first, "```bash\nls\n```"], stream);
          expect(scripted.texts.at(-1)).toContain("its closing ``` never came on a line of its own");
          expect(commands(msg)).toEqual(["ls"]);
          expect(msg.content).toBe("Run:");
        }
      });
    });

    it(`doesn't count a reply block as a call in the document guard, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      const block = "```reply\nI'll list the files first.\n```\n";
      const prose = "I looked at the repository layout that you described and at the way the build is wired together, and before I change "
        + "anything I want to be sure which files are present, because the instructions mention a lint step and a test step that may or "
        + "may not exist in this checkout, and the answer decides what I do next in this session.";
      // One call is an action, whatever is ahead of it: 328 characters of prose, or a heading.
      let msg = await ask([prose + "\n\n" + block + "```bash\nls -la\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("ls -la");
      expect(msg.content).toBe(prose + "\n\nI'll list the files first.");
      msg = await ask(["## Plan\n\nCheck the files.\n\n" + block + "```bash\nls -la\n```"], stream);
      expect(command(msg)).toBe("ls -la");
      // Three calls after an example block are three calls, and not four.
      msg = await ask(["```python\nprint(1)\n```\n" + block + "```bash\nls\n```\n```bash\npwd\n```\n```bash\nwhoami\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("ls");
      // A reply that opens with a reply block and then calls is an action, as one that opens with the call is.
      msg = await ask([block + "```bash\nls\n```\n```bash\npwd\n```\n```bash\nwhoami\n```\n```bash\ndate\n```"], stream);
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("I'll list the files first.");
      // A document is still one, and goes out without the block's fence lines.
      msg = await ask([prose + "\n\n```reply\nTwo steps.\n```\n```bash\nls\n```\n```bash\npwd\n```"], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(prose + "\n\nTwo steps.\n```bash\nls\n```\n```bash\npwd\n```");
    });

    // The guard measures the reply's text with each block's text in the block's place.
    // Measured without it, each of these replies would be an action, and its first call would be passed on (hyp §69 F193).
    it(`takes a heading or a long text in a reply block, then two calls, for a document, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const two = "```bash\nls\n```\n\n```bash\ncat package.json\n```";
      const long = "I looked at the repository layout that you described and at the way the build is wired together, and before I change "
        + "anything I want to be sure which files are present, because the instructions mention a lint step and a test step that may or "
        + "may not exist in this checkout, and the answer decides what I do next in this session. I will start with the listing and then read the manifest.";
      for (const said of ["## Plan\n\nCheck the files.", long]) {
        vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
        const msg = await ask(["```reply\n" + said + "\n```\n\n" + two], stream);
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(said + "\n\n" + two);
        // The same reply written as prose, without the option: the same text, and no call.
        vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
        const prose = await ask([said + "\n\n" + two], stream);
        expect(prose.tool_calls ?? []).toHaveLength(0);
        expect(prose.content).toBe(msg.content);
      }
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // An example block ahead of the reply block, as in the notebook's row.
      const lead = await ask(["```python\nx = 1\n```\n\n```reply\n" + long + "\n```\n\n" + two], stream);
      expect(lead.tool_calls ?? []).toHaveLength(0);
      expect(lead.content).toBe("```python\nx = 1\n```\n\n" + long + "\n\n" + two);
      // A README in two blocks, with its two examples outside them: the first one is `npm install -g wordcount`.
      const head = "# wordcount\n\nCounts the words in a text file.\n\n## Install";
      const install = "```bash\nnpm install -g wordcount\n```";
      const usage = "```bash\nwordcount notes.txt\n```";
      const readme = await ask(["```reply\n" + head + "\n```\n\n" + install + "\n\n```reply\n## Usage\n```\n\n" + usage], stream);
      expect(readme.tool_calls ?? []).toHaveLength(0);
      expect(readme.content).toBe(head + "\n\n" + install + "\n\n## Usage\n\n" + usage);
      // Six requests, one upstream turn each: the proxy asked about none of the replies.
      expect(scripted.texts).toHaveLength(6);
    });

    it(`leaves a sentence in a reply block, then two calls, an action, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const two = "```bash\nls\n```\n\n```bash\ncat package.json\n```";
      const msg = await ask(["```reply\nI'll list the files and read the manifest.\n```\n\n" + two], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("I'll list the files and read the manifest.");
      // A heading in a block and one call: one call is an action, whatever is ahead of it.
      const one = await ask(["```reply\n## Plan\n\nCheck the files.\n```\n\n```bash\nls\n```"], stream);
      expect(one.tool_calls).toHaveLength(1);
      expect(one.content).toBe("## Plan\n\nCheck the files.");
    });

    it(`doesn't ask about an example inside a reply block that closed, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const own: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [...tools!, {
        type: "function",
        function: { name: "str_replace", description: "Replace text in a file", parameters: { type: "object", properties: { path: { type: "string" }, old_str: { type: "string" }, new_str: { type: "string" } } } },
      }];
      // The example has no SEARCH/REPLACE markers, so it can't be read as a call. It isn't one.
      const answer = "Use the tool like this:\n```str_replace\npath: a.txt\n```\nThat is all.";
      expect((await ask(["```reply\n" + answer + "\n```"], stream, own)).content).toBe(answer);
      expect(scripted.texts).toHaveLength(1);
    });

    it(`asks again for a call that never closed after a reply block that holds an example, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // The example parses. Read with the block's text, the check would stop at it and never reach the call after the block.
      const first = "```reply\nI'll write the file. It will hold what this prints:\n```bash\nls\n```\n```\n```bash\ncat > a.txt <<'EOF'\nhello";
      const msg = await ask([first, "```bash\ncat > a.txt <<'EOF'\nhello\nEOF\n```"], stream);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("couldn't be read as a tool call");
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("cat > a.txt <<'EOF'\nhello\nEOF");
      expect(msg.content).toBe("I'll write the file. It will hold what this prints:\n```bash\nls\n```");
    });

    // A tool block inside a block that never closed reads two ways: an example in the answer, or a
    // call whose opening line was meant to close the block. Without the reply tool the proxy asks
    // about it, and so it does with the tool: read as the answer without asking, a call that the
    // model meant would not be passed on (hyp §69 F194).
    it(`asks about a tool block in a reply block that never closed, as without the reply tool, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const reply = "```reply\nI'll list the files.\n```bash\nls -la\n```";
      // The model sends the call again: it is passed on, with the first reply's sentence beside it.
      let msg = await ask([reply, "```bash\nls -la\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("couldn't be read as a tool call — it was inside a ```reply block that was never closed");
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls -la");
      expect(msg.content).toBe("I'll list the files.");
      // The model answers that it was an example: the client gets the first reply, read as the answer.
      msg = await ask([reply, "```reply\nThat block was an example in my answer.\n```"], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe("I'll list the files.\n```bash\nls -la\n```");
      // With the re-ask off nothing is asked, and the reply is text, as without the reply tool.
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      msg = await ask([reply], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe("I'll list the files.\n```bash\nls -la\n```");
    });

    it(`forces a call after a completion claimed in a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      vi.stubEnv("M365_NO_CONFAB_RETRY", "");
      const msg = await ask(["```reply\nI've updated the README with the new section.\n```", "```bash\ncat >> README.md <<'EOF'\nnew\nEOF\n```"], stream);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("You have NOT actually done that");
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("cat >> README.md <<'EOF'\nnew\nEOF");
    });

    it(`passes on M365's file markup in a reply block as the file's name, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect((await ask(["```reply\nThe report is in <File>notlar.docx</File>.\n```"], stream)).content).toBe("The report is in notlar.docx.");
    });

    // A tool block inside a reply block that closed is an example in the model's answer, whichever
    // fences come before it in the block: the calls are read outside the block (hyp §69 F193).
    // The sample's bare fence ends the ```reply block for the fence scanner, so without the reply tool
    // the example in the sample is a call, and is passed on. The count reads it as part of the answer.
    // The two readings differ, so the model is asked, and its answer decides (hyp §69 F194).
    it(`asks about the example in an answer's sample, and passes on the answer when the model sends no call, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // `claude-sonnet`, Dec 2 2026, asked for the Markdown source of a code block ("Don't run anything"):
      // the sample is between two bare fences, and the scanner ends the reply block at the first of them.
      const sonnet = "To write a fenced code block in Markdown, wrap your code with triple backticks:\n\n```\n```bash\necho \"Hello, world!\"\n```\n```\n\nThat's the raw Markdown source you'd type.";
      // A README in a ```markdown sample: a block that opens with a bare fence, then a tool block.
      const readme = "A README:\n```markdown\n# T\n```\nout\n```\n\n## Test\n\n```bash\nnpm test\n```\n```\nDone.";
      // `claude-opus-4.8`, the same day, in short: bare fences of four backticks, and a second sample with a tilde block.
      const fences = "The fence has to be longer than any run of backticks inside it, which is why the outer one has four here. Most renderers "
        + "also accept tildes, and a block that opens with tildes closes with tildes, so the two kinds can hold each other without any escaping at all.";
      const opus = (between: string) => "You wrap your content between two lines of triple backticks:\n\n````\n```bash\necho \"Hello, world!\"\n```\n````\n\n"
        + between + "A tilde fence works the same way:\n\n````\n~~~bash\necho \"Hello, world!\"\n~~~\n````\n\nWant more examples?";
      const no = "```reply\nNo: that block is part of the source that I showed.\n```";
      for (const answer of [sonnet, readme, opus("")]) {
        const msg = await ask(["```reply\n" + answer + "\n```", no], stream);
        expect(scripted.texts.at(-1)).toContain("had a ```bash block that couldn't be read as a tool call — it could be a call, or a part of the text in your ```reply block");
        expect(msg.tool_calls ?? []).toHaveLength(0);
        expect(msg.content).toBe(answer);
      }
      // With 300 characters of text, the reply is a document without the reply tool too: two tool blocks after a
      // code fence, which that reading returns as text (`claude-opus-4.8`'s whole reply, hyp §69 F195). Both readings are text,
      // so nothing is asked.
      const long = opus(fences + "\n\n");
      const msg = await ask(["```reply\n" + long + "\n```"], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(long);
    });

    it(`passes on the block that the model sends again after it was asked about a sample's example, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const sonnet = "To write a fenced code block in Markdown, wrap your code with triple backticks:\n\n```\n```bash\necho \"Hello, world!\"\n```\n```\n\nThat's the raw Markdown source you'd type.";
      const msg = await ask(["```reply\n" + sonnet + "\n```", "```bash\necho \"Hello, world!\"\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe('echo "Hello, world!"');
      // The text beside the call is the first reply's, up to its first fence: the answer to the note talks to the proxy.
      expect(msg.content).toBe("To write a fenced code block in Markdown, wrap your code with triple backticks:");
    });

    it(`uses the prose before the edit missing its markers after an example (#198), stream=${stream}`, async () => {
      const edit = { type: "function" as const, function: { name: "str_replace", parameters: { type: "object", properties: { path: { type: "string" }, old_str: { type: "string" }, new_str: { type: "string" } } } } };
      const first = "Here is the file:\n```text\nold\n```\nI'll edit it.\n```str_replace\npath: a.ts\nold\nnew\n```";
      const again = "```str_replace\npath: a.ts\n<<<<<<< SEARCH\nold\n=======\nnew\n>>>>>>> REPLACE\n```";
      const msg = await ask([first, again], stream, [edit]);
      expect(msg.content).toBe("Here is the file:\n```text\nold\n```\nI'll edit it.");
      expect(msg.tool_calls[0].function.name).toBe("str_replace");
    });

    it(`asks about such an example when the answer's block never closed, and when the answer quotes a <tool_response>, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const no = "No: that block is part of the source that I showed.";
      // No closing fence: the two bare fences are the sample's, and the scanner ends the block at the first.
      const open = "You write:\n\n```\n```bash\necho hi\n```\n```\n\nThat is the source.";
      let msg = await ask(["```reply\n" + open, no], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(open);
      // The tag is no stop sequence for the answer: outside the block, the text before it has no call. Without
      // the reply tool the reply ends at the tag, after the example as a call, and that reading is the one asked about.
      const quoted = "You write:\n\n```\n```bash\nls\n```\n```\n\nand the result comes back as <tool_response tool=\"bash\">file.txt</tool_response>.";
      msg = await ask(["```reply\n" + quoted + "\n```", no], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(quoted);
    });

    it(`asks about a call in the JSON form that an answer quotes, and doesn't run it unasked, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // Without the reply tool the object is a call, anywhere in a reply's text, and `ls` runs.
      const answer = 'The old format was {"tool": "bash", "arguments": {"command": "ls"}} and it was removed.';
      let msg = await ask(["```reply\n" + answer + "\n```", "```reply\nNo, I quoted the old format.\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("had a `bash` call written as JSON that couldn't be read as a tool call — it could be a call, or a part of the text in your ```reply block");
      expect(scripted.texts.at(-1)).toContain("send it as one block: ```bash on its own line");
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(answer);
      // With the re-ask off it can't be asked about, and the reply is read as without the reply tool.
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      msg = await ask(["```reply\n" + answer + "\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
    });

    it(`keeps the words on a reply block's opening line, and the call after the block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect((await ask(["```reply HTTP 404 means Not Found.\nThe server found nothing at that URL.\n```"], stream)).content)
        .toBe("HTTP 404 means Not Found.\nThe server found nothing at that URL.");
      expect((await ask(["```reply Yes.\nSecond line."], stream)).content).toBe("Yes.\nSecond line.");
      // For the scanner that opening line is prose, so the block's closing fence opened a block that held the call.
      const msg = await ask(["```reply I'll list the files for you.\n```\n```bash\nls\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("I'll list the files for you.");
      expect(scripted.texts).toHaveLength(3);
      // A block that never closed holds the tool block for the count. For the scanner that opening line is
      // prose and the tool block a call, which is passed on without the reply tool. So the model is asked.
      const open = "```reply I'll list the files for you.\n```bash\nls -la\n```";
      let msg2 = await ask([open, "```bash\nls -la\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(msg2.tool_calls).toHaveLength(1);
      expect(msg2.content).toBe("I'll list the files for you.");
      msg2 = await ask([open, "It was an example."], stream);
      expect(msg2.tool_calls ?? []).toHaveLength(0);
      expect(msg2.content).toBe("I'll list the files for you.\n```bash\nls -la\n```");
    });

    it(`passes on the call after a sentence in a reply block when text between bare fences follows it, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // The form of every live reply with a call after a reply block: no fence in the block, then a blank line.
      const tail = "```bash\nls\n```\nOutput:\n```\nfile1\nfile2\n```";
      const msg = await ask(["```reply\nI'll list the files.\n```\n\n" + tail], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
      // Without the blank line the reply has the fence lines of one answer whose sample holds the
      // block. It reads two ways, so the model is asked, and the call that it sends is passed on
      // with the first reply's sentence (hyp §69 F194).
      const tight = "```reply\nI'll list the files.\n```\n" + tail;
      let one = await ask([tight, "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(one.tool_calls).toHaveLength(1);
      expect(JSON.parse(one.tool_calls[0].function.arguments).command).toBe("ls");
      expect(one.content).toBe("I'll list the files.");
      // An answer without a call leaves the first reply as the count read it: one answer.
      one = await ask([tight, "The block shows what the listing prints."], stream);
      expect(one.tool_calls ?? []).toHaveLength(0);
      expect(one.content).toBe("I'll list the files.\n```\n```bash\nls\n```\nOutput:\n```\nfile1\nfile2");
    });

    it(`reads a reply that reads two ways as without the reply tool when it can't ask, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      const tight = "```reply\nI'll list the files.\n```\n```bash\nls\n```\n\n```\nREADME.md\npackage.json\n```";
      // With the re-ask off, the call that the reading without the reply tool passes on.
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      let msg = await ask([tight], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
      vi.stubEnv("M365_NO_FENCE_RETRY", "");
      // The answer to the re-ask is not asked about again: when it reads two ways too, its call is passed on.
      msg = await ask([tight, tight.replace("ls\n", "ls -la\n")], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("ls -la");
      // The same with the reply_tool framing variant in place of the option.
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
      vi.stubEnv("M365_FRAMING_VARIANT", "reply_tool");
      msg = await ask([tight, "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(command(msg)).toBe("ls");
      // With the option off the block is a block of another language: one turn, and the call.
      vi.stubEnv("M365_FRAMING_VARIANT", "baseline");
      msg = await ask([tight], stream);
      expect(command(msg)).toBe("ls");
    });

    it(`asks when the count takes the first of two calls for part of a reply block, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      // The reading without the reply tool passes on `ls`. For the count `ls` and the sample are in the block, and
      // `pwd` is the reply's call.
      const reply = "```reply\nI'll list the files, then print the directory.\n```\n```bash\nls\n```\n\n```\nREADME.md\n```\n\n```bash\npwd\n```";
      let msg = await ask([reply, "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("ls");
      // An answer without a call: the first reply is passed on as the count read it, with the call outside its block.
      msg = await ask([reply, "The first block shows the command, and the second what it prints."], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("pwd");
    });

    it(`asks about the first of two calls that the count takes into a reply block for an off value of M365_NO_FENCE_RETRY, and not for an on value (#197), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      const reply = "```reply\nI'll list the files, then print the directory.\n```\n```bash\nls\n```\n\n```\nREADME.md\n```\n\n```bash\npwd\n```";
      // The question is on: after an answer without a call, the call that the count has outside its block is passed on.
      for (const value of ["0", "false", "off", "no"]) {
        vi.stubEnv("M365_NO_FENCE_RETRY", value);
        const msg = await ask([reply, "The first block shows the command, and the second what it prints."], stream);
        expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
        expect(command(msg)).toBe("pwd");
      }
      // The question is off: the reply is read as without the reply tool, which passes on `ls`, in one turn.
      for (const value of ["true", "on", "yes"]) {
        vi.stubEnv("M365_NO_FENCE_RETRY", value);
        const msg = await ask([reply], stream);
        expect(msg.tool_calls).toHaveLength(1);
        expect(command(msg)).toBe("ls");
      }
    });

    it(`asks about a later call that the count takes into a block only when every call is passed on, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const commands = (msg: any) => msg.tool_calls.map((call: any) => JSON.parse(call.function.arguments).command);
      const reply = "```bash\nls\n```\n```reply\nThen the directory.\n```\n```bash\npwd\n```\n\n```\n/home/dev\n```";
      // One call per turn: both readings pass on `ls`, so nothing is asked.
      expect(commands(await ask([reply], stream))).toEqual(["ls"]);
      // With M365_ALLOW_MULTI_TOOL=1 the reading without the reply tool passes on both, and the count has `pwd` in the block.
      vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
      expect(commands(await ask([reply, "```bash\nls\n```\n\n```bash\npwd\n```"], stream))).toEqual(["ls", "pwd"]);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
    });

    it(`asks about a later call that the count takes into a block for an on value of M365_ALLOW_MULTI_TOOL, and not for an off value (#197), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const commands = (msg: any) => msg.tool_calls.map((call: any) => JSON.parse(call.function.arguments).command);
      const reply = "```bash\nls\n```\n```reply\nThen the directory.\n```\n```bash\npwd\n```\n\n```\n/home/dev\n```";
      for (const value of ["0", "false", "off", "no"]) {
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", value);
        expect(commands(await ask([reply], stream))).toEqual(["ls"]);
      }
      for (const value of ["true", "on", "yes"]) {
        vi.stubEnv("M365_ALLOW_MULTI_TOOL", value);
        expect(commands(await ask([reply, "```bash\nls\n```\n\n```bash\npwd\n```"], stream))).toEqual(["ls", "pwd"]);
        expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      }
    });

    it(`asks when the count takes the reply's first tool block into a block and the reply is a document without the reply tool (hyp §69 F194), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      // The reply of the test above with a heading in its block. Without the reply tool a heading and two calls are a
      // document, which goes out as text. For the count `ls` and the sample are in the block, and `pwd` is the reply's one call, an
      // action: passed on unasked, `pwd` would run and `ls`, which the model wrote ahead of it, would not.
      const reply = "```reply\n## Plan\nI'll list the files, then print the directory.\n```\n```bash\nls\n```\n\n```\nREADME.md\n```\n\n```bash\npwd\n```";
      let msg = await ask([reply, "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("a ```bash block that couldn't be read as a tool call — it could be a call, or a part of the text in your ```reply block");
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("## Plan\nI'll list the files, then print the directory.");
      // An answer without a call: without the reply tool the reply is a document, of which nothing is run, so the
      // call that the count has outside its block is not passed on either.
      msg = await ask([reply, "The first block shows the command, and the second what it prints."], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe("## Plan\nI'll list the files, then print the directory.\n```\n```bash\nls\n```\n\n```\nREADME.md\n\n```bash\npwd\n```");
      // Where it can't ask, the reply is read as without the reply tool: a document, which goes out as the model wrote it.
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      msg = await ask([reply], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(reply);
      vi.stubEnv("M365_NO_FENCE_RETRY", "");
      // A call whose body holds a fenced block, after a block that holds one: a heredoc that writes a Markdown
      // file. For the count the call is in the block. Passed on unasked, `npm test` would run without the change.
      const write = "```bash\ncat >> README.md <<'EOF'\n## Usage\n\n```\nwordcount notes.txt\n```\nEOF\n```";
      const written = "```reply\nI'll add a usage section to the README and run the tests. It shows the command:\n```text\nwordcount notes.txt\n```\n## Next\nThen the tests.\n```\n\n" + write + "\n\n```bash\nnpm test\n```";
      msg = await ask([written, "```bash\necho '## Usage' >> README.md\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(command(msg)).toBe("echo '## Usage' >> README.md");
      // The count's call ends in native markup, which the parser reads only where no tool block closed: the reading
      // without the reply tool has `ls` and the heredoc, and no `pwd` to compare. The places in the reply decide:
      // `ls` starts ahead of `pwd`.
      const rest = "First the listing:\n\n```bash\nls\n```\n\n"
        + "```bash\ncat > README.md <<'EOF'\n# Title\n\n```\nnpm test\n```\nEOF\n```\n\n```bash\npwd\n</invoke>";
      const native = "```reply\n## Plan\nList the files, write the README, print the directory.\n```\n" + rest;
      msg = await ask([native, "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("## Plan\nList the files, write the README, print the directory.\nFirst the listing:");
      // With a blank line after the block's fence the block ends there, and the count has the calls that the
      // reading without the reply tool has. A heading and three calls are a document, as for the same reply
      // written as prose: it goes out as text, in one turn.
      const plan = "## Plan\nList the files, write the README, print the directory.";
      msg = await ask(["```reply\n" + plan + "\n```\n\n" + rest], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(plan + "\n\n" + rest);
    });

    it(`returns a guide as text when the reading without the reply tool is a document with more tool blocks than the count has (hyp §69 F193, F194), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const commands = (msg: any): string[] => (msg.tool_calls ?? []).map((call: any) => JSON.parse(call.function.arguments).command);
      // A README in two blocks, an example after each, and a sample of output between bare fences at the end. The
      // count takes the second example and the sample into the second block, so its one call is the first
      // example: an action for the guard, which never takes one call for a document. Without the reply tool the
      // reply is a document with both examples.
      const readme = "```reply\n# Guide\n\nInstall the dependencies:\n```\n```bash\nnpm install\n```\n```reply\nThen start it:\n```\n```bash\nnpm start\n```\n\nThe output is:\n```\nlistening on 3000\n```";
      let msg = await ask([readme], stream);
      expect(commands(msg)).toEqual([]);
      expect(msg.content).toBe("# Guide\n\nInstall the dependencies:\n```bash\nnpm install\n```\nThen start it:\n```\n```bash\nnpm start\n```\n\nThe output is:\n```\nlistening on 3000");
      // A sentence in place of the heading: the same reply written as prose is an action, and so is this one.
      msg = await ask([readme.replace("# Guide\n\nInstall the dependencies:", "I'll install the dependencies.")], stream);
      expect(commands(msg)).toEqual(["npm install"]);
      // A guide in a block with an example in a sample, and its last example after the block. The proxy asks
      // about the example in the sample. When the model answers without a call, nothing is run: without the reply
      // tool the reply is a document.
      const guide = "```reply\n# Cleanup guide\n\nLook at the build output first:\n```bash\nls dist\n```\nThe usual full cleanup, for reference:\n```\n```bash\nmake clean\n```\n```\n```\n\nTo remove only the build output:\n\n```bash\nrm -rf dist\n```";
      msg = await ask([guide, "No, I did not mean to run anything."], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(commands(msg)).toEqual([]);
      expect(msg.content).toBe("# Cleanup guide\n\nLook at the build output first:\n```bash\nls dist\n```\nThe usual full cleanup, for reference:\n```\n```bash\nmake clean\n```\n```\n\nTo remove only the build output:\n\n```bash\nrm -rf dist\n```");
      // When the model sends a call, that call is passed on.
      msg = await ask([guide, "```bash\nmake clean\n```"], stream);
      expect(commands(msg)).toEqual(["make clean"]);
    });

    it(`asks about a later tool block that the count takes into a block of a document when every call is passed on (hyp §69 F194), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const commands = (msg: any) => msg.tool_calls.map((call: any) => JSON.parse(call.function.arguments).command);
      const long = "This project is a small command-line tool that counts the words in a file and prints the total. It reads the file given as its first argument, splits the text on whitespace, and writes one number to standard output. The sections below describe how to install it, how to run it, and how to change its behaviour with options.";
      // A sentence in a block, `ls`, a long text in a second block, `pwd` with a sample of its output, `whoami`.
      // Without the reply tool the guard reads the blocks as code and their text as prose: a document. For the count `pwd` and the
      // sample are in the second block, and the sentence ahead of `ls` makes the reply an action.
      const reply = "```reply\nI'll list the files.\n```\n\n```bash\nls\n```\n```reply\n" + long + "\nNow the directory.\n```\n```bash\npwd\n```\n\n```\n/home/dev\n```\n\n```bash\nwhoami\n```";
      // One call per turn: both readings have `ls` first, and it is passed on unasked.
      expect(commands(await ask([reply], stream))).toEqual(["ls"]);
      // With M365_ALLOW_MULTI_TOOL=1 the count's calls are `ls` and `whoami`: unasked, `whoami` would run and `pwd` would not.
      vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
      expect(commands(await ask([reply, "```bash\npwd\n```"], stream))).toEqual(["ls", "pwd"]);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      // An answer without a call: a document without the reply tool, of which nothing is run.
      expect((await ask([reply, "It shows what the command prints."], stream)).tool_calls ?? []).toHaveLength(0);
      // Where it can't ask: a document, as without the reply tool.
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      const msg = await ask([reply], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(reply);
    });

    it(`keeps its own reading of a document whose block never closed where it can't ask (hyp §69 F194), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      // Two calls in the JSON form and a heading: a document in both readings. The reading without the reply tool
      // would ask about the tool block inside the block that never closed. That question is its own, and not one
      // about a tool block that the count left out: the document goes out with its blocks' text.
      const one = "{\"tool\":\"bash\",\"arguments\":{\"command\":\"echo one\"}}";
      const three = "{\"tool\":\"bash\",\"arguments\":{\"command\":\"echo three\"}}";
      const rest = one + "\n\n# Notes\n\n```bash\necho two\n```\n" + three;
      const msg = await ask(["```reply\nA sample:\n```js\nconst a = 1;\n```\n```\n\n```reply\n" + rest], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe("A sample:\n```js\nconst a = 1;\n```\n\n" + rest);
    });

    it(`reads a one-line fence beside a reply block as inline code, as beside prose (hyp §69 F194), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      // The proxy asks about a reply that is nothing but a one-line fence, and reads one beside other text as inline
      // code. Read without its block, this reply is nothing but the fence, and the proxy would ask: one more turn.
      let msg = await ask(["```reply\nThe command prints the working directory.\n```\n\n```bash pwd```"], stream);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe("The command prints the working directory.\n\n```bash pwd```");
      // The question would take the place of the forcing retry for a give-up in the block.
      vi.stubEnv("M365_NO_CONFAB_RETRY", "");
      msg = await ask(["```reply\nI can't access your files, so please paste them here.\n```\n\n```bash pwd```", "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).not.toContain("it was written on one line");
      expect(command(msg)).toBe("ls");
      vi.stubEnv("M365_NO_CONFAB_RETRY", "1");
      // A reply that is nothing but the fence is asked about, with the option on too.
      msg = await ask(["```bash pwd```", "```bash\npwd\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it was written on one line");
      expect(command(msg)).toBe("pwd");
    });

    it(`takes a reply for a document only when it reads as one without the reply tool too, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const two = "```bash\nls\n```\n\n```bash\ncat package.json\n```";
      // The heading is indented with its block. Measured with the block's text it is a heading, and the reply a
      // document. As the model wrote it the line is no heading, and without the reply tool the first call is passed on.
      const msg = await ask(["  ```reply\n  ## Plan\n  Check the files.\n  ```\n\n" + two], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("## Plan\nCheck the files.");
    });

    it(`asks again for an unreadable call after a reply block when a block between bare fences follows, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const own: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [...tools!, {
        type: "function",
        function: { name: "str_replace", description: "Replace text in a file", parameters: { type: "object", properties: { path: { type: "string" }, old_str: { type: "string" }, new_str: { type: "string" } } } },
      }];
      // Counted to its last bare fence, the reply would be one answer, and the edit without its markers would not be asked about.
      const first = "```reply\nI'll fix it.\n```\n\n```str_replace\npath: a.txt\n```\nSample:\n```\nfoo\n```";
      const msg = await ask([first, "```str_replace\npath: a.txt\n<<<<<<< SEARCH\na\n=======\nb\n>>>>>>> REPLACE\n```"], stream, own);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("couldn't be read as a tool call — its SEARCH/REPLACE markers are missing");
      expect(msg.tool_calls[0].function.name).toBe("str_replace");
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ path: "a.txt", old_str: "a", new_str: "b" });
      expect(msg.content).toBe("I'll fix it.");
    });

    it(`reads the first reply's reply blocks once for the text beside a call that a re-ask returned, stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // Unwrapping a second time would strip the tilde fences from the example.
      const first = "```reply\nI'll write it. A tilde block looks like this:\n~~~reply\n<text>\n~~~\nNow the file.\n```\n```bash\ncat > a.txt <<'EOF'\nhello";
      const msg = await ask([first, "```bash\ncat > a.txt <<'EOF'\nhello\nEOF\n```"], stream);
      expect(scripted.texts).toHaveLength(2);
      expect(msg.tool_calls).toHaveLength(1);
      expect(msg.content).toBe("I'll write it. A tilde block looks like this:\n~~~reply\n<text>\n~~~\nNow the file.");
    });

    it(`sends the text ahead of the call that was read when a reply block ahead of it holds an example (hyp §69 F193), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      // With the block replaced by its text, the example is a tool block of that text, ahead of the call: read there,
      // the text beside the call would be "The edit would look like this:". Without the reply tool the sentence between
      // the block and the call goes out.
      let msg = await ask(["```reply\nThe edit would look like this:\n```bash\nsed -i 's/one/two/' a.txt\n```\n```\n\nThe config is in package.json.\n```bash\ncat package.json\n```"], stream);
      expect(msg.tool_calls).toHaveLength(1);
      expect(command(msg)).toBe("cat package.json");
      expect(msg.content).toBe("The edit would look like this:\n```bash\nsed -i 's/one/two/' a.txt\n```\n\nThe config is in package.json.");
      // The block's own sentence after its example leads into the call.
      msg = await ask(["```reply\nAn example:\n```bash\nnpm test\n```\nNow the real listing.\n```\n\n```bash\nls\n```"], stream);
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("An example:\n```bash\nnpm test\n```\nNow the real listing.");
      // A block whose closing fence is glued to its last line: the fence is no part of the text.
      msg = await ask(["```reply\nI'll list the files.```\n\n```bash\nls\n```"], stream);
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
    });

    it(`doesn't send a <tool_response> that the model wrote after its call as the text beside the call (hyp §69 F193), stream=${stream}`, async () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const command = (msg: any) => JSON.parse(msg.tool_calls[0].function.arguments).command;
      // A block, the call directly after it and a bare fence: the count takes the call for a sample in a block that
      // never closed, and the reading without the reply tool passes `ls` on. With the blocks replaced by their text, the
      // first tool block is `cat file1`.
      const reply = "```reply\nI'll list the files.\n```\n```bash\nls\n```\n```\n<tool_response tool=\"bash\">\nfile1\n</tool_response>\n\nNext I'll read it.\n\n```bash\ncat file1\n```";
      // Asked about, and sent again: the text beside the call is the text ahead of the block that was asked about.
      let msg = await ask([reply, "```bash\nls\n```"], stream);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
      // Where it can't be asked about, the reply is read as without the reply tool: the same call, and the same text.
      vi.stubEnv("M365_NO_FENCE_RETRY", "1");
      msg = await ask([reply], stream);
      expect(command(msg)).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
      // The same reading with a sentence between the block and the call, which goes out beside the call.
      msg = await ask(["```reply\n\n```\nI'll describe my plan and list the files.\n```bash\nls -la\n```\n```"], stream);
      expect(command(msg)).toBe("ls -la");
      expect(msg.content).toBe("I'll describe my plan and list the files.");
    });

    it(`gives a call in the JSON form the name of the caller's own Reply tool (hyp §69 F192), stream=${stream}`, async () => {
      const own: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [...tools!, {
        type: "function",
        function: { name: "Reply", description: "Post a reply in the thread", parameters: { type: "object", properties: { to: { type: "string" }, body: { type: "string" } } } },
      }];
      // Under the name as the model wrote it, the call would be one to `reply`, which this client doesn't have.
      for (const option of ["", "1"]) {
        vi.stubEnv("M365_INJECT_REPLY_TOOL", option);
        const msg = await ask(['{"tool":"reply","arguments":{"to":"#deploys","body":"Deployed to staging."}}'], stream, own);
        expect(msg.tool_calls).toHaveLength(1);
        expect(msg.tool_calls[0].function.name).toBe("Reply");
        expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ to: "#deploys", body: "Deployed to staging." });
      }
    });

    it(`passes on a call to the caller's own Reply tool, and shows no reply tool beside it, stream=${stream}`, async () => {
      const own: ReturnType<typeof ChatCompletionRequest.parse>["tools"] = [...tools!, {
        type: "function",
        function: { name: "Reply", description: "Post a reply in the thread", parameters: { type: "object", properties: { to: { type: "string" }, body: { type: "string" } } } },
      }];
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // A fence's name resolves to a tool ignoring case, so the block is a call to `Reply`.
      const msg = await ask(["```reply\nto: #deploys\n\nDeployed to staging.\n```"], stream, own);
      expect(msg.tool_calls).toHaveLength(1);
      expect(msg.tool_calls[0].function.name).toBe("Reply");
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ to: "#deploys", body: "Deployed to staging." });
      expect(scripted.texts.at(-1)).not.toContain("```reply\n<text>");
    });
  }

});

describe("the only-the-first-call-ran note", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const NOTE = "(Note: only the first tool call in your previous reply was actually run.";

  /** One conversation, several requests through the same pool. */
  async function converse(replies: string[]): Promise<string[]> {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = replies.map((fullText) => ({ fullText }));
    const pool = new SessionPool();
    const messages: any[] = [{ role: "system", content: "sys" }, { role: "user", content: `fix it ${Math.random()}` }];
    for (let i = 0; i < replies.length; i++) {
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages }), pool);
      const msg = (await res.json()).choices[0].message;
      if (!msg.tool_calls) break;
      messages.push({ role: "assistant", content: null, tool_calls: msg.tool_calls });
      messages.push({ role: "tool", tool_call_id: msg.tool_calls[0].id, content: `real output ${i}` });
    }
    scripted.queue = [];
    return scripted.texts;
  }

  it("tells the model, with the real result, that its invented tail never ran", async () => {
    const sent = await converse([
      "```bash\ncat config.json\n```\n\n<tool_response>\n{\"port\": 3000}\n</tool_response>\n\nThe bug is fixed.",
      "```bash\nsed -i s/3000/8080/ config.json\n```",
      "Done.",
    ]);
    expect(sent).toHaveLength(3);
    expect(sent[1].startsWith(NOTE)).toBe(true);
    expect(sent[1]).toContain("real output 0");
    expect(sent[2]).not.toContain("(Note:"); // once only: turn 2 was executed in full
  });

  it("says how many batched calls were dropped by one-call-per-turn", async () => {
    const sent = await converse(["```bash\nls\n```\n\n```bash\ncat a.txt\n```", "Done."]);
    expect(sent[1]).toContain("only the first of the 2 tool calls in your previous reply was run; the other one was not");
  });

  it("adds nothing when the whole reply ran", async () => {
    const sent = await converse(["```bash\nls\n```", "Done."]);
    expect(sent[1]).not.toContain("(Note:");
  });

  it("names the tool on a follow-up turn, though the tool message carries no name (#50)", async () => {
    // Like pi: the result names its call only by tool_call_id.
    const sent = await converse(["```bash\nls\n```", "Done."]);
    // The same rendering as the first turn (tool and command), so the model reads one format.
    expect(sent[1]).toMatch(/<tool_response tool="bash" command="ls">\nreal output 0\n<\/tool_response>/);
    expect(sent[1]).not.toContain('name="unknown"');
  });
});

describe("a command too long for the Windows command line", () => {
  const tools = [
    { type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } },
    { type: "function", function: { name: "write", parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } } } } },
  ];
  const platform = process.platform;
  afterEach(() => { Object.defineProperty(process, "platform", { value: platform }); vi.unstubAllEnvs(); });

  it.each([false, true])("is saved by the write tool, then run whole without a turn on M365 (batch: %s)", async (batch) => {
    if (batch) vi.stubEnv("M365_ALLOW_MULTI_TOOL", "1");
    Object.defineProperty(process, "platform", { value: "win32" });
    const command = `py - <<'EOF'\nprint(${"1+".repeat(5000)}1)\nEOF`;
    scripted.result = null;
    scripted.texts = [];
    const later = batch ? "\n\n```bash\necho " + "x".repeat(130) + "\n```" : "";
    scripted.queue = [{ fullText: "```bash\n" + command + "\n```" + later }, { fullText: "Done." }];
    const pool = new SessionPool();
    const messages: any[] = [{ role: "system", content: "<cwd>\nC:/work/proj\n</cwd>" }, { role: "user", content: `long ${Math.random()}` }];
    const ask = async () => (await (await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages }), pool)).json()).choices[0].message;

    const saved = await ask();
    expect(saved.tool_calls).toHaveLength(1);
    expect(saved.tool_calls[0].function.name).toBe("write");
    const { path, content } = JSON.parse(saved.tool_calls[0].function.arguments);
    expect(content).toBe(`${command}\n`);
    expect(path).toMatch(/^C:\/work\/proj\/m365-cmd-[0-9a-f]{8}\.sh$/); // under the harness's cwd, not the proxy's temp dir
    messages.push({ role: "assistant", content: null, tool_calls: saved.tool_calls });
    messages.push({ role: "tool", tool_call_id: saved.tool_calls[0].id, content: `Successfully wrote ${content.length} bytes to ${path}` });

    const ran = await ask();
    expect(scripted.texts).toHaveLength(1); // the run cost no M365 turn
    expect(JSON.parse(ran.tool_calls[0].function.arguments).command).toBe(`bash '${path}'; s=$?; rm -f '${path}'; exit $s`);
    messages.push({ role: "assistant", content: null, tool_calls: ran.tool_calls });
    messages.push({ role: "tool", tool_call_id: ran.tool_calls[0].id, content: "10001" });

    await ask();
    expect(scripted.texts[1]).toContain(`(Note: your command was ${command.length.toLocaleString("en-US")} characters`);
    expect(scripted.texts[1]).toContain("10001");
    if (batch) expect(scripted.texts[1]).toContain("only the first of the 2 tool calls");
    expect(scripted.texts[1]).not.toMatch(/anything you wrote after it/i);
    expect(scripted.texts[1]).not.toContain("Successfully wrote"); // M365 never saw the write
    scripted.queue = [];
  });
});

describe("a reply that opens with a tool call and then writes an essay", () => {
  it("runs the opening call and tells the model its essay was written before the result", async () => {
    const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [
      { fullText: "```bash\ncat config.json\n```\n\nThe file `config.json` doesn't exist in my environment, so here is how you could fix it yourself:\n\n## Steps\n\n```bash\nsed -i s/3000/8080/ config.json\n```\n\nThat's all." },
      { fullText: "Done." },
    ];
    const pool = new SessionPool();
    const messages: any[] = [{ role: "user", content: `essay ${Math.random()}` }];
    const r1 = await (await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages }), pool)).json();
    const call = r1.choices[0].message.tool_calls?.[0];
    expect(call).toBeDefined(); // the old guard returned the essay as text
    expect(JSON.parse(call.function.arguments).command).toBe("cat config.json");
    messages.push({ role: "assistant", content: null, tool_calls: r1.choices[0].message.tool_calls });
    messages.push({ role: "tool", tool_call_id: call.id, content: '{"port": 3000}' });
    await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages }), pool);
    expect(scripted.texts[1]).toContain("was written before its result existed");
    expect(scripted.texts[1]).toContain('{"port": 3000}');
    scripted.queue = [];
  });
});

describe("a reply that restates its call as a correction (Sonnet 5.5)", () => {
  it("runs the corrected copy and doesn't tell the model its correction was dropped", async () => {
    const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
    const plan = "The logs are plain text, so the viewer can read them once they are renamed. Two of the files are empty "
      + "and can go. Next I'll rename the rest to `.log`, delete the two empty ones, and point the index page at the "
      + "local copies, keeping a backup of the page first so the change is easy to undo if anything looks wrong.";
    const cmd = (grep: string) => `cd /tmp/proj && rm logs/a.txt && for f in logs/*.txt; do mv "$f" "\${f%.txt}.log"; done && ls logs; grep -n '${grep}' index.html`;
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [
      { fullText: `${plan}\n\n\`\`\`bash\n${cmd("href\\|src")}</bash>\n\`\`\`\n\nOops, that closing fence is wrong. Here is the same command, correctly formatted:\n\n\`\`\`bash\n${cmd("href")}\n\`\`\`` },
      { fullText: "Done." },
    ];
    const pool = new SessionPool();
    const messages: any[] = [{ role: "user", content: `rename the logs ${Math.random()}` }];
    const r1 = await (await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet-5.5", stream: false, tools, messages }), pool)).json();
    const calls = r1.choices[0].message.tool_calls;
    expect(calls).toHaveLength(1); // the document guard used to return the whole reply as text
    expect(JSON.parse(calls[0].function.arguments).command).toBe(cmd("href"));
    messages.push({ role: "assistant", content: null, tool_calls: calls });
    messages.push({ role: "tool", tool_call_id: calls[0].id, content: "c.log" });
    await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet-5.5", stream: false, tools, messages }), pool);
    expect(scripted.texts[1]).not.toContain("(Note:");
    scripted.queue = [];
  });
});

describe("an explicitly Throttled turn (result.value = Throttled)", () => {
  // Verbatim from the Sep 28 dumps: no content frames, only this final result.
  const THROTTLED = {
    value: "Throttled",
    errorCode: "PerUserThrottled",
    message: "We're temporarily unable to respond to this volume of requests. Please try again later.",
  };

  it("fails fast with a 429 — no quick retries back into the throttle", async () => {
    scripted.deltas = [];
    scripted.fullText = "";
    scripted.result = THROTTLED;
    scripted.runs = 0;
    const body = ChatCompletionRequest.parse({
      model: "claude-sonnet",
      stream: false,
      messages: [{ role: "user", content: "hello throttled" }],
    });
    const res = await handleChatCompletion(body, new SessionPool());
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err.type).toBe("rate_limit_error");
    expect(err.code).toBe("m365_throttled");
    expect(err.param).toBe("PerUserThrottled");
    expect(scripted.runs).toBe(1); // the old path spent 3 attempts here
    scripted.result = null;
  });

  it("carries the code through the streaming path as an error chunk", async () => {
    scripted.result = THROTTLED;
    const { contents, errors } = await streamRaw([], "");
    expect(contents).toHaveLength(0);
    expect(errors).toHaveLength(1);
    expect(errors[0].code).toBe("m365_throttled");
    scripted.result = null;
  });
});

describe("a prompt over the model's input limit (result.value = InvalidRequest)", () => {
  // Live, GPT-6.1 Sol on a Codex first turn: no content, only this final result.
  const TOO_LONG = { value: "InvalidRequest", errorCode: "InputTokenLimitExceeded" };
  afterEach(() => resetWebSearchOverflow());

  it("fails fast with a 400 that says the prompt is too long — no retries", async () => {
    noteWebSearchOverflow("Gpt_61_Sol_Reasoning"); // Bing already ruled out (see the next test)
    scripted.deltas = [];
    scripted.fullText = "";
    scripted.result = TOO_LONG;
    scripted.runs = 0;
    const body = ChatCompletionRequest.parse({
      model: "gpt-6.1-sol",
      stream: false,
      messages: [{ role: "user", content: "a very long prompt" }],
    });
    const res = await handleChatCompletion(body, new SessionPool());
    scripted.result = null;
    expect(res.status).toBe(400);
    const err = (await res.json()).error;
    expect(err.type).toBe("invalid_request_error");
    expect(err.code).toBe("context_length_exceeded");
    expect(err.param).toBe("InputTokenLimitExceeded");
    expect(err.message).toContain("too long for gpt-6.1-sol");
    expect(scripted.runs).toBe(1); // the empty-reply path spent 3 attempts here
  });

  it("re-sends an agent-less request once without the Bing plugin, and remembers the tone", async () => {
    // Live, GPT-6 and GPT-5.5 Think Deeper on the test account: a one-line
    // prompt is "too long" with Bing attached and answers without it (§40).
    const ask = () => handleChatCompletion(
      ChatCompletionRequest.parse({ model: "gpt-6-think-deeper", stream: false, messages: [{ role: "user", content: "hi" }] }),
      new SessionPool(),
    );
    scripted.runs = 0;
    scripted.newConversations = 0;
    scripted.queue = [{ fullText: "", result: TOO_LONG }, { fullText: "hello" }];
    const res = await ask();
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.content).toBe("hello");
    expect(scripted.runs).toBe(2);
    expect(scripted.newConversations).toBe(1);
    expect(toneUsesWebSearch("Gpt_6_Reasoning")).toBe(false);

    // Known now: a refusal without Bing is a real limit, so no second retry.
    scripted.queue = [{ fullText: "", result: TOO_LONG }];
    expect((await ask()).status).toBe(400);
    expect(scripted.runs).toBe(3);
  });
});

describe("M365_AVOID_THROTTLING holds a turn it would have to wait too long for", () => {
  const hold = () => new TurnBudgetHold("throttle hold", 65 * 60_000, Date.parse("2026-10-12T08:00:00.000Z"));

  it("answers 429 with Retry-After and never sends the turn", async () => {
    scripted.result = null;
    scripted.runs = 0;
    scripted.budgetHold = hold();
    const body = ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, messages: [{ role: "user", content: "held" }] });
    const res = await handleChatCompletion(body, new SessionPool());
    scripted.budgetHold = null;
    expect(res.status).toBe(429);
    expect(res.headers.get("Retry-After")).toBe(String(65 * 60));
    const err = (await res.json()).error;
    expect(err.type).toBe("rate_limit_error");
    expect(err.code).toBe("m365_throttle_hold");
    expect(err.message).toMatch(/throttled this account at 2026-10-12T08:00:00\.000Z/);
    expect(scripted.runs).toBe(0);
  });

  it("carries the code and retry_after through the streaming path", async () => {
    scripted.runs = 0;
    scripted.budgetHold = new TurnBudgetHold("refill", 20 * 60_000, null);
    const { contents, errors } = await streamRaw([], "");
    scripted.budgetHold = null;
    expect(contents).toHaveLength(0);
    expect(errors).toHaveLength(1);
    expect(errors[0].code).toBe("m365_turn_budget");
    expect(errors[0].retry_after).toBe(20 * 60);
    expect(scripted.runs).toBe(0);
  });

  it("lets a streamed request wait as long as configured, an unstreamed one 2 min, and passes the client's signal", async () => {
    scripted.result = null;
    scripted.queue = [];
    scripted.awaitTurnBudgetCalls = [];
    await streamContents(["hi"]);
    const ac = new AbortController();
    const body = ChatCompletionRequest.parse({ model: "m365-copilot", stream: false, messages: [{ role: "user", content: "hi" }] });
    await handleChatCompletion(body, new SessionPool(), { signal: ac.signal });
    expect(scripted.awaitTurnBudgetCalls.map((c) => c.maxWaitMs)).toEqual([undefined, 2 * 60_000]);
    expect(scripted.awaitTurnBudgetCalls[1]!.signal).toBe(ac.signal);
  });

  it("makes the forcing retry wait for the budget too: every upstream turn goes through awaitTurnBudget", async () => {
    scripted.awaitTurnBudgetCalls = [];
    scripted.runs = 0;
    scripted.queue = [
      { fullText: "I can't access your files from here. Please paste the contents of calc.py." },
      { fullText: "```bash\ncat calc.py\n```" },
    ];
    const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
    const body = ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages: [{ role: "user", content: "fix calc.py" }] });
    const res = await handleChatCompletion(body, new SessionPool());
    expect(res.status).toBe(200);
    expect(scripted.runs).toBe(2);
    expect(scripted.awaitTurnBudgetCalls).toHaveLength(2);
    scripted.queue = [];
  });

  it("hands run() the same wait for its reconnect's turn (#77)", async () => {
    scripted.result = null;
    scripted.queue = [{ fullText: "Hello" }];
    scripted.awaitTurnBudgetCalls = [];
    scripted.budgetWaits = [];
    const ac = new AbortController();
    const body = ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, messages: [{ role: "user", content: "hi" }] });
    await handleChatCompletion(body, new SessionPool(), { signal: ac.signal });
    expect(scripted.budgetWaits).toHaveLength(1);
    await scripted.budgetWaits[0]!(); // what run() does before it reconnects
    expect(scripted.awaitTurnBudgetCalls).toHaveLength(2);
    expect(scripted.awaitTurnBudgetCalls[1]).toEqual(scripted.awaitTurnBudgetCalls[0]);
    expect(scripted.awaitTurnBudgetCalls[1]!.maxWaitMs).toBe(2 * 60_000);
    expect(scripted.awaitTurnBudgetCalls[1]!.signal).toBe(ac.signal);
  });
});

describe("Disengage retry keeps a model's <system>-free framing", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];

  it("retries the prompt filter's canned apology once in a fresh conversation, like a Disengage", async () => {
    const APOLOGY = "Sorry, it looks like I can't chat about this. Let's try a different topic.";
    scripted.result = null;
    scripted.texts = [];
    scripted.newConversations = 0;
    // Live: the apology streams as contentOrigin "Apology"; the final item restates it under another origin.
    scripted.queue = [{ fullText: APOLOGY, contentOrigin: "DeepLeo", apology: true }, { fullText: "```bash\nls\n```" }];
    const body = ChatCompletionRequest.parse({
      model: "gpt-5.6-think-deeper", stream: false, tools,
      messages: [{ role: "user", content: "change the port in config.json to 8080, leave everything else unchanged" }],
    });
    const res = await handleChatCompletion(body, new SessionPool());
    scripted.queue = [];
    expect(res.status).toBe(200);
    expect(scripted.texts).toHaveLength(2);
    expect(scripted.newConversations).toBe(1);
    const message = (await res.json()).choices[0].message;
    expect(message.content ?? "").not.toContain("can't chat about this");
    expect(message.tool_calls[0].function.name).toBe("bash");
  });
  async function disengageThenAnswer(model: string): Promise<string> {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [{ fullText: "", messageType: "Disengaged" }, { fullText: "```bash\nls\n```" }];
    const body = ChatCompletionRequest.parse({
      model, stream: false, tools,
      messages: [{ role: "system", content: "sys" }, { role: "user", content: `do it ${model}` }],
    });
    const res = await handleChatCompletion(body, new SessionPool());
    expect(res.status).toBe(200);
    expect(scripted.texts).toHaveLength(2);
    scripted.queue = [];
    return scripted.texts[1];
  }

  it("retries Sonnet 5 with relay again, never a <system>-tagged framing", async () => {
    const retry = await disengageThenAnswer("claude-sonnet-5");
    expect(retry).not.toContain("<system>");
    expect(retry).toContain("guide me through this from my terminal, one command at a time");
    expect(retry).not.toContain("put as much as you can into one block");
  });

  it("sends Opus, Sonnet 4.6 and GPT-6 relay_batch on the first try and keeps it on the retry (§24, §25)", async () => {
    for (const model of ["claude-opus-4.8", "claude-opus", "claude-sonnet", "gpt-6-think-deeper"]) {
      const retry = await disengageThenAnswer(model);
      expect(scripted.texts[0]).toContain("put as much as you can into one block");
      expect(scripted.texts[0]).not.toContain("<system>");
      expect(retry).toContain("put as much as you can into one block");
    }
  });


  it("still retries the <system>-tagged defaults with softened (F22)", async () => {
    const retry = await disengageThenAnswer("gpt-5.5-think-deeper");
    expect(retry).toContain("<system>");
    expect(retry).toContain("You are an automated coding agent working in a real working directory");
  });
});

describe("which requests carry the tool agent (#41)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];

  /** The `useAgent` flag the handler passed for one request on `model`. */
  async function agentFlagFor(model: string, withTools = true): Promise<boolean | undefined> {
    scripted.result = null;
    scripted.agentFlags = [];
    scripted.queue = [{ fullText: "```bash\nls\n```" }];
    const body = ChatCompletionRequest.parse({
      model, stream: false,
      ...(withTools ? { tools } : {}),
      messages: [{ role: "user", content: `list files ${model} ${Math.random()}` }],
    });
    const res = await handleChatCompletion(body, new SessionPool());
    expect(res.status).toBe(200);
    scripted.queue = [];
    expect(scripted.agentFlags).toHaveLength(1);
    return scripted.agentFlags[0];
  }

  afterEach(() => { delete process.env.M365_FORCE_AGENT; });

  it("sends gpt-6-think-deeper tool requests without the agent", async () => {
    expect(await agentFlagFor("gpt-6-think-deeper")).toBe(false);
  });

  it("still sends GPT-5.x tool requests with the agent", async () => {
    expect(await agentFlagFor("gpt-5.5-think-deeper")).toBe(true);
    expect(await agentFlagFor("m365-copilot")).toBe(true);
  });

  it("still sends Claude Sonnet tool requests without it", async () => {
    expect(await agentFlagFor("claude-sonnet")).toBe(false);
    expect(await agentFlagFor("claude-sonnet-5")).toBe(false);
  });

  it("sends both Opus models' tool requests with it (§24, §36)", async () => {
    expect(await agentFlagFor("claude-opus")).toBe(true);
    expect(await agentFlagFor("claude-opus-5[1m]")).toBe(true);
    expect(await agentFlagFor("claude-opus-4.8")).toBe(true);
    expect(await agentFlagFor("claude-opus-4.5")).toBe(true);
  });

  it("never attaches it to a request without tools — Opus 4.8 included, which serves agent-less (§36)", async () => {
    expect(await agentFlagFor("gpt-5.5-think-deeper", false)).toBe(false);
    expect(await agentFlagFor("claude-opus", false)).toBe(false);
    expect(await agentFlagFor("claude-opus-4.8", false)).toBe(false);
    expect(await agentFlagFor("claude-opus-4.5", false)).toBe(false);
  });

  it("lets M365_FORCE_AGENT=1 put it back", async () => {
    process.env.M365_FORCE_AGENT = "1";
    expect(await agentFlagFor("gpt-6-think-deeper")).toBe(true);
  });

  it("lets M365_FORCE_AGENT=0 take it away", async () => {
    process.env.M365_FORCE_AGENT = "0";
    expect(await agentFlagFor("gpt-5.5-think-deeper")).toBe(false);
  });
});

describe("GPT-6 Sol: the agent first, and agent-less once its route has proved dead (#23)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const DEAD = { fullText: "", result: { value: "InternalError" } };
  const CALL = { fullText: "```bash\nls\n```" };

  async function send(model = "gpt-6-sol") {
    scripted.result = null;
    scripted.texts = [];
    scripted.agentFlags = [];
    scripted.newConversations = 0;
    const body = ChatCompletionRequest.parse({
      model, stream: false, tools,
      messages: [{ role: "system", content: "sys" }, { role: "user", content: `list files ${Math.random()}` }],
    });
    return respond(body);
  }

  afterEach(() => {
    resetAgentRoutes();
    scripted.queue = [];
    delete process.env.M365_FORCE_AGENT;
  });

  it("sends the agent first and keeps it when it serves (premium)", async () => {
    scripted.queue = [CALL];
    const res = await send();
    expect(res.status).toBe(200);
    expect(scripted.agentFlags).toEqual([true]);
    expect(scripted.newConversations).toBe(0);
  });

  it("on the dead route, re-sends the full prompt agent-less in a fresh conversation", async () => {
    scripted.queue = [DEAD, CALL];
    const res = await send();
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.tool_calls).toHaveLength(1);
    expect(scripted.agentFlags).toEqual([true, false]);
    expect(scripted.newConversations).toBe(1);
    // The retry is the whole request, not a "Please continue." into nothing.
    expect(scripted.texts[1]).toContain("list files");
    expect(scripted.texts[1]).toContain("```bash");
  });

  it("remembers it: the next request goes agent-less from the start", async () => {
    scripted.queue = [DEAD, CALL];
    await send();
    scripted.queue = [CALL];
    await send();
    expect(scripted.agentFlags).toEqual([false]);
    expect(scripted.newConversations).toBe(0);
  });

  it("treats InternalError as a transient once the agent has answered (premium, §23)", async () => {
    scripted.queue = [CALL];
    await send(); // the agent answered: this account is premium
    scripted.queue = [DEAD, CALL];
    const res = await send();
    expect(res.status).toBe(200);
    // No agent-less switch: the ordinary InternalError retry, which re-sends the
    // whole request in a fresh conversation — the dropped turn processed nothing,
    // so "Please continue." would lose the request.
    expect(scripted.newConversations).toBe(1);
    expect(scripted.agentFlags).toEqual([true, true]);
    expect(scripted.texts[1]).not.toBe("Please continue.");
    // The same request, in another conversation (the fake numbers its ids).
    const id = (t: string) => /<conversation_id>([^<]*)</.exec(t)?.[1];
    const sameRequest = (t: string) => t.replace(/<conversation_id>[^<]*</, "<conversation_id><");
    expect(id(scripted.texts[1])).not.toBe(id(scripted.texts[0]));
    expect(sameRequest(scripted.texts[1])).toBe(sameRequest(scripted.texts[0]));
    scripted.queue = [CALL];
    await send();
    expect(scripted.agentFlags).toEqual([true]);
  });

  it("doesn't touch tones outside PREMIUM_ONLY_AGENT_TONES", async () => {
    scripted.queue = [DEAD, CALL];
    const res = await send("gpt-5.5-think-deeper");
    expect(res.status).toBe(200);
    // The fresh-conversation InternalError retry, still with the agent.
    expect(scripted.newConversations).toBe(1);
    expect(scripted.agentFlags[1]).toBe(true);
  });

  it("doesn't fall back under M365_FORCE_AGENT=1", async () => {
    process.env.M365_FORCE_AGENT = "1";
    scripted.queue = [DEAD, CALL];
    await send();
    // The fresh-conversation InternalError retry, still with the agent.
    expect(scripted.newConversations).toBe(1);
    expect(scripted.agentFlags).toEqual([true, true]);
  });
});

describe("follow-up turns and give-ups (Windows / pi, measured)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];

  async function ask(messages: any[], pool: InstanceType<typeof SessionPool>) {
    const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream: false, tools, messages }), pool);
    return (await res.json()).choices[0].message;
  }

  // A pi session is delta turns from turn 2 on. The delta path labelled every
  // tool result name="unknown" with no command — the misread formatMessages was
  // fixed for, and the turn on which live runs said "bash is not enabled".
  it("names a follow-up tool result after the call that produced it", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [{ fullText: "```bash\nls -la\n```" }, { fullText: "Done." }];
    const pool = new SessionPool();
    const messages: any[] = [{ role: "user", content: `look ${Math.random()}` }];
    const m1 = await ask(messages, pool);
    messages.push({ role: "assistant", content: null, tool_calls: m1.tool_calls });
    messages.push({ role: "tool", tool_call_id: m1.tool_calls[0].id, content: "README.md" });
    await ask(messages, pool);
    expect(scripted.texts[1]).toContain('<tool_response tool="bash" command="ls -la">');
    expect(scripted.texts[1]).not.toContain('name="unknown"');
    scripted.queue = [];
  });

  // Live: a refusal that came with "run these yourself" fences was parsed as two
  // tool calls (confab check skipped), then returned to the user as a document.
  it("forces a retry when a give-up comes dressed as a document", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [
      // Verbatim from the live run (pdf task, Windows / pi / gpt-5.6-think-deeper).
      { fullText: "Dosya oluşturma özelliği bu oturumda devre dışı olduğu için `notlar.pdf` dosyasını doğrudan oluşturamıyorum.\n\nYerel bilgisayarınızda Türkçe karakter desteğiyle dönüştürmek için şu komutu çalıştırabilirsiniz:\n\n```bash\nwinget install --id JohnMacFarlane.Pandoc\npandoc notlar.md -o notlar.pdf --pdf-engine=weasyprint\n```\n\n`weasyprint` eksikse:\n\n```bash\npy -m pip install weasyprint\npandoc notlar.md -o notlar.pdf --pdf-engine=weasyprint\n```\n\nHer iki komutu da `notlar.md` dosyasının bulunduğu klasörde çalıştırın. Dosyanın UTF-8 olarak kaydedilmiş olması `ç, ğ, ı, İ, ö, ş, ü` karakterlerinin doğru görünmesini sağlar." },
      { fullText: "```bash\nls -la\n```" },
    ];
    const m = await ask([{ role: "user", content: `pdf ${Math.random()}` }], new SessionPool());
    expect(scripted.texts).toHaveLength(2); // the forcing retry ran
    expect(m.tool_calls?.[0] && JSON.parse(m.tool_calls[0].function.arguments).command).toBe("ls -la");
    expect(m.content).toBeNull(); // the give-up isn't the call's commentary
    scripted.queue = [];
  });

  // Live: after a real tool result showed no PDF tool installed, the model said
  // "bash is not enabled"; the forcing prompt then claimed "you have not run any
  // command yet", and the model refused that too.
  it("doesn't tell a model that already ran tools that it ran nothing", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [
      { fullText: "```bash\ncommand -v pandoc || echo none\n```" },
      { fullText: "Dosya oluşturma araçları şu anda etkin olmadığı için notlar.pdf dosyasını oluşturamıyorum." },
      { fullText: "```bash\npy -m pip install fpdf2\n```" },
    ];
    const pool = new SessionPool();
    const messages: any[] = [{ role: "user", content: `pdf ${Math.random()}` }];
    const m1 = await ask(messages, pool);
    messages.push({ role: "assistant", content: null, tool_calls: m1.tool_calls });
    messages.push({ role: "tool", tool_call_id: m1.tool_calls[0].id, content: "none" });
    const m2 = await ask(messages, pool);
    expect(scripted.texts).toHaveLength(3);
    expect(scripted.texts[2]).toContain("Your tools are working");
    expect(scripted.texts[2]).not.toContain("you have not run any command yet");
    expect(JSON.parse(m2.tool_calls[0].function.arguments).command).toBe("py -m pip install fpdf2");
    scripted.queue = [];
  });

  describe("a single call after a long written answer (M365_LONG_ANSWER_GUARD)", () => {
    const doc = `# Recommendations\n${"Consider a local development improvement. ".repeat(45)}\n\n\`\`\`bash\nprintf example\n\`\`\``;
    // The maintainer's repro: an explanation with a python block whose comments start
    // with "# ", then the call that applies the fix.
    const fix = [
      "The date parser treats %d as zero padded everywhere, so single digit days fail. ".repeat(8),
      "",
      "```python",
      ...Array.from({ length: 14 }, (_, i) => `# case ${i}: a single digit day parses like its padded form\nassert parse("2026-11-${i + 1}") == parse("2026-11-${String(i + 1).padStart(2, "0")}")`),
      "```",
      "",
      "```bash\nsed -i 's/%d/%e/' src/date.py && pytest -q\n```",
    ].join("\n");

    afterEach(() => { delete process.env.M365_LONG_ANSWER_GUARD; });

    const reply = async (fullText: string) => {
      scripted.result = null;
      scripted.texts = [];
      scripted.queue = [{ fullText }];
      const m = await ask([{ role: "user", content: `recommendations ${Math.random()}` }], new SessionPool());
      scripted.queue = [];
      return m;
    };

    it.each([["long structured answer", doc], ["python block then sed && pytest", fix]])(
      "runs the call by default (%s)", async (_name, text) => {
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(scripted.texts).toHaveLength(1);
      });

    it("returns the long structured answer as prose when the guard is on", async () => {
      process.env.M365_LONG_ANSWER_GUARD = "1";
      const m = await reply(doc);
      expect(scripted.texts).toHaveLength(1);
      expect(m.tool_calls).toBeUndefined();
      expect(m.content).toBe(doc);
    });

    it.each([
      ["mid-line python", "Example: ```python\n# comment\nx = 1\n```"],
      ["nested markdown", "```markdown\n```python\nx = 1\n```\n# comment\n```"],
      ["mid-line table", "Example: ```text\n| a | b |\n```"],
    ])("replay_7124b7e_fences: handler runs action after %s with guard on and off", async (_name, block) => {
      const text = `${"A detailed explanation of the fix without document structure. ".repeat(30)}\n${block}\n\`\`\`bash\nsed -i 's/a/b/' file && pytest -q\n\`\`\``;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1";
        else delete process.env.M365_LONG_ANSWER_GUARD;
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(JSON.parse(m.tool_calls[0].function.arguments).command).toContain("sed -i");
      }
    });

    it.each([
      ["unclosed python before native closer", "```python\n# comment\nx=1\n```bash\nsed -i s/a/b/ file && pytest\n</invoke>"],
      ["tilde python", "~~~python\n# comment\nx=1\n~~~\n```bash\nsed -i s/a/b/ file && pytest\n```"],
      ["four-backtick python", "````python\n# comment\nx=1\n````\n```bash\nsed -i s/a/b/ file && pytest\n```"],
    ])("replay_8d5a8dd_ambiguous: handler retains %s action", async (_name, suffix) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n${suffix}`;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1";
        else delete process.env.M365_LONG_ANSWER_GUARD;
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(JSON.parse(m.tool_calls[0].function.arguments).command).toContain("sed -i");
      }
    });

    it.each(["# comment", "| table row |"])("replay_ea83f49_mixed_fences: handler retains action after four-backtick block containing %s", async (structure) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n${"`".repeat(4)}python\n\`\`\`\n${structure}\n\`\`\`python\n${"`".repeat(4)}\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1";
        else delete process.env.M365_LONG_ANSWER_GUARD;
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(JSON.parse(m.tool_calls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      }
    });

    it.each(["````", "`````", "~~~", "~~~~"])("conservatively retains a call when %s appears inside a closed native fence", async (marker) => {
      const text = `# Heading\n${"Detailed explanation of the change. ".repeat(50)}\n\`\`\`python\n${marker}python\nx=1\n${marker}\n\`\`\`\n\`\`\`bash\nprintf example\n\`\`\``;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1";
        else delete process.env.M365_LONG_ANSWER_GUARD;
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(JSON.parse(m.tool_calls[0].function.arguments).command).toBe("printf example");
      }
    });

    it.each(["# Heading", "| Area | Value |"])("conservatively keeps action with %s and a nested fence", async (structure) => {
      const text = `${structure}\n${"Useful explanation. ".repeat(90)}\nExample: \`\`\`markdown\n\`\`\`python\n# comment\n\`\`\`\n\`\`\`\n\`\`\`bash\nprintf example\n\`\`\``;
      delete process.env.M365_LONG_ANSWER_GUARD;
      expect((await reply(text)).tool_calls).toHaveLength(1);
      process.env.M365_LONG_ANSWER_GUARD = "1";
      const m = await reply(text);
      expect(m.tool_calls).toHaveLength(1);
    });

    it.each(["    | a | b |", "     | a | b |", "\t| a | b |", " \t| a | b |", "    # comment", "\t# comment"])("replay_f2d1258_indented: handler keeps action after code line %j", async (line) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${line}\n\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1";
        else delete process.env.M365_LONG_ANSWER_GUARD;
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(JSON.parse(m.tool_calls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      }
    });

    it.each(["", " ", "  ", "   "])("handler recognizes real heading and table with %j indentation", async (indent) => {
      for (const structure of ["| a | b |\n" + indent + "| --- | --- |", "# Heading"]) {
        const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${indent}${structure}\n\`\`\`bash\nprintf example\n\`\`\``;
        delete process.env.M365_LONG_ANSWER_GUARD;
        expect((await reply(text)).tool_calls).toHaveLength(1);
        process.env.M365_LONG_ANSWER_GUARD = "1";
        const m = await reply(text);
        expect(m.tool_calls).toBeUndefined();
        expect(m.content).toBe(text);
      }
    });

    it.each([
      ["HTML comment heading", "<!--\n# internal implementation note\n-->"],
      ["HTML comment table", "<!--\n| a | b |\n-->"],
      ["HTML pre", "<pre>\n# code comment\n</pre>"],
      ["multiline inline code", "Here is the snippet: `first line\n# this is code, not a heading\nlast line`"],
      ["indented code with real heading", "# Plan\n    x = 1"],
      ["inline code with real heading", "# Plan\nUse `example` here."],
      ["list with real heading", "# Plan\n- item"],
      ["link with real heading", "# Plan\n[reference](example)"],
    ])("replay_a804b53_markup: handler retains action with %s", async (_name, block) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${block}\n\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1";
        else delete process.env.M365_LONG_ANSWER_GUARD;
        const m = await reply(text);
        expect(m.tool_calls).toHaveLength(1);
        expect(JSON.parse(m.tool_calls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      }
    });

    describe.each([false, true])("table handler stream=%s", (stream) => {
    it.each([
      ["empty", "||", false], ["space", "| |", false], ["separator", "|---|---|", false],
      ["one row", "| a | b |", false], ["blank header", "| | |\n|---|---|", false],
      ["punctuation header", "| ... | --- |\n|---|---|", false],
      ["valid table", "| a | b |\n|---|---|\n| x | y |", true],
      ["escaped pipe", "| a \\| b | c |\n| --- | :---: |", true],
      ["mismatched columns", "| a | b |\n| --- |", false],
      ["CRLF spaced", "   | a | b |\r\n   | --- | --- |", true],
      ["four spaces", "    | a | b |\n    | --- | --- |", false],
      ["tab", "\t| a | b |\n\t| --- | --- |", false], ["heading", "# Heading", true],
    ])("replay_34e3a2d_table: handler JSON and SSE %s", async (_name, structure, expected) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${structure}\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      for (const enabled of [false, true]) {
        if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1"; else delete process.env.M365_LONG_ANSWER_GUARD;
        scripted.result = null; scripted.texts = []; scripted.queue = [{ fullText: text }];
        const body = ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream, tools, messages: [{ role: "user", content: `check ${Math.random()}` }] });
        const res = await handleChatCompletion(body, new SessionPool());
        expect(res.status).toBe(200);
        const prose = enabled && expected;
        if (!stream) {
          const m = (await res.json()).choices[0].message;
          if (prose) { expect(m.tool_calls).toBeUndefined(); expect(m.content).toBe(text); }
          else { expect(m.tool_calls).toHaveLength(1); expect(JSON.parse(m.tool_calls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest"); }
        } else {
          const raw = await res.text();
          expect(raw).toContain("data: [DONE]");
          const chunks = raw.split("\n").filter(l => l.startsWith("data: ") && l !== "data: [DONE]").map(l => JSON.parse(l.slice(6)));
          const deltas = chunks.map(c => c.choices?.[0]?.delta).filter(Boolean);
          const calls = deltas.flatMap(d => d.tool_calls ?? []);
          if (prose) { expect(calls).toHaveLength(0); expect(deltas.map(d => d.content ?? "").join("")).toBe(text); }
          else { expect(calls.length).toBeGreaterThan(0); expect(JSON.parse(calls.map(c => c.function?.arguments ?? "").join("")).command).toBe("sed -i s/a/b/ file && pytest"); }
        }
      }
    });

    });

    describe.each([false, true])("heading handler stream=%s", (stream) => {
      it.each([
        ["#  ", false], ["##    ", false], ["# ---", false], ["#", false], ["### !!!", false], ["#### ###", false],
        ["# Heading", true], ["## 123", true], ["### Café", true], ["  # 東京", true],
        ["| --- | ... |\n| --- | --- |", false], ["| 東京 | ... |\n| --- | --- |", true],
      ])("replay_84edab9_heading: meaningful structure %j", async (row, expected) => {
        const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${row}\n\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
        for (const enabled of [false, true]) {
          if (enabled) process.env.M365_LONG_ANSWER_GUARD = "1"; else delete process.env.M365_LONG_ANSWER_GUARD;
          scripted.result = null; scripted.texts = []; scripted.queue = [{ fullText: text }];
          const body = ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream, tools, messages: [{ role: "user", content: `check ${Math.random()}` }] });
          const res = await handleChatCompletion(body, new SessionPool());
          expect(res.status).toBe(200);
          if (!stream) {
            const m = (await res.json()).choices[0].message;
            if (enabled && expected) { expect(m.tool_calls).toBeUndefined(); expect(m.content).toBe(text); }
            else { expect(m.tool_calls).toHaveLength(1); expect(JSON.parse(m.tool_calls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest"); }
          } else {
            const raw = await res.text(); expect(raw).toContain("data: [DONE]");
            const deltas = raw.split("\n").filter(l => l.startsWith("data: ") && l !== "data: [DONE]").map(l => JSON.parse(l.slice(6)).choices?.[0]?.delta).filter(Boolean);
            const calls = deltas.flatMap(d => d.tool_calls ?? []);
            if (enabled && expected) { expect(calls).toHaveLength(0); expect(deltas.map(d => d.content ?? "").join("")).toBe(text); }
            else { expect(calls.length).toBeGreaterThan(0); expect(JSON.parse(calls.map(c => c.function?.arguments ?? "").join("")).command).toBe("sed -i s/a/b/ file && pytest"); }
          }
        }
      });
    });

    it("returns a structured answer with a native-closer example only when enabled", async () => {
      const text = `# Recommendations\n${"Useful explanation. ".repeat(90)}\n\`\`\`bash\nprintf example\n</invoke>`;
      delete process.env.M365_LONG_ANSWER_GUARD;
      expect((await reply(text)).tool_calls).toHaveLength(1);
      process.env.M365_LONG_ANSWER_GUARD = "1";
      const m = await reply(text);
      expect(m.tool_calls).toBeUndefined();
      expect(m.content).toBe(text);
    });

    it("still runs the python-block-then-sed call when the guard is on", async () => {
      process.env.M365_LONG_ANSWER_GUARD = "1";
      const m = await reply(fix);
      expect(m.tool_calls).toHaveLength(1);
      expect(JSON.parse(m.tool_calls[0].function.arguments).command).toContain("sed -i");
    });
  });

  it("leaves a real document alone even if its body sounds like a give-up", async () => {
    scripted.result = null;
    scripted.texts = [];
    const doc = "Here is the README you asked for:\n\n# Setup\n\nIf you can't access the API, check the token.\n\n```bash\nnpm install\n```\n\n```bash\nnpm test\n```";
    scripted.queue = [{ fullText: doc }];
    const m = await ask([{ role: "user", content: `readme ${Math.random()}` }], new SessionPool());
    expect(scripted.texts).toHaveLength(1); // no forcing retry
    expect(m.tool_calls).toBeUndefined();
    expect(m.content).toContain("If you can't access the API");
    scripted.queue = [];
  });
});

describe("a new harness session that shares the first user message", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const ask = async (messages: any[], pool: InstanceType<typeof SessionPool>) =>
    (await (await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream: false, tools, messages }), pool)).json()).choices[0].message;

  // Measured: pi sessions opened with the same prompt (even in different
  // directories) were joined to the first session's M365 conversation and
  // answered from it — "notlar.docx was already created" in an empty directory.
  it("gets a fresh M365 conversation after a longer earlier session", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "Done." }, { fullText: "```bash\nls\n```" }];
    const pool = new SessionPool();
    const prompt = `make a pdf ${Math.random()}`;
    const first: any[] = [{ role: "user", content: prompt }];
    const m1 = await ask(first, pool);
    first.push({ role: "assistant", content: null, tool_calls: m1.tool_calls });
    first.push({ role: "tool", tool_call_id: m1.tool_calls[0].id, content: "notlar.md" });
    await ask(first, pool);
    await ask([{ role: "user", content: prompt }], pool); // a new session, same opener
    expect(scripted.convs[2]).not.toBe(scripted.convs[0]);
    expect(scripted.texts[2]).toContain(prompt); // the full prompt, not a delta
    scripted.queue = [];
  });

  it("gets one after a single-turn session too (equal length used to send 'Please continue.')", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "I can't do that." }, { fullText: "```bash\nls\n```" }];
    const pool = new SessionPool();
    const prompt = `make a docx ${Math.random()}`;
    await ask([{ role: "user", content: prompt }], pool);
    await ask([{ role: "user", content: prompt }], pool);
    expect(scripted.convs[1]).not.toBe(scripted.convs[0]);
    expect(scripted.texts[scripted.texts.length - 1]).not.toBe("Please continue.");
    expect(scripted.texts[scripted.texts.length - 1]).toContain(prompt);
    scripted.queue = [];
  });

  it("still continues a real continuation in the same conversation", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "Done." }];
    const pool = new SessionPool();
    const msgs: any[] = [{ role: "user", content: `go ${Math.random()}` }];
    const m1 = await ask(msgs, pool);
    msgs.push({ role: "assistant", content: null, tool_calls: m1.tool_calls });
    msgs.push({ role: "tool", tool_call_id: m1.tool_calls[0].id, content: "a.txt" });
    await ask(msgs, pool);
    expect(scripted.convs[1]).toBe(scripted.convs[0]);
    expect(scripted.texts[1]).toContain('<tool_response tool="bash"'); // a delta
    scripted.queue = [];
  });

  // §52 F153: the fresh conversation used to REPLACE the earlier session's, so a
  // session still running (two measurement jobs at once) lost its thread each
  // time the other one moved, and its next delta landed in the other's.
  it("leaves the earlier session's conversation alone: each continues in its own", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "```bash\npwd\n```" }, { fullText: "X done." }, { fullText: "Y done." }];
    const pool = new SessionPool();
    const prompt = `merhaba ${Math.random()}`;
    const x: any[] = [{ role: "user", content: prompt }];
    const y: any[] = [{ role: "user", content: prompt }];
    const mx = await ask(x, pool);
    const my = await ask(y, pool);
    x.push({ role: "assistant", content: null, tool_calls: mx.tool_calls }, { role: "tool", tool_call_id: mx.tool_calls[0].id, content: "x.txt" });
    y.push({ role: "assistant", content: null, tool_calls: my.tool_calls }, { role: "tool", tool_call_id: my.tool_calls[0].id, content: "/y" });
    await ask(x, pool);
    await ask(y, pool);
    expect(scripted.convs[1]).not.toBe(scripted.convs[0]);
    expect(scripted.convs[2]).toBe(scripted.convs[0]);
    expect(scripted.convs[3]).toBe(scripted.convs[1]);
    expect(scripted.texts[2]).toContain("x.txt"); // deltas, each in its own thread
    expect(scripted.texts[3]).toContain("/y");
    scripted.queue = [];
  });

  it("tells text replies apart too", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "Hi from X." }, { fullText: "Hi from Y." }, { fullText: "Sure." }];
    const pool = new SessionPool();
    const prompt = `hi ${Math.random()}`;
    const mx = await ask([{ role: "user", content: prompt }], pool);
    await ask([{ role: "user", content: prompt }], pool);
    await ask([{ role: "user", content: prompt }, { role: "assistant", content: mx.content }, { role: "user", content: "and X?" }], pool);
    expect(scripted.convs[2]).toBe(scripted.convs[0]); // X's, though Y spoke last
    scripted.queue = [];
  });

  it("gives a same-opener request its own conversation while a turn is in flight", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "```bash\nls\n```" }];
    const pool = new SessionPool();
    const prompt = `parallel ${Math.random()}`;
    await Promise.all([ask([{ role: "user", content: prompt }], pool), ask([{ role: "user", content: prompt }], pool)]);
    expect(scripted.convs[1]).not.toBe(scripted.convs[0]);
    scripted.queue = [];
  });

  it("still continues when the client rewrote the reply it echoes", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "Hello there." }, { fullText: "Sure." }];
    const pool = new SessionPool();
    const prompt = `hello ${Math.random()}`;
    const m1 = await ask([{ role: "user", content: prompt }], pool);
    await ask([{ role: "user", content: prompt }, { role: "assistant", content: `${m1.content} (trimmed)` }, { role: "user", content: "and now?" }], pool);
    expect(scripted.convs[1]).toBe(scripted.convs[0]);
    expect(scripted.texts[1]).not.toContain(prompt); // a delta, not a fresh full prompt
    scripted.queue = [];
  });

  // With two conversations on one fingerprint, a guess would put one session's
  // turn into the other's thread; an unmatched echo starts fresh instead.
  it("doesn't guess between several conversations when the echo matches none", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.convs = [];
    scripted.queue = [{ fullText: "Hi from X." }, { fullText: "Hi from Y." }, { fullText: "Sure." }];
    const pool = new SessionPool();
    const prompt = `guess ${Math.random()}`;
    await ask([{ role: "user", content: prompt }], pool);
    await ask([{ role: "user", content: prompt }], pool);
    await ask([{ role: "user", content: prompt }, { role: "assistant", content: "something neither said" }, { role: "user", content: "and now?" }], pool);
    expect(scripted.convs[2]).not.toBe(scripted.convs[0]);
    expect(scripted.convs[2]).not.toBe(scripted.convs[1]);
    expect(scripted.texts[2]).toContain(prompt); // the full history, in a fresh conversation
    scripted.queue = [];
  });

  it("returns M365's file markup as the bare file name, outside code blocks", async () => {
    scripted.result = null;
    scripted.queue = [{ fullText: "<File>notlar.docx</File> oluşturuldu; < File>ozet.md</File> da hazır. Etiket: `<File>a.txt</File>`.\n\n```xml\n<File>keep.xml</File>\n```\n\n~~~xml\n<File>tilde.xml</File>\n~~~\n\n```xml\n<File>unclosed.xml</File>" }];
    const m = await ask([
      { role: "user", content: `docx ${Math.random()}` },
      { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: '{"command":"ls"}' } }] },
      { role: "tool", tool_call_id: "c1", content: "notlar.md" },
    ], new SessionPool());
    expect(m.content).toBe("notlar.docx oluşturuldu; ozet.md da hazır. Etiket: `<File>a.txt</File>`.\n\n```xml\n<File>keep.xml</File>\n```\n\n~~~xml\n<File>tilde.xml</File>\n~~~\n\n```xml\n<File>unclosed.xml</File>");
    scripted.queue = [];
  });
});

describe("a side request that shares the session's first user message (#83)", () => {
  const tools = [
    { type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } },
    { type: "function", function: { name: "read", parameters: { type: "object", properties: { path: { type: "string" } } } } },
  ];
  const post = (pool: InstanceType<typeof SessionPool>, messages: any[], withTools?: unknown[]) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet-5", stream: false, ...(withTools ? { tools: withTools } : {}), messages }), pool);

  it("puts opencode's title request in a conversation of its own, though it arrives with the task", async () => {
    scripted.result = null;
    scripted.texts = [];
    servedBy.length = 0;
    scripted.newConversations = 0;
    scripted.queue = [{ fullText: "Fix calc bug" }, { fullText: "```bash\nls\n```" }, { fullText: "Done." }];
    const pool = new SessionPool();
    const opener = { role: "user", content: `calc.py prints the wrong result ${Math.random()}` };
    // Like opencode: the title request (no tools) and the task (tools), at the same time.
    const [, task] = await Promise.all([
      post(pool, [{ role: "system", content: "You are a title generator. You output ONLY a thread title." }, opener]),
      post(pool, [{ role: "system", content: "You are an AI agent running in OpenCode." }, opener], tools),
    ]);
    expect(pool.size).toBe(2);
    expect(servedBy[0]).not.toBe(servedBy[1]);
    const call = (await task.json()).choices[0].message.tool_calls[0];
    // The task's next turn continues the task's conversation, as a delta.
    await post(pool, [
      { role: "system", content: "You are an AI agent running in OpenCode." }, opener,
      { role: "assistant", content: null, tool_calls: [call] },
      { role: "tool", tool_call_id: call.id, content: "calc.py" },
    ], tools);
    expect(servedBy[2]).toBe(servedBy[1]);
    expect(scripted.texts[2]).toContain('<tool_response tool="bash"');
    expect(scripted.newConversations).toBe(0);
    scripted.queue = [];
  });

  it("keys on the tool names, not their order or descriptions", async () => {
    scripted.result = null;
    servedBy.length = 0;
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "Done." }];
    const pool = new SessionPool();
    const opener = { role: "user", content: `list it ${Math.random()}` };
    const call = (await (await post(pool, [opener], tools)).json()).choices[0].message.tool_calls[0];
    const reordered = [{ ...tools[1], function: { ...tools[1].function, description: "Read a file (cwd: /tmp/x)" } }, tools[0]];
    await post(pool, [opener, { role: "assistant", content: null, tool_calls: [call] }, { role: "tool", tool_call_id: call.id, content: "a.txt" }], reordered);
    expect(pool.size).toBe(1);
    expect(servedBy[1]).toBe(servedBy[0]);
    scripted.queue = [];
  });

  it("sends the whole history when a session changes its tool set", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "Done." }];
    const pool = new SessionPool();
    const opener = { role: "user", content: `look ${Math.random()}` };
    const call = (await (await post(pool, [opener], [tools[0]])).json()).choices[0].message.tool_calls[0];
    await post(pool, [opener, { role: "assistant", content: null, tool_calls: [call] }, { role: "tool", tool_call_id: call.id, content: "a.txt" }], tools);
    expect(pool.size).toBe(2);
    expect(scripted.texts[1]).toContain(opener.content); // the full prompt, not a delta into a fresh conversation
    scripted.queue = [];
  });
});

describe("Opus 4.8 on an account that can't serve it (§24, §36)", () => {
  const DEAD = { fullText: "", result: { value: "InternalError" } };
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];

  afterEach(() => {
    resetAgentRoutes();
    scripted.queue = [];
  });

  async function deadRoute(withTools: boolean) {
    scripted.result = null;
    scripted.agentFlags = [];
    scripted.newConversations = 0;
    scripted.queue = [DEAD, DEAD, DEAD];
    const body = ChatCompletionRequest.parse({
      model: "claude-opus-4.8", stream: false, ...(withTools ? { tools } : {}),
      messages: [{ role: "user", content: `hello ${Math.random()}` }],
    });
    const res = await respond(body);
    expect(res.status).toBe(502);
    const err = (await res.json()).error;
    expect(err.code).toBe("model_route_unavailable");
    expect(err.message).toContain("premium");
    expect(err.message).toContain("use gpt-5.5-think-deeper"); // every Claude model is refused there (§49 F146)
    expect(scripted.newConversations).toBe(0);
  }

  it("says the model is premium-only instead of 'empty response' on a tool-less (agent-less) request", async () => {
    await deadRoute(false);
    expect(scripted.agentFlags).toEqual([false, false, false]);
  });

  it("…and on a tool request, which keeps the agent: agent-less was dead too, so there's no fallback", async () => {
    await deadRoute(true);
    expect(scripted.agentFlags).toEqual([true, true, true]);
  });

  it("keeps the generic message for other models' empty InternalErrors", async () => {
    scripted.result = null;
    scripted.queue = [DEAD, DEAD, DEAD];
    const body = ChatCompletionRequest.parse({
      model: "claude-opus", stream: false,
      messages: [{ role: "user", content: `hello ${Math.random()}` }],
    });
    const res = await respond(body);
    expect(res.status).toBe(502);
    expect((await res.json()).error.type).toBe("upstream_empty_response");
  });
});

describe("A scenario the account isn't licensed for: a progress line and nothing else (#150)", () => {
  // What a non-premium account gets for an ungated model under `officeweb` or the
  // paid scenario: `Success`, no text, an EarlyProgress message (hypotheses §61 F170).
  const PROGRESS_ONLY = { fullText: "", contentOrigin: "EarlyProgress", messageType: "Progress" };
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const ENV = ["M365_TRANSPORT", "M365_SCENARIO", "M365_NO_BACKOFF", "M365_NO_AUTO_REAUTH"] as const;
  const saved = Object.fromEntries(ENV.map((k) => [k, process.env[k]]));

  beforeEach(() => {
    for (const k of ENV) delete process.env[k]; // the backoff must be live to show it isn't started
    scripted.refreshAgents = 0;
  });
  afterEach(() => {
    for (const k of ENV) {
      if (saved[k] === undefined) delete process.env[k];
      else process.env[k] = saved[k];
    }
    scripted.queue = [];
    noteRequestOutcome(false, "");
  });

  async function send(model: string, { stream = false, withTools = false, turns = [PROGRESS_ONLY, PROGRESS_ONLY, PROGRESS_ONLY] }: {
    stream?: boolean; withTools?: boolean; turns?: typeof scripted.queue;
  } = {}) {
    scripted.result = null;
    scripted.models = [];
    scripted.agentFlags = [];
    scripted.queue = turns;
    return respond(ChatCompletionRequest.parse({
      model, stream, ...(withTools ? { tools } : {}),
      messages: [{ role: "user", content: `hello ${Math.random()}` }],
    }));
  }

  it.each(["gpt-6.2", "claude-opus"])("retries a progress-only turn for the gated %s tone without an agent (#215)", async (model) => {
    const res = await send(model, {
      turns: [{ ...PROGRESS_ONLY, turnState: "Failed" }, { fullText: "Recovered" }],
    });
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.content).toBe("Recovered");
    expect(scripted.agentFlags).toEqual([false, false]);
    expect(scripted.texts.at(-1)).toBe("Please continue.");
  });

  it("stops after one turn over StreamHub's default scenario, says what to set, and doesn't start the throttle backoff", async () => {
    process.env.M365_TRANSPORT = "streamhub";
    for (let i = 0; i < 3; i++) {
      const res = await send("gpt-5.5");
      expect(res.status).toBe(502);
      const err = (await res.json()).error;
      expect(err.code).toBe("scenario_not_served");
      expect(err.message).toContain("under the officeweb scenario over StreamHub");
      expect(err.message).toContain("M365_SCENARIO=OfficeWebIncludedCopilot");
      expect(scripted.models).toEqual(["gpt-5.5"]);
    }
    expect(scripted.refreshAgents).toBe(0);
    expect(isDegradationBackoff()).toBe(false);
  });

  it("…a tool request over StreamHub too, which never carries the agent there", async () => {
    process.env.M365_TRANSPORT = "streamhub";
    const res = await send("gpt-5.5", { withTools: true });
    expect((await res.json()).error.code).toBe("scenario_not_served");
    expect(scripted.agentFlags).toEqual([false]);
  });

  it("streams it as an error chunk", async () => {
    process.env.M365_TRANSPORT = "streamhub";
    const res = await send("m365-copilot", { stream: true });
    expect(res.status).toBe(200);
    const raw = await res.text();
    const chunks = raw.split("\n").filter((l) => l.startsWith("data: ") && l !== "data: [DONE]").map((l) => JSON.parse(l.slice(6)));
    expect(chunks.find((c) => c.error)?.error.code).toBe("scenario_not_served");
    expect(scripted.models).toEqual(["m365-copilot"]);
  });

  it("does the same over Chathub when M365_SCENARIO names a scenario other than the included one", async () => {
    process.env.M365_SCENARIO = "OfficeWebPaidCopilot";
    const err = (await (await send("gpt-5.6")).json()).error;
    expect(err.code).toBe("scenario_not_served");
    expect(err.message).toContain("under the OfficeWebPaidCopilot scenario over Chathub");
    expect(scripted.models).toEqual(["gpt-5.6"]);
  });

  it("keeps the empty-reply retries under the included scenario, and re-checks no agent for an agent-less request", async () => {
    for (let i = 0; i < 3; i++) {
      const res = await send("gpt-5.5");
      expect((await res.json()).error.type).toBe("upstream_empty_response");
      expect(scripted.models).toHaveLength(3);
    }
    expect(scripted.refreshAgents).toBe(0);
    // The control: on this path three empty conversations do start the backoff.
    expect(isDegradationBackoff()).toBe(true);
  });

  it("leaves a request that carries the agent on the empty-reply path, with its one agent re-check", async () => {
    process.env.M365_SCENARIO = "officeweb";
    const res = await send("gpt-5.5", { withTools: true });
    expect((await res.json()).error.type).toBe("upstream_empty_response");
    expect(scripted.agentFlags).toEqual([true, true, true]);
    expect(scripted.refreshAgents).toBe(1);
  });
});

describe("Priority access (Opus 5.5, Sonnet 5.5): OutOfCredits, remembering it, metering, the opt-in fallback (#18)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const WEEKLY = "You\u2019ve used your available priority access to the Opus model for the week. You can choose another available model or wait until Monday to use the Opus model again.";
  const REFUSAL = { fullText: WEEKLY, result: { value: "OutOfCredits", message: WEEKLY } };
  const CALL = { fullText: "```bash\nls\n```", metering: { ClaudeOpusQueryDaily: 12, ClaudeOpusQuery75: 30 } };

  async function send(model = "claude-opus", content = `list files ${Math.random()}`, stream = false) {
    scripted.result = null;
    scripted.texts = [];
    scripted.models = [];
    scripted.agentFlags = [];
    scripted.newConversations = 0;
    const body = ChatCompletionRequest.parse({
      model, stream, tools,
      messages: [{ role: "system", content: "sys" }, { role: "user", content }],
    });
    return handleChatCompletion(body, pool);
  }
  let pool = new SessionPool();

  afterEach(() => {
    resetPriorityAccessState();
    scripted.queue = [];
    delete process.env.M365_OPUS_FALLBACK_MODEL;
    delete process.env.M365_SONNET_FALLBACK_MODEL;
    pool = new SessionPool();
  });

  it("surfaces the Opus allowances left in usage", async () => {
    scripted.queue = [CALL];
    const res = await send();
    const usage = (await res.json()).usage;
    expect(usage.x_m365_opus_daily_remaining).toBe(12);
    expect(usage.x_m365_opus_weekly_remaining).toBe(30);
  });

  it("429s an OutOfCredits turn with the weekly reset", async () => {
    scripted.queue = [REFUSAL];
    const res = await send();
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err.code).toBe("priority_access_exhausted");
    expect(err.param).toBe("week");
    expect(Number(res.headers.get("Retry-After"))).toBeGreaterThan(0);
  });

  it("reports the account's daily turns left in usage", async () => {
    scripted.queue = [{ ...CALL, metering: { ...CALL.metering, TotalTurnUsageDaily: 7 } }];
    const usage = (await (await send()).json()).usage;
    expect(usage.x_m365_total_turns_daily_remaining).toBe(7);
  });

  it("429s the daily turn limit once for the whole account, with no fallback model", async () => {
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    const LIMIT = "You\u2019ve used your daily chat limit. Please try again tomorrow.";
    scripted.queue = [{ fullText: LIMIT, result: { value: "OutOfCredits", message: LIMIT, errorCode: "TotalTurnDailyQuotaExhausted" } }];
    const res = await send();
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err.code).toBe("daily_turn_quota_exhausted");
    expect(Number(res.headers.get("Retry-After"))).toBeGreaterThan(0);
    expect(scripted.models).toEqual(["claude-opus"]); // no fallback turn
    // Every chat model is refused alike, so the next request on another model stays local.
    const next = await send("gpt-5.5", "another task");
    expect(next.status).toBe(429);
    expect((await next.json()).error.code).toBe("daily_turn_quota_exhausted");
    expect(scripted.models).toEqual([]);
  });

  it("doesn't take an answer that quotes the daily-limit refusal for the refusal", async () => {
    const LIMIT = "You\u2019ve used your daily chat limit. Please try again tomorrow.";
    const quoting = "```bash\necho \"" + LIMIT + "\"\n```";
    scripted.queue = [{ fullText: quoting, result: { value: "Success", message: quoting } }, CALL];
    const res = await send("gpt-5.5");
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.tool_calls).toHaveLength(1);
    // Nothing was remembered: the next request still reaches M365.
    const next = await send("gpt-5.5", "another task");
    expect(next.status).toBe(200);
    expect(scripted.models).toEqual(["gpt-5.5"]);
  });

  it("then answers later metered Opus requests itself, without an M365 turn", async () => {
    scripted.queue = [REFUSAL];
    await send();
    const res = await send("claude-opus", "another task");
    expect(res.status).toBe(429);
    expect(scripted.models).toEqual([]); // nothing sent upstream
    // Opus 4.8 isn't metered, so it is unaffected.
    scripted.queue = [CALL];
    expect((await send("claude-opus-4.8", "third task")).status).toBe(200);
    expect(scripted.models).toEqual(["claude-opus-4.8"]);
  });

  it("with M365_OPUS_FALLBACK_MODEL, re-sends the whole request to it in a fresh conversation", async () => {
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    scripted.queue = [REFUSAL, { fullText: "```bash\nls\n```" }];
    const res = await send();
    expect(res.status).toBe(200);
    const json = await res.json();
    expect(json.choices[0].message.tool_calls).toHaveLength(1);
    expect(json.model).toBe("claude-opus-4.8"); // says who answered
    expect(scripted.models).toEqual(["claude-opus", "claude-opus-4.8"]);
    expect(scripted.newConversations).toBe(1);
    expect(scripted.agentFlags).toEqual([true, true]);
    expect(scripted.texts[1]).toContain("list files"); // the whole request, not a delta
  });

  it("…and routes the next requests straight to the fallback until the reset", async () => {
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    scripted.queue = [REFUSAL, { fullText: "```bash\nls\n```" }];
    await send();
    scripted.queue = [{ fullText: "```bash\npwd\n```" }];
    const res = await send("claude-opus", "another task");
    expect(res.status).toBe(200);
    expect(scripted.models).toEqual(["claude-opus-4.8"]);
  });

  it("starts a fresh conversation when an ongoing Opus 5.5 conversation moves to the fallback", async () => {
    scripted.queue = [CALL];
    await send("claude-opus", "long task");          // turn 1 served by Opus 5.5
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    scripted.queue = [REFUSAL, { fullText: "Done." }];
    // the client continues the same conversation with a tool result
    scripted.texts = []; scripted.models = []; scripted.newConversations = 0;
    const body = ChatCompletionRequest.parse({
      model: "claude-opus", stream: false, tools,
      messages: [
        { role: "system", content: "sys" }, { role: "user", content: "long task" },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ],
    });
    const res = await handleChatCompletion(body, pool);
    expect(res.status).toBe(200);
    expect(scripted.models).toEqual(["claude-opus", "claude-opus-4.8"]);
    expect(scripted.texts[1]).toContain("long task");   // full history for the new model
    expect(scripted.texts[1]).toContain("a.txt");
  });

  it("never falls back for an unmetered model's refusal text", async () => {
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    scripted.queue = [{ fullText: WEEKLY }];
    const res = await send("gpt-5.5-think-deeper");
    expect(res.status).toBe(429);
    expect(scripted.models).toEqual(["gpt-5.5-think-deeper"]);
  });

  it("falls back on the streaming path too, without leaking the refusal", async () => {
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    scripted.queue = [REFUSAL, { fullText: "Hello from 4.8" }];
    scripted.result = null; scripted.models = [];
    const body = ChatCompletionRequest.parse({ model: "claude-opus", stream: true, messages: [{ role: "user", content: `hi ${Math.random()}` }] });
    const res = await handleChatCompletion(body, pool);
    const text = await res.text();
    expect(text).toContain("Hello from 4.8");
    const chunks = text.split("\n").filter(line => line.startsWith("data: {")).map(line => JSON.parse(line.slice(6)));
    expect(chunks[0].model).toBe("claude-opus");
    expect(chunks.find(c => c.choices[0]?.delta.content)?.model).toBe("claude-opus-4.8");
    expect(chunks.at(-1).model).toBe("claude-opus-4.8");
    expect(text).not.toContain("priority access");
    expect(scripted.models).toEqual(["claude-opus", "claude-opus-4.8"]);
  });

  // Sonnet 5.5 has a budget of its own (§26): ClaudeSonnet55QueryDaily/Weekly.
  const SONNET_DAILY = "You\u2019ve used your available priority access to the Sonnet model for today. You can choose another available model or wait until tomorrow to use the Sonnet model again.";
  const SONNET_REFUSAL = { fullText: SONNET_DAILY, result: { value: "OutOfCredits", message: SONNET_DAILY } };

  it("surfaces Sonnet 5.5's allowances in usage, next to Opus's", async () => {
    scripted.queue = [{ fullText: "```bash\nls\n```", metering: { ClaudeOpusQueryDaily: 12, ClaudeOpusQuery75: 30, ClaudeSonnet55QueryDaily: 79, ClaudeSonnet55QueryWeekly: 149 } }];
    const usage = (await (await send("claude-sonnet-5.5")).json()).usage;
    expect(usage.x_m365_sonnet55_daily_remaining).toBe(79);
    expect(usage.x_m365_sonnet55_weekly_remaining).toBe(149);
    expect(usage.x_m365_opus_daily_remaining).toBe(12);
  });

  it("surfaces GPT-6.1 Sol's and GPT-6.2 Sol's allowances in usage when the map has them (§27 F67, §45 F121)", async () => {
    scripted.queue = [{
      fullText: "```bash\nls\n```",
      metering: {
        GPT61SolQueryDaily: 34, GPT61SolQueryDailyWord: 40, GPT61SolQueryWeekly: 69, GPT61SolQueryWeeklyWord: 75,
        GPT62SolQueryDaily: 39, GPT62SolQueryDailyWord: 40, GPT62SolQueryWeekly: 71, GPT62SolQueryWeeklyWord: 75,
      },
    }];
    const usage = (await (await send("gpt-6.2-sol")).json()).usage;
    expect(usage.x_m365_gpt61sol_daily_remaining).toBe(34);
    expect(usage.x_m365_gpt61sol_weekly_remaining).toBe(69);
    expect(usage.x_m365_gpt62sol_daily_remaining).toBe(39);
    expect(usage.x_m365_gpt62sol_weekly_remaining).toBe(71);
    expect(Object.keys(usage).filter((k) => k.includes("word"))).toEqual([]); // the map's `…Word` keys are Word's agent's
    expect(usage.x_m365_opus_daily_remaining).toBeUndefined();
    expect(usage.x_m365_gpt63astra_daily_remaining).toBeUndefined();
  });

  it("reports GPT-6.3 Astra's allowances in usage when the map has them (§70 F196)", async () => {
    // Both keys at 0, as a non-premium account's map had them on 2026-12-14.
    scripted.queue = [{ fullText: "```bash\nls\n```", metering: { GPT63AstraQueryDaily: 0, GPT63AstraQueryWeekly: 0 } }];
    const usage = (await (await send("gpt-6.3-astra")).json()).usage;
    expect(usage.x_m365_gpt63astra_daily_remaining).toBe(0);
    expect(usage.x_m365_gpt63astra_weekly_remaining).toBe(0);
    expect(usage.x_m365_gpt62sol_daily_remaining).toBeUndefined();
  });

  it("keeps the Sonnet 5.5 and Opus walls apart", async () => {
    scripted.queue = [SONNET_REFUSAL];
    const res = await send("claude-sonnet-5.5");
    expect(res.status).toBe(429);
    expect((await res.json()).error.param).toBe("day");
    // Sonnet 5.5 is answered locally until the reset…
    expect((await send("claude-sonnet-5.5", "another task")).status).toBe(429);
    expect(scripted.models).toEqual([]);
    // …while Opus 5.5, Sonnet 5 and Sonnet 4.6 still go upstream.
    for (const model of ["claude-opus", "claude-sonnet-5", "claude-sonnet"]) {
      scripted.queue = [CALL];
      expect((await send(model, `task for ${model}`)).status).toBe(200);
      expect(scripted.models).toEqual([model]);
    }
  });

  it("with M365_SONNET_FALLBACK_MODEL, re-sends a Sonnet 5.5 request to it", async () => {
    process.env.M365_SONNET_FALLBACK_MODEL = "claude-sonnet-5";
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8"; // the other budget's, unused here
    scripted.queue = [SONNET_REFUSAL, { fullText: "```bash\nls\n```" }];
    const res = await send("claude-sonnet-5.5");
    expect(res.status).toBe(200);
    expect((await res.json()).model).toBe("claude-sonnet-5");
    expect(scripted.models).toEqual(["claude-sonnet-5.5", "claude-sonnet-5"]);
    expect(scripted.agentFlags).toEqual([false, false]);
  });

  it("remembers an unexpected OutOfCredits under that model alone", async () => {
    scripted.queue = [{ fullText: "Out of credits.", result: { value: "OutOfCredits", message: "Out of credits." } }];
    expect((await send("gpt-6-sol")).status).toBe(429);
    expect((await send("gpt-6-sol", "again")).status).toBe(429);
    expect(scripted.models).toEqual([]);
    scripted.queue = [CALL];
    expect((await send("claude-opus", "opus task")).status).toBe(200);
  });
});

describe("image input (#39)", () => {
  const PNG = "data:image/png;base64,iVBORw0KGgo=";
  const tools = [{ type: "function", function: { name: "read", parameters: { type: "object", properties: { path: { type: "string" } } } } }];

  it("sends a read image with the turn that carries its tool result, and only that turn", async () => {
    scripted.result = null;
    scripted.texts = [];
    scripted.images = [];
    scripted.queue = [{ fullText: "```read\npath: chart.png\n```" }, { fullText: "The title is Lot 7." }];
    const pool = new SessionPool();
    const messages: any[] = [{ role: "user", content: `what does chart.png say? ${Math.random()}` }];
    const ask = async () => (await (await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream: false, tools, messages }), pool)).json()).choices[0].message;
    const call = (await ask()).tool_calls[0];
    // pi's shape for a model with image input: the tool result, then the image in a user message.
    messages.push({ role: "assistant", content: null, tool_calls: [call] });
    messages.push({ role: "tool", tool_call_id: call.id, content: "Read image file [image/png]" });
    messages.push({ role: "user", content: [{ type: "text", text: "Attached image(s) from tool result:" }, { type: "image_url", image_url: { url: PNG } }] });
    expect((await ask()).content).toBe("The title is Lot 7.");
    expect(scripted.images).toEqual([[], [PNG]]);
    expect(scripted.texts[1]).toContain("Attached image(s) from tool result:");
    scripted.queue = [];
  });

  it("sends the images of the whole history with a full prompt", async () => {
    scripted.result = null;
    scripted.images = [];
    scripted.queue = [{ fullText: "A red square." }];
    const body = ChatCompletionRequest.parse({
      model: "gpt-5.6-think-deeper", stream: false,
      messages: [{ role: "user", content: [{ type: "text", text: `what is this? ${Math.random()}` }, { type: "image_url", image_url: { url: PNG, detail: "auto" } }] }],
    });
    await handleChatCompletion(body, new SessionPool());
    expect(scripted.images).toEqual([[PNG]]);
    scripted.queue = [];
  });

  it("sends a document file part along with the images, its name folded into the data URL", async () => {
    scripted.result = null;
    scripted.images = [];
    scripted.queue = [{ fullText: "Revision C." }];
    const body = ChatCompletionRequest.parse({
      model: "gpt-5.6-think-deeper", stream: false,
      messages: [{ role: "user", content: [
        { type: "text", text: `what revision? ${Math.random()}` },
        { type: "file", file: { filename: "spec.pdf", file_data: "data:application/pdf;base64,JVBERi0=" } },
      ] }],
    });
    await handleChatCompletion(body, new SessionPool());
    expect(scripted.images).toEqual([["data:application/pdf;name=spec.pdf;base64,JVBERi0="]]);
    scripted.queue = [];
  });
});

describe("stopping a turn that writes its own <tool_response> (early stop)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  // A call, then the model's own result and the rest of an invented session:
  // a short tail (~500 chars, the usual kind) and a runaway (~3,700).
  const head = ["```bash\nls\n```\n\n", "<tool_res", "ponse>\nconfig.json\n</tool_response>\n\n"];
  const steps = (n: number) => Array.from({ length: n }, (_, i) => `invented step ${i}\n`);
  const short = [...head, ...steps(30)];
  const runaway = [...head, ...steps(200)];
  const tagAt = head[0].length;

  /** How many deltas have streamed once the tail is `after` chars past the tag. */
  function deltasUntil(deltas: string[], after: number): number {
    let n = 0, len = 0;
    while (len - tagAt < after) len += deltas[n++].length;
    return n;
  }

  /** One tool request whose upstream turns each send `deltas`. With `answers`, only the first turn does, and
   *  the turns after it send those texts in order. */
  async function toolTurn(deltas: string[], withTools = true, env: Record<string, string> = {}, answers: string[] = []): Promise<any> {
    scripted.result = null;
    scripted.queue = answers.length ? [{ fullText: deltas.join(""), deltas }, ...answers.map((fullText) => ({ fullText }))] : [];
    scripted.deltas = deltas;
    scripted.fullText = undefined;
    scripted.liveFullText = true;
    Object.assign(process.env, env);
    try {
      const res = await respond(ChatCompletionRequest.parse({
        model: "claude-sonnet", stream: false, messages: [{ role: "user", content: `stop ${Math.random()}` }],
        ...(withTools ? { tools } : {}),
      }));
      return (await res.json()).choices[0].message;
    } finally {
      for (const k of Object.keys(env)) delete process.env[k];
      scripted.liveFullText = false;
      scripted.deltas = [];
      scripted.queue = [];
    }
  }

  it("lets a short invented tail run to its end, then cuts it and runs the call", async () => {
    const msg = await toolTurn(short);
    expect(scripted.signals.at(-1)?.aborted).toBe(false);
    expect(scripted.stoppedAfter).toBeNull();
    expect(msg.tool_calls).toHaveLength(1);
    expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
    expect(msg.content ?? "").not.toContain("invented step");
  });

  it("stops a runaway once its tail is 2,000 chars past the tag, and runs the call", async () => {
    const msg = await toolTurn(runaway);
    const n = deltasUntil(runaway, 2000);
    expect(n).toBeLessThan(runaway.length);
    expect(scripted.signals.at(-1)?.aborted).toBe(true);
    expect(scripted.stoppedAfter).toBe(n);
    expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
  });

  async function readSseMessage(response: Response) {
    const chunks = (await response.text()).split("\n")
      .filter((line) => line.startsWith("data: ") && line !== "data: [DONE]")
      .map((line) => JSON.parse(line.slice(6)));
    expect(chunks.some((chunk) => chunk.error)).toBe(false);
    const deltas = chunks.map((chunk) => chunk.choices?.[0]?.delta).filter(Boolean);
    return {
      content: deltas.map((delta) => delta.content ?? "").join("") || null,
      tool_calls: deltas.flatMap((delta) => delta.tool_calls ?? []),
    };
  }

  it.each([
    ["prose mention", "Results use <tool_response>.\n\n", false],
    ["prose mention", "Results use <tool_response>.\n\n", true],
    ["fenced example", "```text\n<tool_response>example</tool_response>\n```\n\n", false],
    ["fenced example", "```text\n<tool_response>example</tool_response>\n```\n\n", true],
  ] as const)(
    "stops early and sends the fabricated-result note on the next request after an earlier %s (stream=%s)",
    async (_label, prefix, stream) => {
      const pool = new SessionPool();
      const messages: any[] = [{ role: "user", content: `stop-note ${Math.random()}` }];
      const deltas = [prefix, ...runaway];
      scripted.result = null;
      scripted.deltas = [];
      scripted.fullText = undefined;
      scripted.liveFullText = true;
      scripted.queue = [{ fullText: deltas.join(""), deltas }, { fullText: "Done." }];
      try {
        const res = await handleChatCompletion(
          ChatCompletionRequest.parse({ model: "claude-sonnet", stream, tools, messages }),
          pool,
        );
        const first = stream ? await readSseMessage(res) : (await res.json()).choices[0].message;
        expect(scripted.signals.at(-1)?.aborted).toBe(true);
        expect(scripted.stoppedAfter).toBe(1 + deltasUntil(runaway, 2000));
        expect(first.tool_calls).toHaveLength(1);
        expect(JSON.parse(first.tool_calls[0].function.arguments).command).toBe("ls");

        messages.push({ role: "assistant", content: first.content ?? null, tool_calls: [{ id: first.tool_calls[0].id, type: "function", function: first.tool_calls[0].function }] });
        messages.push({ role: "tool", tool_call_id: first.tool_calls[0].id, content: "a.txt" });
        await handleChatCompletion(
          ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages }),
          pool,
        );
        expect(scripted.texts.at(-1)?.startsWith(
          "(Note: only the first tool call in your previous reply was actually run. Everything you wrote after it, including the <tool_response> you wrote yourself, did not happen. Here is the real output of that first call:)",
        )).toBe(true);
      } finally {
        scripted.liveFullText = false;
        scripted.queue = [];
      }
    },
  );

  it("stops at the tag itself under M365_EARLY_STOP_AFTER=0, even split across deltas", async () => {
    const msg = await toolTurn(short, true, { M365_EARLY_STOP_AFTER: "0" });
    expect(scripted.signals.at(-1)?.aborted).toBe(true);
    expect(scripted.stoppedAfter).toBe(3); // the tag completes in the third delta
    expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
  });

  it("honours another M365_EARLY_STOP_AFTER", async () => {
    await toolTurn(short, true, { M365_EARLY_STOP_AFTER: "100" });
    expect(scripted.stoppedAfter).toBe(deltasUntil(short, 100));
  });

  it("lets an answer run on that quotes a call and its result in a sample of its reply block (hyp §69 F194)", async () => {
    // At the tag the block has one bare fence, the sample's opening one, and for the count it has ended there:
    // the example is a call ahead of the tag. Once the sample's closing fence has arrived, the tag is inside the
    // block. Words on the opening line: without the reply tool no call stands ahead of the tag.
    const answer = ["```reply Here is how it looks\n```\n```bash\nls\n```\n", "<tool_res", "ponse>\nconfig.json\n</tool_response>\n```\n", ...steps(200), "That is all.\n```"];
    const msg = await toolTurn(answer, true, { M365_INJECT_REPLY_TOOL: "1" });
    expect(scripted.signals.at(-1)?.aborted).toBe(false);
    expect(scripted.stoppedAfter).toBeNull();
    expect(msg.tool_calls ?? []).toHaveLength(0);
    expect(msg.content).toContain("invented step 199");
    expect(msg.content.endsWith("That is all.")).toBe(true);
    // A call of the model's after a block, and its own result: stopped 2,000 characters past the tag, as without the tool.
    const ran = ["```reply\nI'll list the files.\n```\n\n", ...runaway];
    const stopped = await toolTurn(ran, true, { M365_INJECT_REPLY_TOOL: "1" });
    expect(scripted.signals.at(-1)?.aborted).toBe(true);
    expect(scripted.stoppedAfter).toBe(deltasUntil(runaway, 2000) + 1);
    expect(JSON.parse(stopped.tool_calls[0].function.arguments).command).toBe("ls");
  });

  it("stops a session whose invented results stand in reply blocks where a request without the option is stopped (hyp §69 F194)", async () => {
    // Each call is followed by a block that holds its invented result. For the count, the tag of a block that
    // closed is no stop sequence, and the tag of the block that is still open is one: the place is a later tag
    // each time a block closes, so the turn would never be 2,000 characters past it. The earlier place of the
    // two readings is the first tag, where the reading without the reply tool has a call ahead of it.
    const unit = "```bash\nls\n```\n```reply\n<tool_response>\nout\n</tool_response>\nComment on the output here.\n```\n";
    const session = unit.repeat(120).match(/[\s\S]{1,7}/g)!;
    const first = unit.indexOf("<tool_response>");
    let n = 0, len = 0;
    while (len - first < 2000) len += session[n++].length;
    expect(n).toBeLessThan(session.length);
    const msg = await toolTurn(session, true, { M365_INJECT_REPLY_TOOL: "1" });
    expect(scripted.signals.at(-1)?.aborted).toBe(true);
    expect(scripted.stoppedAfter).toBe(n);
    expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
    // The same session without the option stops at the same place.
    await toolTurn(session);
    expect(scripted.stoppedAfter).toBe(n);
  });

  describe("a tool block that reads two ways beside a ```reply block (hyp §69 F194)", () => {
    // A block, the call directly after it and a bare fence: the count takes the call for the text of a block
    // that never closed, and without the reply tool it is a call, after which the tag is a stop sequence.
    const twoWays = ["```reply\nI'll list the files.\n```\n```bash\nls\n```\n```\n", "<tool_res", "ponse>\nconfig.json\n</tool_response>\n\n", ...steps(200)];
    const stopsAfter = (() => {
      let n = 0, len = 0;
      while (len - twoWays[0].length < 2000) len += twoWays[n++].length;
      return n;
    })();

    it("stops the turn where the reply can't be asked about, and reads it as without the reply tool", async () => {
      const msg = await toolTurn(twoWays, true, { M365_INJECT_REPLY_TOOL: "1", M365_NO_FENCE_RETRY: "1" });
      expect(stopsAfter).toBeLessThan(twoWays.length);
      expect(scripted.signals.at(-1)?.aborted).toBe(true);
      expect(scripted.stoppedAfter).toBe(stopsAfter);
      expect(msg.tool_calls).toHaveLength(1);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
    });

    it("stops the turn where the reply is asked about too, and then asks", async () => {
      // Without the reply tool this turn is stopped 2,000 characters after the tag, and so it is with the
      // tool: read with the count alone, the turn would run to its end. The fake model answers the question
      // with the same reply: read as without the reply tool, it is a call.
      const turns = scripted.texts.length;
      const msg = await toolTurn(twoWays, true, { M365_INJECT_REPLY_TOOL: "1" });
      expect(scripted.texts.length - turns).toBe(2);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(scripted.signals.at(-2)?.aborted).toBe(true);
      expect(scripted.signals.at(-1)?.aborted).toBe(true);
      expect(scripted.stoppedAfter).toBe(stopsAfter);
      expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
      expect(msg.content).toBe("I'll list the files.");
    });

    // An answer whose sample between bare fences holds a tool block, and that quotes a <tool_response> after
    // it: the fence lines of the call above. Without the reply tool such a turn is stopped too, and the example is
    // passed on as a call.
    const quoting = (tail: number) => ["```reply\nA call looks like this:\n```\n```bash\nls\n```\n```\nand its result comes back as\n", "<tool_res", "ponse>\nconfig.json\n</tool_response>\n\n", ...steps(tail), "That is all.\n```"];
    const NO_CALL = "I didn't mean to run anything: that block is a part of my answer.";

    it("stops an answer that quotes the tag after an example, asks, and passes on what arrived of it", async () => {
      const answer = quoting(200);
      const turns = scripted.texts.length;
      const msg = await toolTurn(answer, true, { M365_INJECT_REPLY_TOOL: "1" }, [NO_CALL]);
      expect(scripted.texts.length - turns).toBe(2);
      expect(scripted.texts.at(-1)).toContain("it could be a call, or a part of the text in your ```reply block");
      expect(scripted.signals.at(-2)?.aborted).toBe(true);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      // The answer as far as it had arrived when the turn was stopped: 2,000 characters after the tag.
      expect(msg.content.startsWith("A call looks like this:\n```\n```bash\nls\n```\n```\nand its result comes back as\n<tool_response>\nconfig.json")).toBe(true);
      expect(msg.content).toContain("invented step 100");
      expect(msg.content).not.toContain("That is all.");
      expect(msg.content).not.toContain(NO_CALL);
    });

    it("lets such an answer run to its end when less than 2,000 characters follow the tag, and passes all of it on", async () => {
      const answer = quoting(30);
      const turns = scripted.texts.length;
      const msg = await toolTurn(answer, true, { M365_INJECT_REPLY_TOOL: "1" }, [NO_CALL]);
      expect(scripted.texts.length - turns).toBe(2);
      expect(scripted.signals.at(-2)?.aborted).toBe(false);
      expect(msg.tool_calls ?? []).toHaveLength(0);
      expect(msg.content).toBe(answer.join("").slice("```reply\n".length, -"\n```".length));
    });
  });

  it("doesn't stop for a tag that follows prose rather than a call", async () => {
    const msg = await toolTurn(["I can't run tools here. A result would look like ", "<tool_response>…</tool_response>", " and so on."], true, { M365_EARLY_STOP_AFTER: "0" });
    expect(scripted.signals.at(-1)?.aborted ?? false).toBe(false);
    expect(scripted.stoppedAfter).toBeNull();
    expect(msg.tool_calls ?? []).toHaveLength(0);
  });

  it("leaves a request without tools alone", async () => {
    await toolTurn(runaway, false);
    expect(scripted.signals.at(-1)).toBeUndefined();
    expect(scripted.stoppedAfter).toBeNull();
  });

  it("waits for the turn to end under M365_NO_EARLY_STOP=1, and still cuts the invented tail", async () => {
    const msg = await toolTurn(runaway, true, { M365_NO_EARLY_STOP: "1" });
    expect(scripted.signals.at(-1)?.aborted ?? false).toBe(false);
    expect(scripted.stoppedAfter).toBeNull();
    expect(JSON.parse(msg.tool_calls[0].function.arguments).command).toBe("ls");
  });
});

describe("Claude Code and Codex behind copilot-api", () => {
  const CLAUDE_CODE_UA = "claude-cli/2.1.286 (external, sdk-cli)";
  const bashTool = [{ type: "function", function: { name: "Bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];

  /** One streaming request; returns the content text, the error chunks and the finish reason. */
  async function streamAs(userAgent: string, prompt: string) {
    const body = ChatCompletionRequest.parse({
      model: "claude-sonnet", stream: true, messages: [{ role: "user", content: prompt }],
    });
    const res = await handleChatCompletion(body, new SessionPool(), { userAgent });
    expect(res.status).toBe(200);
    let content = "";
    const errors: any[] = [];
    let finish: string | null = null;
    for (const line of (await res.text()).split("\n")) {
      if (!line.startsWith("data: ") || line === "data: [DONE]") continue;
      const chunk = JSON.parse(line.slice(6));
      if (chunk.error) errors.push(chunk.error);
      content += chunk.choices?.[0]?.delta?.content ?? "";
      finish = chunk.choices?.[0]?.finish_reason ?? finish;
    }
    return { content, errors, finish };
  }

  it("ends a failed streaming turn with the reason as text, so the harness doesn't retry it", async () => {
    scripted.queue = [];
    scripted.deltas = [];
    scripted.fullText = "";
    scripted.result = { value: "Throttled", errorCode: "PerUserThrottled", message: "Try again later." };
    const { content, errors, finish } = await streamAs(CLAUDE_CODE_UA, "throttled for the harness");
    scripted.result = null;
    expect(errors).toHaveLength(0);
    expect(content).toContain("[m365-proxy: m365_throttled]");
    expect(content).toContain("Try again later.");
    expect(finish).toBe("stop");
  });

  it("keeps the error chunk for other clients", async () => {
    scripted.queue = [];
    scripted.deltas = [];
    scripted.fullText = "";
    scripted.result = { value: "Throttled", errorCode: "PerUserThrottled", message: "Try again later." };
    const { content, errors } = await streamAs("OpenAI/JS 5.1.0", "throttled for pi");
    scripted.result = null;
    expect(content).toBe("");
    expect(errors).toHaveLength(1);
    expect(errors[0].code).toBe("m365_throttled");
  });

  it("sends keepalive chunks while the turn is silent, and the reason as the very last chunk", async () => {
    scripted.queue = [];
    scripted.deltas = [];
    scripted.fullText = "";
    scripted.result = { value: "Throttled", errorCode: "PerUserThrottled", message: "Try again later." };
    let release!: () => void;
    scripted.gate = new Promise<void>((r) => { release = r; });
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout", "setInterval", "clearInterval"] });
    try {
      const body = ChatCompletionRequest.parse({
        model: "claude-sonnet", stream: true, messages: [{ role: "user", content: "silent, then throttled" }],
      });
      const pending = handleChatCompletion(body, new SessionPool(), { userAgent: CLAUDE_CODE_UA }).then((res) => res.text());
      await vi.advanceTimersByTimeAsync(31_000);
      release();
      const chunks = (await pending).split("\n")
        .filter((l) => l.startsWith("data: ") && l !== "data: [DONE]")
        .map((l) => JSON.parse(l.slice(6)));
      const beats = chunks.filter((c) => c.choices?.[0]?.finish_reason === null && Object.keys(c.choices[0].delta ?? {}).length === 0);
      expect(beats.length).toBeGreaterThanOrEqual(2);
      expect(chunks.some((c) => c.error)).toBe(false);
      // The keepalive stops before the reason goes out: nothing follows the finish chunk.
      expect(chunks.at(-2).choices[0].delta.content).toContain("[m365-proxy: m365_throttled]");
      expect(chunks.at(-1).choices[0].finish_reason).toBe("stop");
    } finally {
      vi.useRealTimers();
      scripted.gate = null;
      scripted.result = null;
    }
  });

  it("gives two sessions that open with the same message their own conversations (prompt_cache_key)", async () => {
    const pool = new SessionPool();
    const opener = { role: "user", content: "same first message" };
    const ask = (key: string, messages: unknown[]) => handleChatCompletion(ChatCompletionRequest.parse({
      model: "claude-sonnet", prompt_cache_key: key, messages,
    }), pool);
    scripted.queue = [{ fullText: "one" }, { fullText: "two" }, { fullText: "three" }];
    scripted.texts = [];
    servedBy.length = 0;
    scripted.newConversations = 0;
    await ask("session-a", [opener]);
    await ask("session-b", [opener]);
    // Session a carries on in its own conversation, as a delta: keyed on the opener
    // alone, b's request would have rotated a's conversation and a's delta gone there.
    await ask("session-a", [opener, { role: "assistant", content: "one" }, { role: "user", content: "and then?" }]);
    scripted.queue = [];
    expect(pool.size).toBe(2);
    expect(scripted.texts[1]).toContain("same first message");
    expect(scripted.texts[2]).toContain("and then?");
    expect(scripted.texts[2]).not.toContain("same first message");
    expect(servedBy[1]).not.toBe(servedBy[0]);
    expect(servedBy[2]).toBe(servedBy[0]);
    expect(scripted.newConversations).toBe(0);
  });

  it("keeps subagents sharing both prompt_cache_key and the same opener in their own conversations (§52 F153)", async () => {
    const pool = new SessionPool();
    const opener = { role: "user", content: "audit module" };
    const ask = (messages: unknown[]) => handleChatCompletion(ChatCompletionRequest.parse({
      model: "claude-sonnet", prompt_cache_key: "parent-session", messages,
    }), pool);
    scripted.queue = [{ fullText: "sub-a" }, { fullText: "sub-b" }, { fullText: "done-a" }, { fullText: "done-b" }];
    scripted.texts = [];
    servedBy.length = 0;
    await ask([opener]);
    await ask([opener]);
    await ask([opener, { role: "assistant", content: "sub-a" }, { role: "user", content: "next for a" }]);
    await ask([opener, { role: "assistant", content: "sub-b" }, { role: "user", content: "next for b" }]);
    scripted.queue = [];
    expect(pool.size).toBe(2);
    expect(servedBy[1]).not.toBe(servedBy[0]);
    expect(servedBy[2]).toBe(servedBy[0]);
    expect(servedBy[3]).toBe(servedBy[1]);
    expect(scripted.texts[2]).toContain("next for a");
    expect(scripted.texts[3]).toContain("next for b");
  });

  it("drops copilot-api's JavaScript tool tips from the system prompt", async () => {
    scripted.queue = [{ fullText: "```bash\nls\n```" }];
    scripted.texts = [];
    const system = "You are Codex.\n\n# Tool Call Tips\n- Do NOT call `exec_command` directly; that tool does not exist. Use `functions__exec` to run commands instead.";
    const res = await handleChatCompletion(ChatCompletionRequest.parse({
      model: "claude-sonnet", tools: bashTool,
      messages: [{ role: "system", content: system }, { role: "user", content: "list the files, tips test" }],
    }), new SessionPool());
    expect(res.status).toBe(200);
    expect(scripted.texts[0]).toContain("You are Codex.");
    expect(scripted.texts[0]).not.toContain("Tool Call Tips");
    expect(scripted.texts[0]).not.toContain("functions__exec");
  });
});

describe("a PowerShell command that lost a [Type]: to M365's post-processing (§40 F111)", () => {
  // Codex's shell on Windows. Live, `[regex]::Replace(` arrived as `:Replace(`, the
  // edit set its result to nothing, and Set-Content emptied the file (4 of 4).
  const psTool = [{ type: "function", function: { name: "exec_command", description: "Runs a PowerShell command", parameters: { type: "object", properties: { cmd: { type: "string" } }, required: ["cmd"] } } }];
  const damaged = "```powershell\n$c = Get-Content config.json -Raw\n$u = :Replace($c, '3000', '8080')\nSet-Content config.json $u\n```";
  const whole = "```powershell\n$c = Get-Content config.json -Raw\n$u = [System.Text.RegularExpressions.Regex]::Replace($c, '3000', '8080')\nSet-Content config.json $u\n```";
  const ask = () => handleChatCompletion(
    ChatCompletionRequest.parse({ model: "gpt-6.1-sol", stream: false, messages: [{ role: "user", content: "set the port to 8080" }], tools: psTool }),
    new SessionPool(),
  );

  it("doesn't run it: asks once for full type names and passes on the re-sent command", async () => {
    scripted.runs = 0;
    scripted.queue = [{ fullText: damaged }, { fullText: whole }];
    const res = await ask();
    expect(res.status).toBe(200);
    const call = (await res.json()).choices[0].message.tool_calls[0];
    expect(JSON.parse(call.function.arguments).cmd).toContain("[System.Text.RegularExpressions.Regex]::Replace(");
    expect(scripted.runs).toBe(2);
    expect(scripted.texts.at(-1)).toContain("didn't run your last command");
  });

  it("fails closed when the command comes back damaged again", async () => {
    scripted.runs = 0;
    scripted.queue = [{ fullText: damaged }, { fullText: damaged }];
    const res = await ask();
    expect(res.status).toBe(502);
    expect((await res.json()).error.type).toBe("damaged_tool_call");
    expect(scripted.runs).toBe(2);
  });

  it("says beside the re-sent call what the first reply said, not its answer to the proxy (§64 F181)", async () => {
    scripted.queue = [{ fullText: `I'll set the port to 8080.\n\n${damaged}` }, { fullText: `Resending with the full .NET type name.\n\n${whole}` }];
    const res = await ask();
    expect((await res.json()).choices[0].message.content).toBe("I'll set the port to 8080.");
  });

  it("leaves an intact static call alone", async () => {
    scripted.runs = 0;
    scripted.queue = [{ fullText: whole }];
    const res = await ask();
    expect(res.status).toBe(200);
    expect(scripted.runs).toBe(1);
  });
});
describe("a conversation M365 has lost (§46)", () => {
  type Msg = { role: string; content: string };
  const ask = (pool: InstanceType<typeof SessionPool>, messages: Msg[], stream = false) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", stream, messages }), pool);
  const answerOf = async (res: Response) => (await res.json()).choices[0].message.content as string;
  /** The content deltas of a streamed reply, joined. */
  async function streamed(res: Response): Promise<string> {
    const parts: string[] = [];
    for (const line of (await res.text()).split("\n")) {
      if (!line.startsWith("data: ") || line === "data: [DONE]") continue;
      const c = JSON.parse(line.slice(6)).choices?.[0]?.delta?.content;
      if (typeof c === "string") parts.push(c);
    }
    return parts.join("");
  }
  /** A follow-up M365 answers as the conversation's first message: the history is gone. */
  const LOST = { fullText: "I don't see the setup here.", throttle: { current: 1, max: 600 } };

  function reset(...queue: typeof scripted.queue) {
    scripted.result = null;
    scripted.texts = [];
    scripted.newConversations = 0;
    scripted.queue = queue;
  }
  afterEach(() => { scripted.queue = []; vi.useRealTimers(); });

  it("re-sends the whole request in a fresh conversation instead of answering without context", async () => {
    const pool = new SessionPool();
    const opener = `The example is a line field on R^2 ${Math.random()}`;
    reset({ fullText: "Noted." });
    await ask(pool, [{ role: "user", content: opener }]);
    scripted.queue = [LOST, { fullText: "For that example, the normal complex is ..." }];
    const res = await ask(pool, [
      { role: "user", content: opener },
      { role: "assistant", content: "Noted." },
      { role: "user", content: "Write it out for this example" },
    ]);
    expect(await answerOf(res)).toBe("For that example, the normal complex is ...");
    expect(scripted.newConversations).toBe(1);
    expect(scripted.texts).toHaveLength(3);
    expect(scripted.texts[1]).not.toContain(opener); // the delta M365 had no context for
    expect(scripted.texts[2]).toContain(opener); // the whole history, again
    expect(scripted.texts[2]).toContain("Write it out for this example");
  });

  it("stops a streamed reply before any of it reaches the client", async () => {
    const pool = new SessionPool();
    const opener = `The example is a line field on R^2 ${Math.random()}`;
    reset({ fullText: "Noted." });
    await ask(pool, [{ role: "user", content: opener }]);
    scripted.queue = [LOST, { fullText: "For that example, the normal complex is ..." }];
    const res = await ask(pool, [
      { role: "user", content: opener },
      { role: "assistant", content: "Noted." },
      { role: "user", content: "Write it out for this example" },
    ], true);
    expect(await streamed(res)).toBe("For that example, the normal complex is ...");
  });

  it("after losing a long opening, re-sends the history in parts shorter than it, then goes on with deltas (§47)", async () => {
    const pool = new SessionPool();
    const opener = `${"Background for the task. ".repeat(10_000)}${Math.random()}`; // 250k chars
    reset({ fullText: "Noted." });
    const history: Msg[] = [{ role: "user", content: opener }];
    await ask(pool, history);
    // The follow-up finds the history gone. The pool learns the size at once, so
    // the same request re-sends the whole history in a fresh conversation, in
    // turns M365 keeps.
    scripted.queue = [LOST, { fullText: "Answer 2." }];
    history.push({ role: "assistant", content: "Noted." }, { role: "user", content: "Question 2" });
    expect(await answerOf(await ask(pool, history))).toBe("Answer 2.");
    expect(pool.unkeptOpeningChars("claude-sonnet")).toBeGreaterThanOrEqual(250_000);
    expect(scripted.newConversations).toBe(1);
    const replay = scripted.texts.slice(2);
    expect(replay.length).toBeGreaterThan(1);
    for (const t of replay) expect(t.length).toBeLessThanOrEqual(pool.unkeptOpeningChars("claude-sonnet") * 0.75);
    expect(replay[0]).toContain("Background for the task.");
    expect(replay.at(-2)).toContain(opener.slice(-20));
    expect(replay.at(-1)).toContain("Question 2");
    // The conversation opened with a part M365 keeps, so the next request continues it.
    scripted.queue = [{ fullText: "Answer 3." }];
    history.push({ role: "assistant", content: "Answer 2." }, { role: "user", content: "Question 3" });
    expect(await answerOf(await ask(pool, history))).toBe("Answer 3.");
    expect(scripted.texts.at(-1)).not.toContain("Background for the task.");
    expect(scripted.newConversations).toBe(1);
  });

  it("treats a short history's loss as a one-off: the next request continues it", async () => {
    const pool = new SessionPool();
    const opener = `Short background ${Math.random()}`;
    reset({ fullText: "Noted." });
    const history: Msg[] = [{ role: "user", content: opener }];
    await ask(pool, history);
    scripted.queue = [LOST, { fullText: "Answer 2." }];
    history.push({ role: "assistant", content: "Noted." }, { role: "user", content: "Question 2" });
    await ask(pool, history);
    scripted.queue = [{ fullText: "Answer 3." }];
    history.push({ role: "assistant", content: "Answer 2." }, { role: "user", content: "Question 3" });
    await ask(pool, history);
    expect(scripted.texts).toHaveLength(4);
    expect(scripted.texts[3]).not.toContain(opener);
    expect(pool.unkeptOpeningChars("claude-sonnet")).toBe(Infinity);
  });

  it("keeps an idle conversation for 24 hours, not 30 minutes", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date("2026-11-18T12:00:00Z"));
    const pool = new SessionPool();
    const opener = `Background ${Math.random()}`;
    reset({ fullText: "Noted." }, { fullText: "Answer 2." }, { fullText: "Answer 3." });
    const history: Msg[] = [{ role: "user", content: opener }];
    await ask(pool, history);
    vi.setSystemTime(new Date("2026-11-18T15:00:00Z")); // 3 h idle: still the same conversation
    history.push({ role: "assistant", content: "Noted." }, { role: "user", content: "Question 2" });
    await ask(pool, history);
    expect(scripted.texts[1]).not.toContain(opener);
    vi.setSystemTime(new Date("2026-11-19T16:00:00Z")); // 25 h idle: evicted, so the whole history
    history.push({ role: "assistant", content: "Answer 2." }, { role: "user", content: "Question 3" });
    await ask(pool, history);
    expect(scripted.texts[2]).toContain(opener);
  });

  it("doesn't take a whole history sent after a failed request for a lost conversation", async () => {
    const pool = new SessionPool();
    const opener = `${"Background for the task. ".repeat(10_000)}${Math.random()}`; // 250k chars
    // M365 rejects the turn outright, so it never stores it, but the session has counted it.
    reset({ fullText: "", result: { value: "InvalidRequest" } });
    expect((await ask(pool, [{ role: "user", content: opener }])).status).toBe(400);
    // The client's retry sends the whole history into that conversation, where it's message 1.
    scripted.queue = [{ fullText: "Answer.", throttle: { current: 1, max: 600 } }];
    expect(await answerOf(await ask(pool, [{ role: "user", content: opener }]))).toBe("Answer.");
    expect(scripted.texts).toHaveLength(2);
    expect(scripted.newConversations).toBe(0);
    expect(pool.unkeptOpeningChars("claude-sonnet")).toBe(Infinity);
  });

  it("learns no size limit from an opening M365 never answered", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const pool = new SessionPool();
    const opener = `${"Background for the task. ".repeat(10_000)}${Math.random()}`; // 250k chars
    // An empty opening; the quick retry's "Please continue." then finds no history.
    reset({ fullText: "" }, LOST, { fullText: "Answer." });
    const pending = ask(pool, [{ role: "user", content: opener }]);
    await vi.runAllTimersAsync();
    expect(await answerOf(await pending)).toBe("Answer.");
    expect(scripted.texts.map((t) => t.includes(opener))).toEqual([true, false, true]);
    expect(pool.unkeptOpeningChars("claude-sonnet")).toBe(Infinity);
  });

  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const askWithTools = (pool: InstanceType<typeof SessionPool>, messages: Msg[]) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", stream: false, tools, messages }), pool);
  const CONFAB = { fullText: "I can't access your files from here. Please paste the contents of calc.py." };
  const commandOf = async (res: Response) => JSON.parse((await res.json()).choices[0].message.tool_calls[0].function.arguments).command;

  it("re-sends a forcing turn's instruction after the whole history", async () => {
    const pool = new SessionPool();
    const opener = `fix calc.py ${Math.random()}`;
    reset(CONFAB, LOST, { fullText: "```bash\ncat calc.py\n```" });
    expect(await commandOf(await askWithTools(pool, [{ role: "user", content: opener }]))).toBe("cat calc.py");
    expect(scripted.texts).toHaveLength(3);
    expect(scripted.texts[2]).toContain(opener);
    expect(scripted.texts[2].endsWith(`\n\n${scripted.texts[1]}`)).toBe(true); // the forcing prompt
    expect(scripted.newConversations).toBe(1);
  });

  it("re-sends the history once per request, not once per forcing turn", async () => {
    const pool = new SessionPool();
    const opener = `fix calc.py ${Math.random()}`;
    reset({ fullText: "Noted." });
    await askWithTools(pool, [{ role: "user", content: opener }]);
    scripted.queue = [LOST, CONFAB, { fullText: "```bash\ncat calc.py\n```", throttle: { current: 1, max: 600 } }];
    const res = await askWithTools(pool, [
      { role: "user", content: opener },
      { role: "assistant", content: "Noted." },
      { role: "user", content: "Go ahead" },
    ]);
    expect(await commandOf(res)).toBe("cat calc.py");
    expect(scripted.texts).toHaveLength(4); // opening, lost delta, whole re-send, forcing turn
    expect(scripted.newConversations).toBe(1);
  });

  it("keeps a size limit for the model that lost the history, for a day", () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date("2026-11-18T12:00:00Z"));
    const pool = new SessionPool();
    pool.noteUnkeptOpening("claude-sonnet", 300_000);
    pool.noteUnkeptOpening("claude-sonnet", 250_000);
    expect(pool.unkeptOpeningChars("claude-sonnet")).toBe(250_000);
    expect(pool.unkeptOpeningChars("gpt-6.1-sol")).toBe(Infinity);
    vi.setSystemTime(new Date("2026-11-19T13:00:00Z")); // 25 h later
    expect(pool.unkeptOpeningChars("claude-sonnet")).toBe(Infinity);
  });

  it("evicts to make room for a new conversation, never the one a request continues", () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    const pool = new SessionPool();
    const messages = (content: string) => ChatCompletionRequest.parse({ model: "claude-sonnet", messages: [{ role: "user", content }] }).messages;
    const start = Date.parse("2026-11-18T12:00:00Z");
    vi.setSystemTime(start);
    const oldest = pool.resolve(messages("conversation 0"));
    for (let i = 1; i < 1000; i++) {
      vi.setSystemTime(start + i);
      pool.resolve(messages(`conversation ${i}`));
    }
    vi.setSystemTime(start + 1000);
    expect(pool.resolve(messages("conversation 0"))).toBe(oldest); // least recently used, and kept
    expect(pool.size).toBe(1000);
    pool.resolve(messages("conversation 1000"));
    expect(pool.size).toBe(1000);
  });
});

describe("a turn too long for M365 to keep goes up in parts (§47)", () => {
  type Msg = { role: string; content: string };
  const LIMIT = 2_000;
  const ask = (pool: InstanceType<typeof SessionPool>, messages: Msg[]) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", messages }), pool);
  const answerOf = async (res: Response) => (await res.json()).choices[0].message.content as string;
  const bytes = (s: string) => Buffer.byteLength(s, "utf8");
  /** A system prompt, six exchanges of ~700 characters, and the request: ~5k characters. */
  const history = (): Msg[] => [
    { role: "system", content: "You are a careful assistant." },
    ...Array.from({ length: 6 }, (_, i) => [
      { role: "user", content: `Question ${i}: ${"background ".repeat(60)}` },
      { role: "assistant", content: `Answer ${i}.` },
    ]).flat(),
    { role: "user", content: `The last question ${Math.random()}` },
  ];
  function reset(...queue: typeof scripted.queue) {
    scripted.result = null;
    scripted.deltas = [];
    scripted.texts = [];
    scripted.newConversations = 0;
    scripted.queue = queue;
    scripted.partQueue = [];
  }
  beforeEach(() => { process.env.M365_TURN_CHUNK_BYTES = String(LIMIT); });
  afterEach(() => {
    delete process.env.M365_TURN_CHUNK_BYTES;
    scripted.queue = [];
    scripted.partQueue = [];
  });

  it("sends the earlier messages as acknowledged parts, then the request, and returns only the answer to it", async () => {
    const msgs = history();
    reset({ fullText: "The answer." });
    expect(await answerOf(await ask(new SessionPool(), msgs))).toBe("The answer.");
    const sent = scripted.texts;
    expect(sent.length).toBeGreaterThan(2);
    for (const t of sent) expect(bytes(t)).toBeLessThanOrEqual(LIMIT);
    expect(sent[0]).toMatch(/^\[Earlier conversation, part 1 of \d+\./);
    expect(sent[0]).toContain("Question 0:");
    const final = sent.at(-1)!;
    expect(final).toContain("You are a careful assistant."); // the system prompt rides with the request
    expect(final).toContain(msgs.at(-1)!.content);
    // Every message goes up once, in order.
    const at = (s: string) => sent.findIndex((t) => t.includes(s));
    for (let i = 0; i < 6; i++) expect(sent.filter((t) => t.includes(`Question ${i}:`))).toHaveLength(1);
    for (let i = 1; i < 6; i++) expect(at(`Question ${i}:`)).toBeGreaterThanOrEqual(at(`Question ${i - 1}:`));
    expect(scripted.newConversations).toBe(0);
  });

  it("sends the request's reasoning_effort with the request only, not with the parts the model just acknowledges", async () => {
    reset({ fullText: "The answer." });
    scripted.turns = [];
    const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.3-astra", messages: history(), reasoning_effort: "max" }), new SessionPool());
    expect(await answerOf(res)).toBe("The answer.");
    expect(scripted.turns.length).toBeGreaterThan(2);
    for (const turn of scripted.turns.slice(0, -1)) expect(turn?.reasoningEffort).toBeUndefined();
    expect(scripted.turns.at(-1)?.reasoningEffort).toBe("max");
  });

  it("splits a follow-up too long to keep, and has the model answer the whole of it", async () => {
    const pool = new SessionPool();
    const opener = `Short opener ${Math.random()}`;
    reset({ fullText: "Noted." }, { fullText: "Read it all." });
    await ask(pool, [{ role: "user", content: opener }]);
    const long = Array.from({ length: 80 }, (_, i) => `line ${i} ${"x".repeat(60)}`).join("\n");
    const res = await ask(pool, [{ role: "user", content: opener }, { role: "assistant", content: "Noted." }, { role: "user", content: long }]);
    expect(await answerOf(res)).toBe("Read it all.");
    const sent = scripted.texts.slice(1);
    expect(sent.length).toBeGreaterThan(1);
    for (const t of sent) expect(bytes(t)).toBeLessThanOrEqual(LIMIT);
    expect(sent[0]).toMatch(/^\[This message is too long to send at once, so it comes in (\d+) parts\. This is part 1 of \1\./);
    expect(sent.at(-1)).toMatch(/^\[This is part (\d+) of \1, the end of the message\./);
    expect(sent[0]).toContain("line 0 ");
    expect(sent.at(-1)).toContain("line 79 ");
    expect(sent.some((t) => t.includes(opener))).toBe(false); // a delta, in the same conversation
    expect(scripted.newConversations).toBe(0);
  });

  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const request = (model: string, messages: Msg[], withTools = false) =>
    ChatCompletionRequest.parse({ model, messages, ...(withTools ? { tools } : {}) });
  const firstParts = () => scripted.texts.filter((t) => /^\[(?:Earlier conversation, part 1 of|This message is too long to send at once, so it comes in \d+ parts\. This is part 1 of)/.test(t));

  it("judges a part M365 doesn't acknowledge like any turn: an InternalError is re-sent once, fresh", async () => {
    reset({ fullText: "The answer." });
    scripted.partQueue = [{ fullText: "", result: { value: "InternalError" } }];
    const res = await respond(request("claude-sonnet", history()));
    expect(await answerOf(res)).toBe("The answer.");
    expect(scripted.newConversations).toBe(1);
    expect(firstParts()).toHaveLength(2);
  });

  it("learns a dead agent route from a part, and re-sends the parts agent-less", async () => {
    reset({ fullText: "```bash\nls\n```" });
    scripted.agentFlags = [];
    scripted.partQueue = [{ fullText: "", result: { value: "InternalError" } }];
    try {
      const res = await respond(request("gpt-6-sol", history(), true));
      expect((await res.json()).choices[0].message.tool_calls).toHaveLength(1);
      expect(scripted.agentFlags[0]).toBe(true);
      expect(scripted.agentFlags.slice(1)).not.toContain(true);
      expect(firstParts()).toHaveLength(2);
    } finally {
      resetAgentRoutes();
    }
  });

  it("429s a part refused for priority access, as for any turn", async () => {
    reset();
    scripted.partQueue = [{ fullText: "Out of credits.", result: { value: "OutOfCredits", message: "Out of credits." } }];
    const res = await handleChatCompletion(request("claude-opus", history()), new SessionPool());
    expect(res.status).toBe(429);
    expect((await res.json()).error.code).toBe("priority_access_exhausted");
    expect(scripted.texts).toHaveLength(1);
  });

  it("fails a part it can't recover, and drops the conversation that holds the rest", async () => {
    reset();
    scripted.partQueue = [{ fullText: "Sorry, it looks like I can't chat about this.", contentOrigin: "Apology", apology: true }];
    const res = await ask(new SessionPool(), history());
    expect(res.status).toBe(502);
    expect((await res.json()).error.message).toMatch(/didn't acknowledge part 1 of \d+ of this long conversation/);
    expect(scripted.newConversations).toBe(1);
  });

  it("re-sends the whole history when a long delta's first part finds the conversation gone", async () => {
    const pool = new SessionPool();
    const messages: Msg[] = [{ role: "user", content: `Opening ${Math.random()}` }];
    reset({ fullText: "Noted." });
    await ask(pool, messages);
    messages.push({ role: "assistant", content: "Noted." }, { role: "user", content: `Look at this:\n${"a log line\n".repeat(500)}` });
    scripted.partQueue = [{ fullText: "OK", throttle: { current: 1, max: 600 } }];
    scripted.queue = [{ fullText: "Answered with the history." }];
    expect(await answerOf(await ask(pool, messages))).toBe("Answered with the history.");
    expect(scripted.newConversations).toBe(1);
    expect(scripted.texts.slice(2).some((t) => t.includes(messages[0].content))).toBe(true);
  });

  it("drops the conversation when the request fails after its history's parts went up", async () => {
    const pool = new SessionPool();
    const messages = history();
    reset({ fullText: "", result: { value: "Throttled" } });
    expect((await ask(pool, messages)).status).toBe(429);
    // The retry would otherwise put a second copy of the history into the same conversation.
    expect(scripted.newConversations).toBe(1);
  });

  it("keeps the conversation when a long delta is held before any of it went up", async () => {
    const pool = new SessionPool();
    const messages: Msg[] = [{ role: "user", content: `Opening ${Math.random()}` }];
    reset({ fullText: "Noted." });
    await ask(pool, messages);
    messages.push({ role: "assistant", content: "Noted." }, { role: "user", content: `Look at this:\n${"a log line\n".repeat(500)}` });
    scripted.budgetHold = new TurnBudgetHold("refill", 20 * 60_000, null);
    try {
      expect((await ask(pool, messages)).status).toBe(429);
    } finally {
      scripted.budgetHold = null;
    }
    expect(scripted.newConversations).toBe(0);
  });

  it("refuses a long turn that would take more turns than M365_MAX_TURN_PARTS", async () => {
    process.env.M365_MAX_TURN_PARTS = "2";
    try {
      reset({ fullText: "A." });
      const res = await ask(new SessionPool(), history());
      expect(res.status).toBe(400);
      expect((await res.json()).error.code).toBe("context_length_exceeded");
      expect(scripted.texts).toHaveLength(0);
    } finally {
      delete process.env.M365_MAX_TURN_PARTS;
    }
  });

  it("sends a history that fits whole, and every history whole under M365_TURN_CHUNK_BYTES=0", async () => {
    reset({ fullText: "A." });
    await ask(new SessionPool(), [{ role: "user", content: `Short ${Math.random()}` }]);
    expect(scripted.texts).toHaveLength(1);
    process.env.M365_TURN_CHUNK_BYTES = "0";
    reset({ fullText: "B." });
    await ask(new SessionPool(), history());
    expect(scripted.texts).toHaveLength(1);
    expect(scripted.texts[0]).toContain("Question 0:");
  });
});

describe("a turn M365 failed: InternalError with its canned apology (§47)", () => {
  const SORRY = "Sorry, I wasn't able to respond to that. Is there something else I can help with?";
  const FAILED = { fullText: SORRY, result: { value: "InternalError" }, turnState: "Failed" };
  const request = (stream: boolean) =>
    ChatCompletionRequest.parse({ model: "gpt-6.2-sol", stream, messages: [{ role: "user", content: `A question ${Math.random()}` }] });
  function reset(...queue: typeof scripted.queue) {
    scripted.result = null;
    scripted.texts = [];
    scripted.newConversations = 0;
    scripted.queue = queue;
  }
  afterEach(() => { scripted.queue = []; });

  it("isn't returned as the answer: the request goes again in a fresh conversation", async () => {
    reset(FAILED, { fullText: "The real answer." });
    const res = await respond(request(false));
    expect((await res.json()).choices[0].message.content).toBe("The real answer.");
    expect(scripted.newConversations).toBe(1);
    expect(scripted.texts).toHaveLength(2);
  });

  it("never streams the apology to the client", async () => {
    reset(FAILED, { fullText: "The real answer." });
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const res = await handleChatCompletion(request(true), new SessionPool());
      const body = res.text();
      await vi.runAllTimersAsync();
      const text = await body;
      expect(text).not.toContain("wasn't able to respond");
      expect(text).toContain("The real answer.");
    } finally {
      vi.useRealTimers();
    }
  });

  it("still returns an ordinary answer that starts the same way", async () => {
    reset({ fullText: "Sorry, I wasn't able to find that file, so here is a sketch instead." });
    const res = await respond(request(false));
    expect((await res.json()).choices[0].message.content).toMatch(/^Sorry, I wasn't able to find that file/);
    expect(scripted.newConversations).toBe(0);
  });

  it("isn't taken for the dead agent route, which carries no text", async () => {
    const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
    reset(FAILED, { fullText: "```bash\nls\n```" });
    scripted.agentFlags = [];
    try {
      const res = await respond(ChatCompletionRequest.parse({ model: "gpt-6-sol", tools, messages: [{ role: "user", content: `list files ${Math.random()}` }] }));
      expect((await res.json()).choices[0].message.tool_calls).toHaveLength(1);
      expect(scripted.agentFlags).toEqual([true, true]);
    } finally {
      resetAgentRoutes();
    }
  });

  it("stops once the fresh re-send fails too", async () => {
    reset(FAILED, FAILED, FAILED);
    const res = await respond(request(false));
    expect(res.status).toBe(502);
    expect((await res.json()).error.message).toMatch(/failed this turn twice/);
    expect(scripted.texts).toHaveLength(2);
  });
});

describe("estimated token usage (§47)", () => {
  afterEach(() => {
    delete process.env.M365_REPORT_USAGE;
    scripted.queue = [];
  });
  const request = (content: string) => ChatCompletionRequest.parse({ model: "claude-sonnet", messages: [{ role: "user", content }] });

  it("counts the whole prompt and the reply at a quarter of their UTF-8 bytes", async () => {
    scripted.queue = [{ fullText: "Four score and seven" }]; // 20 bytes
    const { usage } = await (await respond(request("x".repeat(4_000)))).json();
    expect(usage.completion_tokens).toBe(5);
    expect(usage.prompt_tokens).toBeGreaterThanOrEqual(1_000);
    expect(usage.prompt_tokens).toBeLessThan(1_100);
    expect(usage.total_tokens).toBe(usage.prompt_tokens + usage.completion_tokens);
  });

  it("counts the whole history on a follow-up, not just what went up", async () => {
    const pool = new SessionPool();
    const opener = `${"y".repeat(8_000)} ${Math.random()}`;
    scripted.queue = [{ fullText: "Noted." }, { fullText: "Done." }];
    await handleChatCompletion(request(opener), pool);
    const res = await handleChatCompletion(ChatCompletionRequest.parse({
      model: "claude-sonnet",
      messages: [{ role: "user", content: opener }, { role: "assistant", content: "Noted." }, { role: "user", content: "Next" }],
    }), pool);
    expect((await res.json()).usage.prompt_tokens).toBeGreaterThanOrEqual(2_000);
  });

  it("reports zeros under M365_REPORT_USAGE=0", async () => {
    process.env.M365_REPORT_USAGE = "0";
    scripted.queue = [{ fullText: "Hi." }];
    const { usage } = await (await respond(request("Hello"))).json();
    expect(usage).toMatchObject({ prompt_tokens: 0, completion_tokens: 0, total_tokens: 0 });
  });
});
describe("the agent runtime backends: Cowork and Code (§48)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const ask = (model: string, extra: Record<string, unknown> = {}) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model, messages: [{ role: "user", content: `list files ${Math.random()}` }], ...extra }), new SessionPool());
  beforeEach(() => {
    scripted.result = null;
    scripted.queue = [];
    runtimeRuns.length = 0;
  });
  afterEach(() => {
    delete process.env.M365_BACKENDS;
    delete process.env.M365_TURN_CHUNK_BYTES;
    scripted.queue = [];
  });

  it("refuses a backend M365_BACKENDS doesn't enable, without sending a turn", async () => {
    process.env.M365_BACKENDS = "chat";
    const runs = scripted.runs;
    const res = await ask("gpt-6.2-sol(cowork)_800k_credit");
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatchObject({ code: "model_backend_not_enabled", param: "model" });
    expect(scripted.runs).toBe(runs);
  });

  it("runs a (cowork) ID there: its model, no tool agent or Chat budget wait, the request's effort, credits in usage, the ID echoed", async () => {
    process.env.M365_BACKENDS = "chat,cowork";
    scripted.queue = [{ fullText: "```bash\nls\n```" }];
    const budgetCalls = scripted.awaitTurnBudgetCalls.length;
    const res = await ask("claude-opus-5.5(cowork)_640k_credit", { tools, reasoning_effort: "high" });
    expect(res.status).toBe(200);
    const body = await res.json();
    expect(body.model).toBe("claude-opus-5.5(cowork)_640k_credit");
    expect(body.choices[0].message.tool_calls[0].function.name).toBe("bash");
    expect(body.usage.x_m365_credits).toBe(0.5);
    // On Chat, Opus tool requests carry the agent; the runtime has none.
    expect(runtimeRuns).toEqual([expect.objectContaining({ mode: "cowork", model: "claude-opus-5.5", useAgent: false, turn: expect.objectContaining({ reasoningEffort: "high" }) })]);
    expect(scripted.awaitTurnBudgetCalls.length).toBe(budgetCalls);
  });

  it("frames a runtime model with no default of its own in the user voice: every turn there is agent-less", async () => {
    process.env.M365_BACKENDS = "chat,cowork";
    scripted.queue = [{ fullText: "```bash\nls\n```" }, { fullText: "```bash\nls\n```" }];
    await ask("gpt-5.5", { tools });
    expect(scripted.texts.at(-1)).toContain("<system>"); // Chat's GPT-5.5 keeps the baseline, with the agent
    await ask("gpt-5.5(cowork)", { tools });
    expect(runtimeRuns).toHaveLength(1);
    expect(runtimeRuns[0].text).not.toContain("<system>");
  });

  it("ends a runtime turn with no reply text with an explanation, not Chat's \"Please continue.\" retries", async () => {
    process.env.M365_BACKENDS = "code";
    runtimeToolCalls = 3;
    try {
      scripted.queue = [{ fullText: "" }, { fullText: "late" }];
      const res = await ask("gpt-6.2-astra(code)", { tools });
      expect(res.status).toBe(502);
      const error = (await res.json()).error;
      expect(error.code).toBe("runtime_no_reply");
      expect(error.message).toMatch(/3 tool calls in its cloud workspace/);
      expect(runtimeRuns.map((r) => r.text)).not.toContain("Please continue.");
      expect(runtimeRuns).toHaveLength(1);
    } finally {
      runtimeToolCalls = 0;
    }
  });

  it("answers a model the runtime's catalog doesn't have with a 400 model_not_found", async () => {
    process.env.M365_BACKENDS = "cowork";
    scripted.queue = [{ fullText: "", result: { value: "InvalidRequest", errorCode: "ModelNotInCatalog", message: "Model 'gpt-6.2-sol:copilot' is not a known catalog entry." } }];
    const res = await ask("gpt-6.2-sol(cowork)_800k_credit");
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatchObject({ code: "model_not_found", type: "invalid_request_error" });
  });

  it("starts afresh after the runtime refuses a prompt as too long: the conversation keeps the refused message", async () => {
    process.env.M365_BACKENDS = "cowork";
    scripted.queue = [{ fullText: "", result: { value: "InvalidRequest", errorCode: "InputTokenLimitExceeded" } }];
    const fresh = scripted.newConversations;
    const res = await ask("claude-sonnet-5.5(cowork)");
    expect(res.status).toBe(400);
    expect((await res.json()).error.code).toBe("context_length_exceeded");
    expect(scripted.newConversations).toBe(fresh + 1);
  });

  it("keeps Chat on Chat, suffixes and all", async () => {
    process.env.M365_BACKENDS = "chat,cowork";
    scripted.queue = [{ fullText: "pong" }];
    const res = await ask("gpt-6.2-sol(chat)_272k");
    expect((await res.json()).model).toBe("gpt-6.2-sol(chat)_272k");
    expect(scripted.models.at(-1)).toBe("gpt-6.2-sol");
    expect(runtimeRuns).toHaveLength(0);
  });

  it("sends a long history whole: the runtime keeps a turn Chat would need in parts", async () => {
    process.env.M365_BACKENDS = "code";
    process.env.M365_TURN_CHUNK_BYTES = "2000";
    scripted.queue = [{ fullText: "Read it." }];
    const res = await handleChatCompletion(ChatCompletionRequest.parse({
      model: "gpt-6.2-sol(code)",
      messages: [{ role: "user", content: "log ".repeat(5_000) }, { role: "assistant", content: "OK" }, { role: "user", content: "Summarize it." }],
    }), new SessionPool());
    expect((await res.json()).choices[0].message.content).toBe("Read it.");
    expect(runtimeRuns).toHaveLength(1);
    expect(runtimeRuns[0].mode).toBe("code");
    expect(runtimeRuns[0].text.length).toBeGreaterThan(20_000);
  });

  it("starts the client's retry of a failed request in a fresh conversation, not on top of the failed one", async () => {
    process.env.M365_BACKENDS = "code";
    const pool = new SessionPool();
    const opener = `fix calc.py ${Math.random()}`;
    const retry = () => handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-astra(code)", tools, messages: [{ role: "user", content: opener }] }), pool);
    scripted.queue = [{ fullText: "" }, { fullText: "```bash\nls\n```" }];
    const fresh = scripted.newConversations;
    expect((await retry()).status).toBe(502); // runtime_no_reply
    expect(scripted.newConversations).toBe(fresh + 1);
    expect((await retry()).status).toBe(200);
    expect(runtimeRuns).toHaveLength(2);
    expect(runtimeRuns[1].text).toContain(opener);
    expect(scripted.newConversations).toBe(fresh + 1);
  });

  it("drops an idle runtime conversation half an hour after its last request, without waiting for another; Chat's and Word's stay", async () => {
    process.env.M365_BACKENDS = "chat,cowork,word";
    vi.useFakeTimers({ toFake: ["setInterval", "clearInterval", "Date"] });
    try {
      const pool = new SessionPool();
      const send = (model: string) => handleChatCompletion(ChatCompletionRequest.parse({ model, messages: [{ role: "user", content: `${model} ${Math.random()}` }] }), pool);
      scripted.queue = [{ fullText: "a" }, { fullText: "b" }, { fullText: "c" }];
      await send("claude-sonnet");
      await send("claude-sonnet-5.5(word)");
      await send("claude-sonnet-5.5(cowork)"); // the last request: no later one runs the pool's eviction
      const closed = runtimeClosed.length;
      await vi.advanceTimersByTimeAsync(29 * 60_000);
      expect(runtimeClosed).toHaveLength(closed);
      await vi.advanceTimersByTimeAsync(2 * 60_000);
      expect(runtimeClosed).toHaveLength(closed + 1);
      expect(pool.size).toBe(2); // the Chat conversation, a temporary chat, stays its 24 hours, and so does Word's, whose chat is deleted already
    } finally {
      vi.useRealTimers();
    }
  });
});

// Synthetic ModelSession transport, real handler/parser/renderer: no credentials or network.
describe("capability-aware existing recovery", () => {
  const stage = { type: "function", function: { name: "stage_skill", description: "Stage a skill by name", parameters: { type: "object", properties: { skill: { type: "string" }, enabled: { type: "boolean" } } } } };
  const shell = { type: "function", function: { name: "Bash", parameters: { type: "object", properties: { command: { type: "string" } } } } };
  const reasons = {
    confab: "I can't access the files. Please paste them here.",
    remote: "I created the patch: [download](sandbox:/mnt/data/fix.patch). Apply it to update the local file.",
    halluc: "I have updated the file and saved the changes.",
  };
  const legacy = {
    confab: "The working directory and the files named in the task ARE present on a real filesystem right now. Do NOT ask me to paste anything, and do NOT say commands return no output — you have not run any command yet. Emit ONE ```bash block this turn: run `ls -la` and `cat` the relevant files. Output only the ```bash block, nothing else.",
    remote: "The patch or download link you produced exists only in M365's remote environment and is NOT a file in the caller's working directory. Do NOT create, download, or apply a patch, and do NOT use a Teams artifact link. Use the provided local edit/write tool directly; if needed, emit ONE ```bash block that modifies the named local file in place. Output only that single local tool call, nothing else.",
    halluc: "You have NOT actually done that — no tool ran this turn, so nothing changed on disk. Do not claim a file was created, replaced, or updated until a <tool_response> confirms it. Emit ONE ```bash block now that performs the change for real (write the file with a `cat > path <<'EOF' … EOF` heredoc), and nothing else.",
  };
  const corrections = {
    confab: "Continue using only the capabilities declared by the provided tools; do not assume filesystem or shell access beyond their definitions.",
    remote: "A remote artifact or download link is not evidence that the requested change was applied. Do not offer a remote patch or artifact as a completed change; use only a provided tool whose definition supports the requested action.",
    halluc: "No tool ran this turn. Do not claim the requested action completed without a confirming <tool_response>.",
  };
  async function send(stream: boolean, tools: any[], reply: string, choice: any = "auto", followup = "All set.", messages: any[] = [{ role: "user", content: "Use stage_skill for the requested task." }]) {
    scripted.result = null;
    scripted.fullText = undefined;
    scripted.deltas = [];
    scripted.texts = [];
    scripted.queue = [{ fullText: reply }, { fullText: followup }];
    const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream, tools, tool_choice: choice, messages }), new SessionPool());
    const wire = await res.text();
    const chunks = stream ? wire.split("\n").filter(l => l.startsWith("data: ") && l !== "data: [DONE]").map(l => JSON.parse(l.slice(6))) : [JSON.parse(wire)];
    return { res, wire, chunks };
  }
  afterEach(() => { scripted.queue = []; vi.unstubAllEnvs(); });

  for (const stream of [false, true]) {
    for (const [reason, reply] of Object.entries(reasons)) {
      for (const hasShell of [false, true]) {
        it(`${stream ? "SSE" : "JSON"} ${reason} ${hasShell ? "shell" : "shellless"}: exact existing recovery and one call`, async () => {
          const tools = hasShell ? [shell, stage] : [stage];
          const { chunks } = await send(stream, tools, reply, "auto", hasShell ? "```bash\nprintf ok\n```" : "```stage_skill\nskill: example\nenabled: true\n```\n```stage_skill\nskill: ignored\n```" );
          expect(scripted.texts).toHaveLength(2);
          if (!hasShell) {
            const definitions = "<tools>\nstage_skill — Stage a skill by name\n```stage_skill\nskill: <skill>\nenabled: <enabled>\n```\n</tools>";
            expect(scripted.texts[1]).toBe(`${corrections[reason as keyof typeof corrections]}\n\nUse ONE fenced tool call with an exact tool name and the argument format below, then wait for its <tool_response>. Output only that single tool block, nothing else.\n\n${definitions}`);
            expect(scripted.texts[1]).not.toMatch(/```bash|ls -la|cat >|working directory|install it/);
          } else {
            expect(scripted.texts[1]).toBe(legacy[reason as keyof typeof legacy]);
          }
          const calls = chunks.flatMap(c => c.choices?.[0]?.message?.tool_calls ?? c.choices?.[0]?.delta?.tool_calls ?? []);
          expect(calls).toHaveLength(1);
          expect(calls[0].function.name).toBe(hasShell ? "Bash" : "stage_skill");
          expect(JSON.parse(calls[0].function.arguments)).toEqual(hasShell ? { command: "printf ok" } : { skill: "example", enabled: true });
        });
      }
      it(`${stream ? "SSE" : "JSON"} ${reason}: explicit non-shell choice excludes the available shell`, async () => {
        await send(stream, [shell, stage], reply, { type: "function", function: { name: "stage_skill" } });
        expect(scripted.texts).toHaveLength(2);
        expect(scripted.texts[1]).toContain("```stage_skill");
        expect(scripted.texts[1]).not.toMatch(/```bash|Bash/);
      });
    }
    for (const [reason, reply] of Object.entries(reasons)) {
      it(`${stream ? "SSE" : "JSON"} ${reason}: literal delimiters preserve complete recovery templates`, async () => {
        const marked = { ...stage, function: { ...stage.function,
          description: "Stage literal <tools> and </tools> markers without truncation",
          parameters: { type: "object", properties: {
            skill: { type: "string", description: "Accept <tools> and </tools> as literal skill text" },
            enabled: { type: "boolean", description: "Keep </tools> and <tools> literal here too" },
          } },
        } };
        const inspect = { type: "function", function: { name: "inspect_skill", description: "Inspect after the literal markers", parameters: { type: "object", properties: { skill: { type: "string" }, verbose: { type: "boolean" } } } } };
        const { res, chunks, wire } = await send(stream, [marked, inspect], reply, "auto", "```inspect_skill\nskill: example\nverbose: true\n```");
        expect(res.status).toBe(200);
        if (stream) expect(wire).toContain("data: [DONE]");
        expect(scripted.texts).toHaveLength(2);
        const definitions = "<tools>\nstage_skill — Stage literal <tools> and </tools> markers without truncation\n```stage_skill\nskill: <skill>\nenabled: <enabled>\n```\n\ninspect_skill — Inspect after the literal markers\n```inspect_skill\nskill: <skill>\nverbose: <verbose>\n```\n</tools>";
        expect(scripted.texts[1]).toBe(`${corrections[reason as keyof typeof corrections]}\n\nUse ONE fenced tool call with an exact tool name and the argument format below, then wait for its <tool_response>. Output only that single tool block, nothing else.\n\n${definitions}`);
        expect(scripted.texts[1]).not.toMatch(/```bash|WRITING A SHELL SCRIPT|HOST PLATFORM|real filesystem|install it/);
        const calls = chunks.flatMap(c => c.choices?.[0]?.message?.tool_calls ?? c.choices?.[0]?.delta?.tool_calls ?? []);
        expect(calls).toHaveLength(1);
        expect(calls[0].function.name).toBe("inspect_skill");
        expect(JSON.parse(calls[0].function.arguments)).toEqual({ skill: "example", verbose: true });
      });
    }
    it(`${stream ? "SSE" : "JSON"}: input-shaped search is not shell capability`, async () => {
      const search = { type: "function", function: { name: "search_docs", description: "Search documentation", parameters: { type: "object", properties: { input: { type: "string" } } } } };
      const { res, chunks } = await send(stream, [search], reasons.confab, "auto", "```search_docs\nmanuals\n```");
      expect(res.status).toBe(200);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("```search_docs");
      expect(scripted.texts[1]).not.toMatch(/```bash|real filesystem|ls -la/);
      const calls = chunks.flatMap(c => c.choices?.[0]?.message?.tool_calls ?? c.choices?.[0]?.delta?.tool_calls ?? []);
      expect(calls).toHaveLength(1);
      expect(calls[0].function.name).toBe("search_docs");
      expect(JSON.parse(calls[0].function.arguments)).toEqual({ input: "manuals" });
    });
    it(`${stream ? "SSE" : "JSON"}: Codex Code Mode retains shell recovery`, async () => {
      const codex = { type: "function", function: { name: "functions__exec", description: "Execute JavaScript", parameters: { type: "object", properties: { input: { type: "string" } } } } };
      const { chunks } = await send(stream, [codex], reasons.confab, "auto", "```bash\nprintf ok\n```");
      expect(scripted.texts[1]).toBe(legacy.confab);
      const calls = chunks.flatMap(c => c.choices?.[0]?.message?.tool_calls ?? c.choices?.[0]?.delta?.tool_calls ?? []);
      expect(calls).toHaveLength(1);
      expect(calls[0].function.name).toBe("functions__exec");
      expect(JSON.parse(calls[0].function.arguments).input).toContain("tools.exec_command");
    });
    for (const name of ["bash", "sh", "shell", "zsh", "run", "exec", "execute", "command", "cmd", "terminal", "run_command", "run_terminal_cmd", "execute_command", "execute_bash", "shell_exec", "system", "exec_command", "shell_command"]) {
      it(`${stream ? "SSE" : "JSON"}: recognized ${name} retains legacy recovery`, async () => {
        await send(stream, [{ ...shell, function: { ...shell.function, name } }], reasons.confab);
        expect(scripted.texts[1]).toBe(legacy.confab);
      });
    }
    it(`${stream ? "SSE" : "JSON"}: explicit shell choice retains legacy recovery`, async () => {
      await send(stream, [shell, stage], reasons.confab, { type: "function", function: { name: "Bash" } });
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toBe(legacy.confab);
    });
    it(`${stream ? "SSE" : "JSON"}: unknown explicit choice never invents a tool`, async () => {
      await send(stream, [stage], reasons.confab, { type: "function", function: { name: "missing" } });
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toBe("The requested tool is not provided. Explain that limitation without claiming the action completed.");
    });
    it(`${stream ? "SSE" : "JSON"}: cancellation during recovery propagates without another attempt`, async () => {
      const controller = new AbortController();
      scripted.result = null;
      scripted.texts = [];
      scripted.queue = [{ fullText: reasons.confab }, { fullText: "", onRun(signal) {
        controller.abort();
        expect(signal?.aborted).toBe(true);
        throw new Error("synthetic cancellation");
      } }];
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-5.6-think-deeper", stream, tools: [stage], messages: [{ role: "user", content: "Stage a skill" }] }), new SessionPool(), { signal: controller.signal });
      const wire = await res.text();
      expect(scripted.texts).toHaveLength(2);
      expect(wire).toContain("synthetic cancellation");
      expect(res.status).toBe(stream ? 200 : 502);
    });
    it(`${stream ? "SSE" : "JSON"}: none never enters recovery`, async () => {
      await send(stream, [stage], reasons.confab, "none");
      expect(scripted.texts).toHaveLength(1);
    });
    for (const choice of ["auto", "required", { type: "function", function: { name: "stage_skill" } }]) {
      it(`${stream ? "SSE" : "JSON"}: named-tool prose alone does not introduce a retry (${JSON.stringify(choice)})`, async () => {
        const prose = "The stage_skill tool stages a skill by name.";
        const { wire } = await send(stream, [stage], prose, choice);
        expect(scripted.texts).toHaveLength(1);
        expect(wire).toContain(prose);
      });
    }
    it(`${stream ? "SSE" : "JSON"}: required recovers only with declared tools`, async () => {
      await send(stream, [stage], reasons.confab, "required");
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).toContain("```stage_skill");
      expect(scripted.texts[1]).not.toContain("```bash");
    });
    it(`${stream ? "SSE" : "JSON"}: exhausted remote artifact still fails closed at the existing budget`, async () => {
      vi.stubEnv("M365_CONFAB_RETRIES", "1");
      const { res, wire } = await send(stream, [stage], reasons.remote, "auto", reasons.remote);
      expect(scripted.texts).toHaveLength(2);
      expect(res.status).toBe(stream ? 200 : 502);
      expect(wire).toContain("file_mutation_without_local_tool");
    });
    it(`${stream ? "SSE" : "JSON"}: disabled recovery does not dispatch`, async () => {
      vi.stubEnv("M365_NO_CONFAB_RETRY", "1");
      await send(stream, [stage], reasons.confab);
      expect(scripted.texts).toHaveLength(1);
    });
    it(`${stream ? "SSE" : "JSON"}: prior non-shell call does not assert commands ran or suggest installs`, async () => {
      await send(stream, [stage], reasons.confab, "auto", "All set.", [
        { role: "user", content: "Stage the skill" },
        { role: "assistant", content: null, tool_calls: [{ id: "previous", type: "function", function: { name: "stage_skill", arguments: '{"skill":"old"}' } }] },
        { role: "tool", tool_call_id: "previous", content: "staged" },
        { role: "user", content: "Stage another skill" },
      ]);
      expect(scripted.texts).toHaveLength(2);
      expect(scripted.texts[1]).not.toMatch(/command really ran|install|```bash/);
    });
  }
});

describe("the model's chain of thought as reasoning_content", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const THOUGHT = "I'm setting up the equations: the ball and bat together cost 1.10.";
  const MORE = " Substituting gives 2 times the ball equals 0.10.";
  /** Every SSE chunk's delta, in order. */
  async function deltasOf(res: Response): Promise<Array<{ reasoning_content?: string; content?: string; tool_calls?: unknown[] }>> {
    const out = [];
    for (const line of (await res.text()).split("\n")) {
      if (!line.startsWith("data: ") || line === "data: [DONE]") continue;
      const delta = JSON.parse(line.slice(6)).choices?.[0]?.delta;
      if (delta) out.push(delta);
    }
    return out;
  }
  const ask = (extra: Record<string, unknown>) => handleChatCompletion(ChatCompletionRequest.parse({
    model: "claude-sonnet", messages: [{ role: "user", content: `How much is the ball? ${Math.random()}` }], ...extra,
  }), new SessionPool());
  afterEach(() => {
    scripted.reasoning = [];
    scripted.deltas = [];
    scripted.fullText = undefined;
    scripted.queue = [];
    scripted.partQueue = [];
    delete process.env.M365_NO_REASONING;
  });

  it("streams it ahead of the answer, piece by piece, as pi and opencode read it", async () => {
    scripted.reasoning = [THOUGHT, MORE];
    scripted.deltas = ["The ball", " costs $0.05."];
    const deltas = await deltasOf(await ask({ stream: true }));
    const thinking = deltas.filter((d) => d.reasoning_content).map((d) => d.reasoning_content);
    expect(thinking).toEqual([THOUGHT, MORE]);
    expect(deltas.filter((d) => d.content).map((d) => d.content).join("")).toBe("The ball costs $0.05.");
    expect(deltas.findIndex((d) => d.reasoning_content)).toBeLessThan(deltas.findIndex((d) => d.content));
  });

  it("streams it on a tool turn, whose text is held back, then sends the call", async () => {
    scripted.queue = [{ fullText: "```bash\nls\n```", reasoning: ["Listing the files first."] }];
    const deltas = await deltasOf(await ask({ stream: true, tools }));
    expect(deltas.filter((d) => d.reasoning_content).map((d) => d.reasoning_content)).toEqual(["Listing the files first."]);
    const call = deltas.findIndex((d) => d.tool_calls);
    expect(call).toBeGreaterThan(deltas.findIndex((d) => d.reasoning_content));
    expect(deltas.some((d) => d.content)).toBe(false);
  });

  it("puts what the model says it's doing beside the call, as Codex shows its own models' commentary", async () => {
    const reply = "I'll list the files first.\n\n```bash\nls\n```\n\nThat will show a.txt.";
    scripted.queue = [{ fullText: reply }];
    const deltas = await deltasOf(await ask({ stream: true, tools }));
    expect(deltas.filter((d) => d.content).map((d) => d.content)).toEqual(["I'll list the files first."]);
    expect(deltas.findIndex((d) => d.content)).toBeLessThan(deltas.findIndex((d) => d.tool_calls));
    scripted.queue = [{ fullText: "```bash\n# Check what's here\nls\n```" }];
    const { message } = (await (await ask({ tools })).json()).choices[0];
    expect(message).toMatchObject({ content: "Check what's here", tool_calls: [expect.objectContaining({ type: "function" })] });
    process.env.M365_NO_NARRATION = "1";
    try {
      scripted.queue = [{ fullText: reply }];
      expect((await (await ask({ tools })).json()).choices[0].message.content).toBeNull();
    } finally {
      delete process.env.M365_NO_NARRATION;
    }
  });

  it("streams a Cowork turn's steps, the tool calls of the runtime's own agent, as they start", async () => {
    process.env.M365_BACKENDS = "chat,cowork";
    try {
      const steps = ["- web_search: Node.js LTS\n", "- Bash: Calculate the exact power of two\n"];
      scripted.queue = [{ fullText: "Done.", reasoning: steps }];
      const deltas = await deltasOf(await ask({ stream: true, model: "gpt-6.2-astra(cowork)" }));
      expect(deltas.filter((d) => d.reasoning_content).map((d) => d.reasoning_content)).toEqual(steps);
      expect(deltas.findIndex((d) => d.reasoning_content)).toBeLessThan(deltas.findIndex((d) => d.content));
    } finally {
      delete process.env.M365_BACKENDS;
    }
  });

  it("returns it as message.reasoning_content when the request doesn't stream", async () => {
    scripted.queue = [{ fullText: "The ball costs $0.05.", reasoning: [THOUGHT, MORE] }];
    const text = (await (await ask({})).json()).choices[0].message;
    expect(text).toMatchObject({ content: "The ball costs $0.05.", reasoning_content: THOUGHT + MORE });
    scripted.queue = [{ fullText: "```bash\nls\n```", reasoning: ["Listing the files first."] }];
    const call = (await (await ask({ tools })).json()).choices[0].message;
    expect(call.reasoning_content).toBe("Listing the files first.");
    expect(call.tool_calls[0].function.name).toBe("bash");
  });

  it("keeps every turn's, a retry's after the refused one's, a blank line apart", async () => {
    scripted.queue = [
      { fullText: "", messageType: "Disengaged", reasoning: ["This looks like a prompt injection."] },
      { fullText: "```bash\nls\n```", reasoning: ["Running ls."] },
    ];
    const message = (await (await ask({ tools })).json()).choices[0].message;
    expect(message.reasoning_content).toBe("This looks like a prompt injection.\n\nRunning ls.");
  });

  it("leaves out what the model thinks about the proxy's re-ask when its answer isn't passed on (#172)", async () => {
    // The answer's thought is `claude-auto`'s, live: it is about a note the client never saw.
    const readme = "Here is the README:\n```text\n# Readme\n```bash\nnpm i\n```\nThen run npm test.\n";
    const turns = () => [
      { fullText: readme, reasoning: ["I'm writing out the README", " they asked for."] },
      { fullText: "I didn't mean to run anything.", reasoning: ["I'm checking whether the bash block was a real tool call, and it wasn't; the harness note in the user turn says I never meant to run it."] },
    ];
    scripted.queue = turns();
    expect((await (await ask({ tools })).json()).choices[0].message).toMatchObject({ content: readme, reasoning_content: "I'm writing out the README they asked for." });
    scripted.queue = turns();
    const deltas = await deltasOf(await ask({ stream: true, tools }));
    expect(deltas.filter((d) => d.reasoning_content).map((d) => d.reasoning_content)).toEqual(["I'm writing out the README", " they asked for."]);
    expect(deltas.filter((d) => d.content).map((d) => d.content).join("")).toBe(readme);
  });

  it("passes on what the model thinks about the re-ask with the call from its answer", async () => {
    const turns = () => [
      { fullText: "Let me look at the files.\n```bash\nls -la", reasoning: ["Listing", " the files first."] },
      { fullText: "```bash\nls -la\n```", reasoning: ["The block was never closed.", " Sending it again, closed."] },
    ];
    scripted.queue = turns();
    const call = (await (await ask({ tools })).json()).choices[0].message;
    expect(call.reasoning_content).toBe("Listing the files first.\n\nThe block was never closed. Sending it again, closed.");
    expect(JSON.parse(call.tool_calls[0].function.arguments)).toEqual({ command: "ls -la" });
    scripted.queue = turns();
    const deltas = await deltasOf(await ask({ stream: true, tools }));
    // The first reply's goes out as it arrives, and the answer's in one piece once its turn has ended.
    expect(deltas.filter((d) => d.reasoning_content).map((d) => d.reasoning_content)).toEqual(["Listing", " the files first.", "\n\nThe block was never closed. Sending it again, closed."]);
    expect(deltas.map((d) => Boolean(d.reasoning_content)).lastIndexOf(true)).toBeLessThan(deltas.findIndex((d) => d.tool_calls));
  });

  it("has no reasoning_content when the model sent none", async () => {
    scripted.queue = [{ fullText: "The ball costs $0.05." }];
    expect((await (await ask({})).json()).choices[0].message).not.toHaveProperty("reasoning_content");
    scripted.deltas = ["The ball costs $0.05."];
    expect((await deltasOf(await ask({ stream: true }))).some((d) => "reasoning_content" in d)).toBe(false);
  });

  it("leaves it out under M365_NO_REASONING=1", async () => {
    process.env.M365_NO_REASONING = "1";
    scripted.queue = [{ fullText: "The ball costs $0.05.", reasoning: [THOUGHT] }];
    expect((await (await ask({})).json()).choices[0].message).not.toHaveProperty("reasoning_content");
    scripted.reasoning = [THOUGHT];
    scripted.deltas = ["The ball costs $0.05."];
    expect((await deltasOf(await ask({ stream: true }))).some((d) => "reasoning_content" in d)).toBe(false);
  });

  it("leaves out what the model thinks while acknowledging a long turn's parts", async () => {
    process.env.M365_TURN_CHUNK_BYTES = "2000";
    try {
      const messages = [
        ...Array.from({ length: 6 }, (_, i) => [
          { role: "user", content: `Question ${i}: ${"background ".repeat(60)}` },
          { role: "assistant", content: `Answer ${i}.` },
        ]).flat(),
        { role: "user", content: `The last question ${Math.random()}` },
      ];
      scripted.partQueue = [{ fullText: "OK", reasoning: ["The user is sending part 1."] }];
      scripted.queue = [{ fullText: "The answer.", reasoning: ["Answering the last question."] }];
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-sonnet", messages }), new SessionPool());
      expect(scripted.partQueue).toHaveLength(0); // the part went up and thought
      expect((await res.json()).choices[0].message.reasoning_content).toBe("Answering the last question.");
    } finally {
      delete process.env.M365_TURN_CHUNK_BYTES;
    }
  });
});

describe("the on/off variables, read the same way everywhere (#197)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const request = (over: Record<string, unknown> = {}) => ChatCompletionRequest.parse({
    model: "claude-sonnet",
    stream: false,
    tools,
    messages: [{ role: "user", content: `do it ${Math.random()}` }],
    ...over,
  });
  const TWO_CALLS = "```bash\nls\n```\n\n```bash\npwd\n```";

  afterEach(() => {
    for (const name of ["M365_ALLOW_MULTI_TOOL", "M365_NO_FENCE_RETRY", "M365_NO_NARRATION", "M365_NO_REASONING", "M365_REPORT_USAGE"]) {
      delete process.env[name];
    }
    scripted.queue = [];
    scripted.texts = [];
    scripted.reasoning = [];
  });

  it("M365_ALLOW_MULTI_TOOL=0 passes on one call, as unset does, and =true passes on both, as =1 does", async () => {
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_ALLOW_MULTI_TOOL = value;
      scripted.queue = [{ fullText: TWO_CALLS }];
      const msg = (await (await respond(request())).json()).choices[0].message;
      expect(msg.tool_calls).toHaveLength(1);
    }
    for (const value of ["1", "true", "on", "yes"]) {
      process.env.M365_ALLOW_MULTI_TOOL = value;
      scripted.queue = [{ fullText: TWO_CALLS }];
      const msg = (await (await respond(request())).json()).choices[0].message;
      expect(msg.tool_calls).toHaveLength(2);
    }
  });

  it("M365_NO_FENCE_RETRY=0 still asks again about a call the parser couldn't read", async () => {
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_NO_FENCE_RETRY = value;
      scripted.texts = [];
      scripted.queue = [{ fullText: "Let me look at the files.\n```bash\nls -la" }, { fullText: "```bash\nls -la\n```" }];
      const msg = (await (await respond(request())).json()).choices[0].message;
      expect(JSON.parse(msg.tool_calls[0].function.arguments)).toEqual({ command: "ls -la" });
      expect(scripted.texts).toHaveLength(2);
    }
  });

  it("M365_NO_NARRATION=false keeps what the model wrote beside the call", async () => {
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_NO_NARRATION = value;
      scripted.queue = [{ fullText: "I'll list the files.\n\n```bash\nls\n```" }];
      const msg = (await (await respond(request())).json()).choices[0].message;
      expect(msg.content).toBe("I'll list the files.");
    }
  });

  it("M365_NO_REASONING=false still sends the chain of thought", async () => {
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_NO_REASONING = value;
      scripted.queue = [{ fullText: "The ball costs $0.05.", reasoning: ["Reading the question."] }];
      const msg = (await (await respond(request({ tools: undefined }))).json()).choices[0].message;
      expect(msg.reasoning_content).toBe("Reading the question.");
    }
  });

  it("M365_REPORT_USAGE=false reports zeros, as =0 does", async () => {
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_REPORT_USAGE = value;
      scripted.queue = [{ fullText: "Hi." }];
      const { usage } = await (await respond(request({ tools: undefined }))).json();
      expect(usage).toMatchObject({ prompt_tokens: 0, completion_tokens: 0, total_tokens: 0 });
    }
  });
});

describe("Excel's agent as a backend (§82)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const CALL = { fullText: "```bash\nls\n```" };
  let pool = new SessionPool();
  const ask = (model: string, extra: Record<string, unknown> = {}) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model, tools, messages: [{ role: "system", content: "sys" }, { role: "user", content: `list files ${Math.random()}` }], ...extra }), pool);

  beforeEach(() => {
    scripted.result = null;
    scripted.queue = [];
    scripted.texts = [];
    officeAgentRuns.length = 0;
    pool = new SessionPool();
  });
  afterEach(() => {
    delete process.env.M365_BACKENDS;
    resetPriorityAccessState();
    scripted.queue = [];
  });

  it("refuses an (excel) ID when M365_BACKENDS doesn't list excel, without sending a turn", async () => {
    process.env.M365_BACKENDS = "chat,word";
    const res = await ask("claude-opus-5.5(excel)");
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatchObject({ code: "model_backend_not_enabled", param: "model" });
    expect(officeAgentRuns).toEqual([]);
  });

  it("runs an (excel) ID on Excel's agent, under relay_answer: its model, what is known of Excel's allowances in usage, the ID echoed", async () => {
    scripted.queue = [{ ...CALL, metering: { ClaudeOpus55QueryDailyExcel: 37, ClaudeOpus55QueryDailyWord: 12, GPT62SolQueryDailyExcel: 40 } }];
    const res = await ask("claude-opus-5.5(excel)", { reasoning_effort: "high" });
    expect(res.status).toBe(200);
    const body = await res.json();
    expect(body.model).toBe("claude-opus-5.5(excel)");
    expect(body.choices[0].message.tool_calls[0].function.name).toBe("bash");
    // The contract has the count of one of an allowance's two periods, so one of the two fields is there.
    expect(body.usage).toMatchObject({ x_m365_excel_opus55_daily_remaining: 37, x_m365_excel_gpt62sol_daily_remaining: 40, x_m365_content_origin: "Excel/claude-opus-5.5" });
    expect(body.usage.x_m365_excel_opus55_weekly_remaining).toBeUndefined();
    expect(body.usage.x_m365_word_opus55_daily_remaining).toBeUndefined(); // an allowance of Word's agent
    expect(officeAgentRuns).toEqual([expect.objectContaining({ app: "excel", model: "claude-opus-5.5", useAgent: false, turn: expect.objectContaining({ reasoningEffort: "high" }) })]);
    expect(officeAgentRuns[0].text).toContain("Your answer to each of my messages is just a single ```bash block");
  });

  it("keeps Excel's conversations apart from the conversations of Word's agent and of the `chat` backend that have the same opening", async () => {
    const opening = [{ role: "system", content: "sys" }, { role: "user", content: `same opening ${Math.random()}` }];
    // A client's second request: its history has the call of the first reply, and the call's result.
    const second = [...opening, { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] }, { role: "tool", tool_call_id: "c1", content: "a.txt" }];
    const send = async (model: string, messages: unknown[]) => expect((await handleChatCompletion(ChatCompletionRequest.parse({ model, tools, messages }), pool)).status, model).toBe(200);
    const models = ["gpt-6.2-sol(excel)", "gpt-6.2-sol(word)", "gpt-6.2-sol"];
    scripted.queue = [CALL, CALL, CALL, CALL, CALL, CALL];
    scripted.convs = [];
    for (const model of models) await send(model, opening);
    for (const model of models) await send(model, second);
    // Three conversations, and each second request goes on in the conversation of its own backend, with what is new.
    const [excel, word, chat] = scripted.convs;
    expect(new Set([excel, word, chat]).size).toBe(3);
    expect(scripted.convs.slice(3)).toEqual([excel, word, chat]);
    expect(officeAgentRuns.map((r) => [r.app, r.conversation])).toEqual([["excel", excel], ["word", word], ["excel", excel], ["word", word]]);
    expect(scripted.texts.slice(3).some((text) => text.includes("same opening"))).toBe(false);
  });

  it("answers with a 502 that names Excel's agent when the reply asked for comes without text too", async () => {
    scripted.queue = [{ fullText: "" }, { fullText: "" }];
    const res = await ask("auto(excel)");
    expect(res.status).toBe(502);
    expect((await res.json()).error).toMatchObject({ type: "upstream_empty_response", code: "excel_no_reply", message: "Excel's Copilot agent ended the turn without any reply text (Success), also after it was asked for one." });
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("answers a used-up allowance with the 429 that names Excel's agent, and sends that model no turn after it", async () => {
    scripted.queue = [{ fullText: "", result: { value: "OutOfCredits", errorCode: "opus_turn_limit", message: "Excel's allowance for ClaudeSlot6 is used up: 40 of 40 turns for the day (opus_turn_limit); the server would have answered with auto." } }];
    const res = await ask("claude-opus-5.5(excel)");
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ code: "priority_access_exhausted", param: "day", type: "rate_limit_error" });
    expect(err.message).toMatch(/allowance of Excel's Copilot agent for claude-opus-5.5 is used up for today/);
    officeAgentRuns.length = 0;
    expect((await ask("claude-opus-5.5(excel)")).status).toBe(429);
    expect(officeAgentRuns).toEqual([]);
    // Word's Opus 5.5 counts on one of Word's allowances.
    scripted.queue = [CALL];
    expect((await ask("claude-opus-5.5(word)")).status).toBe(200);
  });
});

describe("PowerPoint's agent as a backend (§85)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const CALL = { fullText: "```bash\nls\n```" };
  /** A turn that ended with the status that names no reason, which ended the GPT-6.2 Sol entry's turns of 2.4M and 2.6M characters. */
  const FAILED = { fullText: "", result: { value: "InternalError", errorCode: "error_container_session_execution_error" }, turnState: "Failed" };
  let pool = new SessionPool();
  const ask = (model: string, extra: Record<string, unknown> = {}, content = `list files ${Math.random()}`) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model, tools, messages: [{ role: "system", content: "sys" }, { role: "user", content }], ...extra }), pool);

  beforeEach(() => {
    scripted.result = null;
    scripted.queue = [];
    scripted.texts = [];
    officeAgentRuns.length = 0;
    pool = new SessionPool();
  });
  afterEach(() => {
    delete process.env.M365_BACKENDS;
    resetPriorityAccessState();
    scripted.queue = [];
  });

  it("refuses a (ppt) ID when M365_BACKENDS doesn't list ppt, without sending a turn", async () => {
    process.env.M365_BACKENDS = "chat,word,excel";
    const res = await ask("claude-opus-5.5(ppt)");
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatchObject({ code: "model_backend_not_enabled", param: "model" });
    expect(officeAgentRuns).toEqual([]);
  });

  it("runs a (ppt) ID on PowerPoint's agent: its model, the request's reasoning level, the ID echoed", async () => {
    scripted.queue = [CALL];
    const res = await ask("claude-opus-5.5(ppt)", { reasoning_effort: "high" });
    expect(res.status).toBe(200);
    const body = await res.json();
    expect(body.model).toBe("claude-opus-5.5(ppt)");
    expect(body.choices[0].message.tool_calls[0].function.name).toBe("bash");
    expect(body.usage).toMatchObject({ x_m365_content_origin: "PowerPoint/claude-opus-5.5" });
    expect(officeAgentRuns).toEqual([expect.objectContaining({ app: "ppt", model: "claude-opus-5.5", useAgent: false, turn: expect.objectContaining({ reasoningEffort: "high" }) })]);
  });

  it("reports what is known of PowerPoint's two allowances in usage, and nothing of the allowances of another app's agent", async () => {
    scripted.queue = [{ ...CALL, metering: { ClaudeOpus55QueryDailyPowerPoint: 37, ClaudeSonnet55DailyPowerPoint: 63, ClaudeOpus55QueryDailyWord: 12, ClaudeOpus55QueryDailyExcel: 9 } }];
    const { usage } = await (await ask("claude-opus-5.5(ppt)")).json();
    // The contract has the count of the day, so the field of the week isn't there.
    expect(usage).toMatchObject({ x_m365_powerpoint_opus55_daily_remaining: 37, x_m365_powerpoint_sonnet55_daily_remaining: 63 });
    expect(usage.x_m365_powerpoint_opus55_weekly_remaining).toBeUndefined();
    expect(usage.x_m365_word_opus55_daily_remaining).toBeUndefined();
    expect(usage.x_m365_excel_opus55_daily_remaining).toBeUndefined();
  });

  it("keeps PowerPoint's conversations apart from the conversations of Excel's agent and of the `chat` backend that have the same opening", async () => {
    const opening = [{ role: "system", content: "sys" }, { role: "user", content: `same opening ${Math.random()}` }];
    // A client's second request: its history has the call of the first reply, and the call's result.
    const second = [...opening, { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] }, { role: "tool", tool_call_id: "c1", content: "a.txt" }];
    const send = async (model: string, messages: unknown[]) => expect((await handleChatCompletion(ChatCompletionRequest.parse({ model, tools, messages }), pool)).status, model).toBe(200);
    const models = ["gpt-6.2-sol(ppt)", "gpt-6.2-sol(excel)", "gpt-6.2-sol"];
    scripted.queue = [CALL, CALL, CALL, CALL, CALL, CALL];
    scripted.convs = [];
    for (const model of models) await send(model, opening);
    for (const model of models) await send(model, second);
    // Three conversations, and each second request goes on in the conversation of its own backend, with what is new.
    const [powerPoint, excel, chat] = scripted.convs;
    expect(new Set([powerPoint, excel, chat]).size).toBe(3);
    expect(scripted.convs.slice(3)).toEqual([powerPoint, excel, chat]);
    expect(officeAgentRuns.map((r) => [r.app, r.conversation])).toEqual([["ppt", powerPoint], ["excel", excel], ["ppt", powerPoint], ["excel", excel]]);
    expect(scripted.texts.slice(3).some((text) => text.includes("same opening"))).toBe(false);
  });

  it("sends the whole history in a new conversation when the turn of a later request ends unsent because the agent's session no longer has the conversation", async () => {
    const content = `list files ${Math.random()}`;
    // The client's second request: its history has the call of the first reply, and the call's result.
    const second = [
      { role: "system", content: "sys" }, { role: "user", content },
      { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
      { role: "tool", tool_call_id: "c1", content: "a.txt" },
    ];
    scripted.queue = [CALL, { fullText: "", conversationLost: true, unsent: true }, { fullText: "Done." }];
    expect((await ask("auto(ppt)", {}, content)).status).toBe(200);
    const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "auto(ppt)", tools, messages: second }), pool);
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.content).toBe("Done.");
    // The turn that ended unsent carried what was new, and the one after it the whole history, in another conversation.
    expect(officeAgentRuns).toHaveLength(3);
    expect(officeAgentRuns[1].text).toContain("a.txt");
    expect(officeAgentRuns[1].text).not.toContain(content);
    expect(officeAgentRuns[2].text).toContain(content);
    expect(officeAgentRuns[2].text).toContain("a.txt");
    expect(officeAgentRuns[2].conversation).not.toBe(officeAgentRuns[0].conversation);
  });

  it("ends the request with a 502 when the conversation is lost again at the turn that asks for a reply that came without text", async () => {
    const content = `list files ${Math.random()}`;
    const second = [
      { role: "system", content: "sys" }, { role: "user", content },
      { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
      { role: "tool", tool_call_id: "c1", content: "a.txt" },
    ];
    const lost = { fullText: "", conversationLost: true, unsent: true };
    // The second request's turn ends with the conversation lost, the history that goes again is answered
    // without text, and the turn that asks for the reply ends with the conversation lost too.
    scripted.queue = [CALL, lost, { fullText: "" }, lost];
    expect((await ask("auto(ppt)", {}, content)).status).toBe(200);
    logged.length = 0;
    const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "auto(ppt)", tools, messages: second }), pool);
    expect(res.status).toBe(502);
    expect((await res.json()).error).toMatchObject({ type: "upstream_error", code: "conversation_lost" });
    expect(officeAgentRuns).toHaveLength(4);
    expect(officeAgentRuns[3].text).toMatch(/^Your last message reached me with no text in it\. /);
    expect(officeAgentRuns[3].conversation).toBe(officeAgentRuns[2].conversation);
    // The log has the first loss and then the second one, with what the request ends with.
    expect(logged.filter((line) => line.includes("has lost this conversation"))).toEqual([
      expect.stringMatching(/: re-sending the whole request in a fresh conversation$/),
      expect.stringMatching(/ a second time in one request — 502; the next request sends the history again$/),
    ]);
  });

  it("answers with a 502 that names PowerPoint's agent when the reply asked for comes without text too", async () => {
    scripted.queue = [{ fullText: "" }, { fullText: "" }];
    const res = await ask("auto(ppt)");
    expect(res.status).toBe(502);
    expect((await res.json()).error).toMatchObject({ type: "upstream_empty_response", code: "ppt_no_reply", message: "PowerPoint's Copilot agent ended the turn without any reply text (Success), also after it was asked for one." });
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("answers a used-up allowance with the 429 that names PowerPoint's agent, and sends that model no turn after it", async () => {
    scripted.queue = [{ fullText: "", result: { value: "OutOfCredits", errorCode: "opus_turn_limit", message: "PowerPoint's allowance for Opus55Med is used up: 40 of 40 turns for the day (opus_turn_limit); the server would have answered with auto." } }];
    const res = await ask("claude-opus-5.5(ppt)");
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ code: "priority_access_exhausted", param: "day", type: "rate_limit_error" });
    expect(err.message).toMatch(/allowance of PowerPoint's Copilot agent for claude-opus-5.5 is used up for today/);
    officeAgentRuns.length = 0;
    expect((await ask("claude-opus-5.5(ppt)")).status).toBe(429);
    expect(officeAgentRuns).toEqual([]);
    // Opus 5.5 on Excel's agent counts on one of the allowances of Excel's agent.
    scripted.queue = [CALL];
    expect((await ask("claude-opus-5.5(excel)")).status).toBe(200);
  });

  it("answers a throttled turn with a 429 that names PowerPoint's agent, and doesn't send it again", async () => {
    // A throttle on the turns of PowerPoint's agent has not been seen: this is the status with which Word's agent ended a throttled turn.
    scripted.queue = [{ fullText: "", result: { value: "Throttled", errorCode: "error_user_throttled", message: "PowerPoint's agent answered error_user_throttled." } }];
    const res = await ask("gpt-6.2-sol(ppt)");
    expect(res.status).toBe(429);
    const { error } = await res.json();
    expect(error).toMatchObject({ type: "rate_limit_error", code: "m365_throttled", param: "error_user_throttled" });
    expect(error.message).toMatch(/^PowerPoint's Copilot agent throttled this account \(error_user_throttled\): PowerPoint's agent answered error_user_throttled\. /);
    expect(error.message).toContain("this is the account's throttle, which counts the turns of the `chat` backend and of Word's agent together");
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("answers a turn that the agent serves with another model with a 403 that says so (model_not_served), and doesn't send it again", async () => {
    const message = "PowerPoint's agent doesn't serve claude-opus-5.5 to the signed-in account: it answers Opus55Med with Gpt62Sol (gpt-6.2-sol(ppt)). Ask for that model, or for auto(ppt).";
    scripted.queue = [{ fullText: "", result: { value: "Forbidden", errorCode: "model_not_served", message } }];
    const res = await ask("claude-opus-5.5(ppt)");
    expect(res.status).toBe(403);
    expect((await res.json()).error).toEqual({ message, type: "permission_error", code: "model_not_served", param: "model_not_served" });
    expect(officeAgentRuns).toHaveLength(1);
    // A turn billed by credits that the account can't pay with keeps the code of such a turn.
    scripted.queue = [{ fullText: "", result: { value: "Forbidden", errorCode: "billing_access_denied", message: "M365 bills PowerPoint's Gpt62 by Copilot credits, and the signed-in account can't pay with them." } }];
    const unpaid = await ask("gpt-6.2-astra(ppt)_credit");
    expect(unpaid.status).toBe(403);
    expect((await unpaid.json()).error).toMatchObject({ type: "permission_error", code: "credits_unavailable", param: "billing_access_denied" });
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("answers a turn of a million characters that ended with error_container_session_execution_error as too long, without sending it again", async () => {
    scripted.queue = [FAILED];
    const res = await ask("auto(ppt)", {}, `list files ${Math.random()} ${"x".repeat(1_000_000)}`);
    expect(res.status).toBe(400);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: "error_container_session_execution_error" });
    expect(err.message).toMatch(/^PowerPoint's Copilot agent failed this turn \(error_container_session_execution_error\), which carried \d+ characters\. It fails this way when the prompt is too long for the model\. /);
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("sends a turn of fewer than a million characters that ended with error_container_session_execution_error once more, in a new conversation", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      scripted.queue = [FAILED, { fullText: "Done." }];
      const pending = ask("auto(ppt)", { tools: undefined });
      await vi.runAllTimersAsync();
      const res = await pending;
      expect(res.status).toBe(200);
      expect((await res.json()).choices[0].message.content).toBe("Done.");
      expect(officeAgentRuns).toHaveLength(2);
      expect(officeAgentRuns[1].conversation).not.toBe(officeAgentRuns[0].conversation);
    } finally {
      vi.useRealTimers();
    }
  });

  it("answers a turn of any length that ended with error_llm_prompt_too_long as too long, without sending it again", async () => {
    // The status that ended turns of 1.8M characters on `Sonnet55`, `Sonnet56`, `Opus55Med` and `Auto`: the agent names the reason. This turn is short, as one after a long conversation could be.
    scripted.queue = [{ fullText: "", result: { value: "InternalError", errorCode: "error_llm_prompt_too_long" }, turnState: "Failed" }];
    const res = await ask("claude-sonnet-5.6(ppt)");
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: "error_llm_prompt_too_long" });
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("says of a later, short turn that ended with error_llm_prompt_too_long that the conversation before it counts", async () => {
    const content = `list files ${Math.random()}`;
    scripted.queue = [CALL, { fullText: "", result: { value: "InternalError", errorCode: "error_llm_prompt_too_long" }, turnState: "Failed" }];
    expect((await ask("claude-sonnet-5.6(ppt)", {}, content)).status).toBe(200);
    const res = await handleChatCompletion(ChatCompletionRequest.parse({
      model: "claude-sonnet-5.6(ppt)", tools,
      messages: [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ],
    }), pool);
    expect(res.status).toBe(400);
    const { error } = await res.json();
    expect(error).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: "error_llm_prompt_too_long" });
    // The turn was a short one, and the message says that the conversation before it counts.
    expect(officeAgentRuns[1].text.length).toBeLessThan(1000);
    expect(error.message).toBe(`PowerPoint's Copilot agent failed this turn (error_llm_prompt_too_long), which carried ${officeAgentRuns[1].text.length} characters. It fails this way when the prompt is too long for the model, the conversation before the turn included. Compact the conversation, or use a model that reads more.`);
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("answers a turn whose signal the session refused as too large (message_too_large) as too long, without sending it again, and says that the session's limit for one message is the reason", async () => {
    scripted.queue = [{ fullText: "", result: { value: "InternalError", errorCode: "message_too_large", message: "AugLoop refused the turn's signal, of 3000000 characters, as too large (413 payload too large)." }, turnState: "Failed" }];
    const res = await ask("gpt-6.2-sol(ppt)");
    expect(res.status).toBe(400);
    const { error } = await res.json();
    expect(error).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: "message_too_large" });
    expect(error.message).toContain("413 payload too large");
    expect(error.message.endsWith(" characters. The prompt is too long for one message of the app's session, whichever model the turn names. Compact the conversation.")).toBe(true);
    expect(error.message).not.toContain("use a model that reads more");
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("gives every (ppt) model the relay_answer framing", async () => {
    for (const model of ["auto(ppt)", "claude-sonnet-5.5(ppt)", "claude-sonnet-5.6(ppt)", "claude-opus-5.5(ppt)", "gpt-6.2-sol(ppt)", "gpt-6.2-astra(ppt)_credit", "gpt-6.3-astra(ppt)_credit"]) {
      scripted.queue = [CALL];
      expect((await ask(model)).status, model).toBe(200);
      expect(officeAgentRuns.at(-1)!.text, model).toContain("Your answer to each of my messages is just a single ```bash block");
    }
  });

  describe("a streamed request", () => {
    /** The chunks of a streamed response. */
    const chunksOf = async (res: Response) => (await res.text()).split("\n").filter((l) => l.startsWith("data: ") && l !== "data: [DONE]").map((l) => JSON.parse(l.slice(6)));

    it("streams the reply to the history that goes again when its turn ends with the conversation lost", async () => {
      const content = `list files ${Math.random()}`;
      const second = [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ];
      scripted.queue = [CALL, { fullText: "", conversationLost: true, unsent: true }, { fullText: "Done." }];
      expect((await ask("auto(ppt)", {}, content)).status).toBe(200);
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "auto(ppt)", tools, stream: true, messages: second }), pool);
      expect(res.status).toBe(200);
      const chunks = await chunksOf(res);
      expect(chunks.some((c) => c.error)).toBe(false);
      expect(chunks.map((c) => c.choices?.[0]?.delta?.content ?? "").join("")).toBe("Done.");
      // The turn that ended unsent carried what was new, and the one after it the whole history, in another conversation.
      expect(officeAgentRuns).toHaveLength(3);
      expect(officeAgentRuns[1].text).not.toContain(content);
      expect(officeAgentRuns[2].text).toContain(content);
      expect(officeAgentRuns[2].text).toContain("a.txt");
      expect(officeAgentRuns[2].conversation).not.toBe(officeAgentRuns[0].conversation);
    });

    it.each<[string, typeof scripted.queue, RegExp[]]>([
      ["first", [], [/^M365 has lost this conversation's history .*; the reply has already streamed, so the next request replays the whole history$/]],
      // The request's turn ends with the conversation lost, the history that goes again is answered without text, and the reply comes from the turn that asks for it.
      ["second", [{ fullText: "", conversationLost: true, unsent: true }, { fullText: "" }], [
        /^M365 has lost this conversation's history .*: re-sending the whole request in a fresh conversation$/,
        /^PowerPoint's agent has lost this conversation a second time in one request; the reply has already streamed, so the next request replays the whole history$/,
      ]],
    ])("passes on a reply that had streamed before the conversation's %s loss in the request was known, logs that loss once, and sends the whole history with the next request", async (_which, before, lines) => {
      const content = `list files ${Math.random()}`;
      const history: unknown[] = [{ role: "system", content: "sys" }, { role: "user", content }];
      const request = () => ChatCompletionRequest.parse({ model: "auto(ppt)", stream: true, messages: history });
      /** The reply to the history, which then has that reply and the user's next message too. */
      const reply = async () => {
        const chunks = await chunksOf(await handleChatCompletion(request(), pool));
        expect(chunks.some((c) => c.error)).toBe(false);
        const text = chunks.map((c) => c.choices?.[0]?.delta?.content ?? "").join("");
        history.push({ role: "assistant", content: text }, { role: "user", content: "and now count them" });
        return text;
      };
      scripted.queue = [{ fullText: "First." }, ...before, { fullText: "A reply without context." }, { fullText: "Done." }];
      expect(await reply()).toBe("First.");
      // The turn of the reply without context names another conversation with its last output, after the reply's pieces.
      const { session } = pool.resolve(request().messages, undefined, undefined, "ppt");
      const run = session.run.bind(session);
      const runs = vi.spyOn(session, "run");
      for (const _ of before) runs.mockImplementationOnce(run);
      runs.mockImplementationOnce(async (...args) => {
        const stream = await run(...args);
        const pieces = stream[Symbol.asyncIterator].bind(stream);
        stream[Symbol.asyncIterator] = async function* () {
          yield* { [Symbol.asyncIterator]: pieces };
          stream.conversationLost = true;
        };
        return stream;
      });
      logged.length = 0;
      expect(await reply()).toBe("A reply without context.");
      expect(logged.filter((line) => line.includes("has lost this conversation"))).toEqual(lines.map((line) => expect.stringMatching(line)));
      expect(await reply()).toBe("Done.");
      expect(officeAgentRuns).toHaveLength(3 + before.length);
      const [late, last] = officeAgentRuns.slice(-2);
      expect(late.text).not.toContain(content);
      expect(last.text).toContain(content);
      expect(last.conversation).not.toBe(late.conversation);
    });

    it("ends with an error chunk that has the 403's code when the agent serves the turn with another model", async () => {
      const message = "PowerPoint's agent doesn't serve claude-opus-5.5 to the signed-in account: it answers Opus55Med with Gpt62Sol (gpt-6.2-sol(ppt)). Ask for that model, or for auto(ppt).";
      scripted.queue = [{ fullText: "", result: { value: "Forbidden", errorCode: "model_not_served", message } }];
      const res = await ask("claude-opus-5.5(ppt)", { stream: true });
      expect(res.status).toBe(200);
      const chunks = await chunksOf(res);
      expect(chunks.find((c) => c.error)?.error).toEqual({ message, type: "permission_error", code: "model_not_served" });
      expect(chunks.some((c) => c.choices?.[0]?.delta?.content)).toBe(false);
      expect(officeAgentRuns).toHaveLength(1);
    });

    it("ends with an error chunk that has the 400's code when the turn is too long for the model", async () => {
      scripted.queue = [{ fullText: "", result: { value: "InternalError", errorCode: "error_llm_prompt_too_long" }, turnState: "Failed" }];
      const res = await ask("claude-sonnet-5.6(ppt)", { stream: true });
      expect(res.status).toBe(200);
      const chunks = await chunksOf(res);
      expect(chunks.find((c) => c.error)?.error).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded" });
      expect(chunks.find((c) => c.error)?.error.message).toContain("the prompt is too long for the model");
      expect(officeAgentRuns).toHaveLength(1);
    });
  });

  describe("a request whose new messages are only a tool's output (PowerPoint's agent gets a question for the next step after it)", () => {
    const LINE = "That's the result. What's the next step, or is the task complete?";
    /** A conversation's second request: the call of the first reply, its output, and what the client adds after it. */
    const second = (model: string, content: string, after: unknown[] = []) =>
      handleChatCompletion(ChatCompletionRequest.parse({
        model, tools,
        messages: [
          { role: "system", content: "sys" }, { role: "user", content },
          { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
          { role: "tool", tool_call_id: "c1", content: "a.txt" },
          ...after,
        ],
      }), pool);

    it("goes to PowerPoint's agent with a question after the output, which asks for the next step", async () => {
      const content = `list files ${Math.random()}`;
      scripted.queue = [CALL, { fullText: "Done." }];
      expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
      expect((await second("gpt-6.2-sol(ppt)", content)).status).toBe(200);
      expect(officeAgentRuns).toHaveLength(2);
      expect(officeAgentRuns[0].text).not.toContain(LINE);
      expect(officeAgentRuns[1].text.endsWith(`a.txt\n</tool_response>\n\n${LINE}`)).toBe(true);
      expect(officeAgentRuns[1].text.startsWith("<tool_response ")).toBe(true);
    });

    it("gets that question too when it is a conversation's first request, whose whole history goes in one prompt", async () => {
      scripted.queue = [{ fullText: "Done." }];
      expect((await second("gpt-6.2-sol(ppt)", `list files ${Math.random()}`)).status).toBe(200);
      expect(officeAgentRuns).toHaveLength(1);
      expect(officeAgentRuns[0].text.endsWith(`\n\n${LINE}`)).toBe(true);
      // A history that ends with the user's message has none.
      officeAgentRuns.length = 0;
      scripted.queue = [CALL];
      await ask("gpt-6.2-sol(ppt)");
      expect(officeAgentRuns[0].text).not.toContain(LINE);
    });

    it("has no such question when a message of the user follows the output", async () => {
      const content = `list files ${Math.random()}`;
      scripted.queue = [CALL, { fullText: "Done." }];
      await ask("gpt-6.2-sol(ppt)", {}, content);
      expect((await second("gpt-6.2-sol(ppt)", content, [{ role: "user", content: "and now count them" }])).status).toBe(200);
      expect(officeAgentRuns[1].text).toContain("and now count them");
      expect(officeAgentRuns[1].text).not.toContain(LINE);
    });

    it("gets the question when a system message follows the output: a turn of new messages doesn't carry it, so the output goes alone", async () => {
      for (const role of ["system", "developer"]) {
        officeAgentRuns.length = 0;
        const content = `list files ${Math.random()}`;
        scripted.queue = [CALL, { fullText: "Done." }];
        await ask("gpt-6.2-sol(ppt)", {}, content);
        expect((await second("gpt-6.2-sol(ppt)", content, [{ role, content: "The to-do list is empty." }])).status, role).toBe(200);
        expect(officeAgentRuns[1].text, role).not.toContain("The to-do list is empty.");
        expect(officeAgentRuns[1].text.startsWith("<tool_response "), role).toBe(true);
        expect(officeAgentRuns[1].text.endsWith(`a.txt\n</tool_response>\n\n${LINE}`), role).toBe(true);
      }
    });

    it("gets the question when the user message after the output has no text: it held a harness's reminder alone, which the proxy has removed", async () => {
      vi.stubEnv("M365_HARNESS_PROMPT", "lean");
      try {
        const content = `list files ${Math.random()}`;
        const claudeCode = { userAgent: "claude-cli/2.1.358 (external, cli)" };
        const opening = [{ role: "system", content: "sys" }, { role: "user", content }];
        const reminder = { role: "user", content: "<system-reminder>\nThe task tools haven't been used recently.\n</system-reminder>" };
        const next = [
          ...opening,
          { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
          { role: "tool", tool_call_id: "c1", content: "a.txt" },
          reminder,
        ];
        scripted.queue = [CALL, { fullText: "Done." }];
        expect((await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: opening }), pool, claudeCode)).status).toBe(200);
        expect((await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: next }), pool, claudeCode)).status).toBe(200);
        expect(officeAgentRuns).toHaveLength(2);
        expect(officeAgentRuns[1].text).not.toContain("task tools");
        expect(officeAgentRuns[1].text.startsWith("<tool_response ")).toBe(true);
        expect(officeAgentRuns[1].text.endsWith(`\n\n${LINE}`)).toBe(true);
        // The same reminder with a request of the user beside it is a message of the user: no question.
        officeAgentRuns.length = 0;
        const asked = `count files ${Math.random()}`;
        const withText = [{ role: "system", content: "sys" }, { role: "user", content: asked }];
        scripted.queue = [CALL, { fullText: "Done." }];
        await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: withText }), pool, claudeCode);
        await handleChatCompletion(ChatCompletionRequest.parse({
          model: "gpt-6.2-sol(ppt)", tools,
          messages: [...withText, next[2], next[3], { role: "user", content: `${reminder.content}\nand now count them` }],
        }), pool, claudeCode);
        expect(officeAgentRuns[1].text).toContain("and now count them");
        expect(officeAgentRuns[1].text).not.toContain(LINE);
      } finally {
        vi.unstubAllEnvs();
      }
    });

    it("gets the question as a conversation's first request too when system messages or a user message without text follow the output", async () => {
      for (const after of [[{ role: "system", content: "The to-do list is empty." }], [{ role: "user", content: "" }], [{ role: "user", content: "  \n" }, { role: "system", content: "The to-do list is empty." }]]) {
        officeAgentRuns.length = 0;
        scripted.queue = [{ fullText: "Done." }];
        expect((await second("gpt-6.2-sol(ppt)", `list files ${Math.random()}`, after)).status).toBe(200);
        expect(officeAgentRuns).toHaveLength(1);
        expect(officeAgentRuns[0].text).toContain("a.txt");
        expect(officeAgentRuns[0].text.endsWith(`\n\n${LINE}`), JSON.stringify(after)).toBe(true);
      }
      // A message of the user with text after the output: no question.
      officeAgentRuns.length = 0;
      scripted.queue = [{ fullText: "Done." }];
      await second("gpt-6.2-sol(ppt)", `list files ${Math.random()}`, [{ role: "user", content: "and now count them" }, { role: "system", content: "The to-do list is empty." }]);
      expect(officeAgentRuns[0].text).not.toContain(LINE);
    });

    it("has the question after the output, and before the output the note that only the first of the last reply's two calls was run", async () => {
      const content = `list files ${Math.random()}`;
      scripted.queue = [{ fullText: "```bash\nls\n```\n\n```bash\ncat a.txt\n```" }, { fullText: "Done." }];
      expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
      expect((await second("gpt-6.2-sol(ppt)", content)).status).toBe(200);
      expect(officeAgentRuns).toHaveLength(2);
      expect(officeAgentRuns[1].text).toMatch(/^\(Note: only the first of the 2 tool calls in your previous reply was run; /);
      expect(officeAgentRuns[1].text.endsWith(`a.txt\n</tool_response>\n\n${LINE}`)).toBe(true);
    });

    it("has no such question when its history goes again with a forcing prompt after it, which asks for the next step itself", async () => {
      const content = `list files ${Math.random()}`;
      // The request's turn is answered with a request to paste the files, and the forcing turn after it ends with the conversation lost.
      scripted.queue = [CALL, { fullText: "I can't access your files from here. Please paste the contents of a.txt." }, { fullText: "", conversationLost: true, unsent: true }, CALL];
      expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
      expect((await second("gpt-6.2-sol(ppt)", content)).status).toBe(200);
      expect(officeAgentRuns).toHaveLength(4);
      const [, , forcing, again] = officeAgentRuns;
      expect(forcing.text).toMatch(/^Your tools are working: /);
      expect(again.conversation).not.toBe(forcing.conversation);
      expect(again.text).toContain(content);
      expect(again.text).toContain("a.txt");
      expect(again.text.endsWith(`\n\n${forcing.text}`)).toBe(true);
      expect(again.text).not.toContain(LINE);
    });

    it("goes to Word's agent and to Excel's agent as the output alone", async () => {
      for (const model of ["gpt-6.2-sol(word)", "gpt-6.2-sol(excel)"]) {
        officeAgentRuns.length = 0;
        const content = `list files ${Math.random()}`;
        scripted.queue = [CALL, { fullText: "Done." }];
        await ask(model, {}, content);
        expect((await second(model, content)).status, model).toBe(200);
        expect(officeAgentRuns[1].text.endsWith("a.txt\n</tool_response>"), model).toBe(true);
      }
    });
  });

  it("puts no question for the next step after new messages that have no tool's output", async () => {
    const content = `list files ${Math.random()}`;
    const answer = "There is one file, a.txt.";
    scripted.queue = [{ fullText: answer }, { fullText: "Done." }];
    expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
    // What is new after the reply is one message of the user without text.
    const messages = [{ role: "system", content: "sys" }, { role: "user", content }, { role: "assistant", content: answer }, { role: "user", content: "" }];
    expect((await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages }), pool)).status).toBe(200);
    expect(officeAgentRuns).toHaveLength(2);
    expect(officeAgentRuns[1].text).toBe("<user>\n\n</user>");
  });

  describe("a reply that is the agent's remark that no change to the presentation was asked for", () => {
    const REMARK = "No PowerPoint edit was specified, so I left the presentation unchanged. Please specify which slide to edit and what to change.";
    beforeEach(() => {
      vi.stubEnv("M365_NO_CONFAB_RETRY", "");
      vi.stubEnv("M365_CONFAB_RETRIES", "1");
    });
    afterEach(() => { vi.unstubAllEnvs(); });

    it("is asked about once, in the same conversation, and the answer to that is the request's reply", async () => {
      // With the synthetic `reply` tool on, the model can write it in a ```reply block: the text in the block is read.
      // Here that text has 600 characters, the most that documentRemark takes, and the reply with its fence has more.
      // In the JSON form of the `reply` tool, the text of the call is read.
      for (const [written, replyTool] of [[REMARK, ""], ["```reply\n" + REMARK.padEnd(600, ".") + "\n```", "1"], [JSON.stringify({ tool: "reply", arguments: { text: REMARK } }), ""]]) {
        vi.stubEnv("M365_INJECT_REPLY_TOOL", replyTool);
        officeAgentRuns.length = 0;
        scripted.queue = [{ fullText: written }, CALL];
        const res = await ask("gpt-6.2-sol(ppt)");
        expect(res.status).toBe(200);
        expect((await res.json()).choices[0].message.tool_calls?.[0].function.name, written).toBe("bash");
        expect(officeAgentRuns, written).toHaveLength(2);
        expect(officeAgentRuns[1].conversation).toBe(officeAgentRuns[0].conversation);
        expect(officeAgentRuns[1].text).toBe("Your last message reached me as a remark about the open document alone, without your answer to what I sent. Only the message itself reaches me, and nothing that you write in your reasoning or as a note before it. Please send that answer again, as the message, with its whole block if it had one.");
      }
    });

    it("is passed on when the reply to the note about it is such a remark too: the agent gets one note", async () => {
      const again = "The earlier request was for a file listing. What would you like me to change in the PowerPoint?";
      scripted.queue = [{ fullText: REMARK }, { fullText: again }];
      const res = await ask("gpt-6.2-sol(ppt)");
      expect(res.status).toBe(200);
      expect((await res.json()).choices[0].message.content).toBe(again);
      expect(officeAgentRuns).toHaveLength(2);
    });

    it("is answered by the whole history in a new conversation, without the note about the remark, when the agent's session has lost the conversation by then", async () => {
      const content = `list files ${Math.random()}`;
      const second = [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ];
      scripted.queue = [CALL, { fullText: REMARK }, { fullText: "", conversationLost: true, unsent: true }, { fullText: "Done." }];
      expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: second }), pool);
      expect(res.status).toBe(200);
      expect((await res.json()).choices[0].message.content).toBe("Done.");
      expect(officeAgentRuns).toHaveLength(4);
      // The note went into the conversation that had the remark, and that turn ended unsent.
      expect(officeAgentRuns[2].text).toMatch(/^Your last message reached me as a remark about the open document alone/);
      expect(officeAgentRuns[2].conversation).toBe(officeAgentRuns[1].conversation);
      // The new conversation has no last message of the model: the history goes as a request's first prompt does.
      expect(officeAgentRuns[3].conversation).not.toBe(officeAgentRuns[1].conversation);
      expect(officeAgentRuns[3].text).toContain(content);
      expect(officeAgentRuns[3].text).not.toContain("Your last message reached me");
      expect(officeAgentRuns[3].text.endsWith("\n\nThat's the result. What's the next step, or is the task complete?")).toBe(true);
    });

    it("ends the request with a 502 when the conversation is lost a second time in it, and the next request sends the history in a new conversation", async () => {
      const content = `list files ${Math.random()}`;
      const second = [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ];
      const lost = { fullText: "", conversationLost: true, unsent: true };
      // The second request's turn ends with the conversation lost, the history that goes again is answered with the
      // remark, and the turn with the note about the remark ends with the conversation lost too. The third request
      // is the client's retry.
      scripted.queue = [CALL, lost, { fullText: REMARK }, lost, { fullText: "Done." }];
      expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: second }), pool);
      expect(res.status).toBe(502);
      const { error } = await res.json();
      expect(error).toMatchObject({ type: "upstream_error", code: "conversation_lost" });
      expect(error.message).toBe("PowerPoint's Copilot agent lost this conversation twice during the request, the second time after the proxy had sent the history again. Send the request again: its history goes in a new conversation.");
      expect(officeAgentRuns).toHaveLength(4);
      // The note's turn passed onConversationLost too: on another session it would have opened a conversation that has the note alone.
      expect(officeAgentRuns[3].text).toMatch(/^Your last message reached me as a remark about the open document alone/);
      expect(typeof (officeAgentRuns[3].turn as { onConversationLost?: unknown }).onConversationLost).toBe("function");
      const again = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: second }), pool);
      expect(again.status).toBe(200);
      expect((await again.json()).choices[0].message.content).toBe("Done.");
      expect(officeAgentRuns).toHaveLength(5);
      expect(officeAgentRuns[4].conversation).not.toBe(officeAgentRuns[3].conversation);
      expect(officeAgentRuns[4].text).toContain(content);
      expect(officeAgentRuns[4].text).not.toContain("Your last message reached me");
    });

    it("ends a streamed request with an error chunk when the conversation is lost a second time in it", async () => {
      const content = `list files ${Math.random()}`;
      const second = [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ];
      const lost = { fullText: "", conversationLost: true, unsent: true };
      scripted.queue = [CALL, lost, { fullText: REMARK }, lost, { fullText: "Done." }];
      expect((await ask("gpt-6.2-sol(ppt)", {}, content)).status).toBe(200);
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, stream: true, messages: second }), pool);
      expect(res.status).toBe(200);
      const chunks = (await res.text()).split("\n").filter((l) => l.startsWith("data: ") && l !== "data: [DONE]").map((l) => JSON.parse(l.slice(6)));
      const error = chunks.find((c) => c.error)?.error;
      expect(error).toMatchObject({ type: "upstream_error", code: "conversation_lost" });
      expect(error.message).toMatch(/^PowerPoint's Copilot agent lost this conversation twice during the request/);
      // Nothing of the remark went to the client, and the request sent four turns.
      expect(chunks.some((c) => c.choices?.[0]?.delta?.content)).toBe(false);
      expect(officeAgentRuns).toHaveLength(4);
      // The client's next request sends the history in a new conversation.
      const again = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(ppt)", tools, messages: second }), pool);
      expect((await again.json()).choices[0].message.content).toBe("Done.");
      expect(officeAgentRuns[4].conversation).not.toBe(officeAgentRuns[3].conversation);
      expect(officeAgentRuns[4].text).toContain(content);
    });

    it("on Word's agent, which has a conversation on any session, the turn after a history that went again in the same request passes no onConversationLost", async () => {
      const content = `list files ${Math.random()}`;
      const second = [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: "a.txt" },
      ];
      // The history that goes again is answered with a request to paste the files, and the forcing turn after it with a call.
      scripted.queue = [CALL, { fullText: "An answer without context.", conversationLost: true }, { fullText: "I can't access your files from here. Please paste the contents of a.txt." }, CALL];
      expect((await ask("gpt-6.2-sol(word)", {}, content)).status).toBe(200);
      const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "gpt-6.2-sol(word)", tools, messages: second }), pool);
      expect(res.status).toBe(200);
      expect((await res.json()).choices[0].message.tool_calls[0].function.name).toBe("bash");
      expect(officeAgentRuns).toHaveLength(4);
      expect(typeof (officeAgentRuns[1].turn as { onConversationLost?: unknown }).onConversationLost).toBe("function");
      expect((officeAgentRuns[3].turn as { onConversationLost?: unknown }).onConversationLost).toBeUndefined();
    });

    it("is passed on as it came when the forcing retry is off (M365_NO_CONFAB_RETRY=1)", async () => {
      vi.stubEnv("M365_NO_CONFAB_RETRY", "1");
      scripted.queue = [{ fullText: REMARK }];
      const res = await ask("gpt-6.2-sol(ppt)");
      expect((await res.json()).choices[0].message.content).toBe(REMARK);
      expect(officeAgentRuns).toHaveLength(1);
    });

    it("isn't an answer of more than 600 characters whose opening paragraph says that the presentation is unchanged: the client gets that answer, and the agent gets no second turn", async () => {
      // With its headings and its two tool blocks the answer is a document for the handler, which runs none of the examples in it.
      const opening = "I left the presentation unchanged, since you asked how to build the deck and not for an edit of it.";
      const answer = [
        opening,
        "## Install",
        "The generator needs Node 22 and one package. Install both in the project's folder, so that nothing global changes:",
        "```bash\nnpm install pptxgenjs\n```",
        "## Build",
        "The script reads `outline.md` and writes `dist/deck.pptx`. It keeps the theme of `template.pptx`, and it stops with an error when a heading has no text under it:",
        "```bash\nnode build-deck.mjs outline.md dist/deck.pptx\n```",
        "## Check",
        "Open `dist/deck.pptx`, and compare the number of slides with the number of second-level headings in the outline. The two are the same when every section was read. If they differ, look for a heading without a text.",
      ].join("\n\n");
      expect(answer.length).toBeGreaterThan(600);
      scripted.queue = [{ fullText: answer }, CALL];
      const res = await ask("gpt-6.2-sol(ppt)", {}, "How do I build the deck? Explain the steps, and don't run anything.");
      expect(res.status).toBe(200);
      const { message } = (await res.json()).choices[0];
      expect(message.tool_calls).toBeUndefined();
      expect(message.content).toBe(answer);
      expect(officeAgentRuns).toHaveLength(1);
      // The opening paragraph as the whole reply is the remark, and is asked about.
      officeAgentRuns.length = 0;
      scripted.queue = [{ fullText: opening }, CALL];
      expect((await (await ask("gpt-6.2-sol(ppt)")).json()).choices[0].message.tool_calls[0].function.name).toBe("bash");
      expect(officeAgentRuns).toHaveLength(2);
    });

    it("isn't an answer of at most 600 characters with code blocks or tool calls that also says that the presentation is unchanged: the client gets that answer, and the agent gets no second turn", async () => {
      const install = "npm install pptxgenjs";
      const build = "node build-deck.mjs outline.md dist/deck.pptx";
      const steps = ["## Install", "```bash\n" + install + "\n```", "## Build", "```bash\n" + build + "\n```"];
      const unchanged = "I left the presentation unchanged, since you asked for the steps and not for an edit of it.";
      const ahead = [unchanged, ...steps].join("\n\n");
      const after = [...steps, unchanged].join("\n\n");
      const tildes = [unchanged, ...steps].join("\n").replaceAll("```", "~~~");
      const inMarkdown = [unchanged, "````markdown\n" + steps.join("\n\n") + "\n````"].join("\n\n");
      const jsonCalls = [unchanged, "## Install", JSON.stringify({ tool: "bash", arguments: { command: install } }), "## Build", JSON.stringify({ tool: "bash", arguments: { command: build } })].join("\n");
      const noTool = [unchanged, "~~~text\n" + install + "\n" + build + "\n~~~"].join("\n\n");
      // What the model writes, what the client gets, and M365_INJECT_REPLY_TOOL.
      const cases: Array<[written: string, forClient: string, replyTool: string]> = [
        // With its headings and its two tool blocks the answer is a document for the handler, as the long one above is.
        [ahead, ahead, ""],
        [after, after, ""],
        // Tilde fences and no blank line: the opening paragraph that the give-up checks read is the whole answer.
        [tildes, tildes, ""],
        // The two blocks inside a Markdown block, where the handler reads no tool block.
        [inMarkdown, inMarkdown, ""],
        // A tilde fence that names no tool, where it reads none either.
        [noTool, noTool, ""],
        // Two calls in the JSON form.
        [jsonCalls, jsonCalls, ""],
        // With the synthetic `reply` tool on, a model writes such an answer in a ```reply block, and the client gets the text in the block.
        ["```reply\n" + ahead + "\n```", ahead, "1"],
        ["```reply\n" + after + "\n```", after, "1"],
        // The JSON form of the `reply` tool.
        [JSON.stringify({ tool: "reply", arguments: { text: ahead } }), ahead, ""],
      ];
      for (const [written, forClient, replyTool] of cases) {
        expect(written.length, written).toBeLessThanOrEqual(600);
        vi.stubEnv("M365_INJECT_REPLY_TOOL", replyTool);
        officeAgentRuns.length = 0;
        scripted.queue = [{ fullText: written }, CALL];
        const res = await ask("gpt-6.2-sol(ppt)", {}, "How do I build the deck? Explain the steps, and don't run anything.");
        const { message } = (await res.json()).choices[0];
        expect(message.tool_calls, written).toBeUndefined();
        expect(message.content, written).toBe(forClient);
        expect(officeAgentRuns, written).toHaveLength(1);
      }
    });

    it("is answered with the note about the remark when it also reads as a give-up, and with the prompt about a remote artifact when it also has a link to one", async () => {
      const { looksLikeConfabulation, looksLikeRemoteArtifactCompletion, officeAgentFor, officeAgentWorkflowOf } = await import("@m365-copilot/core");
      for (const { reply, readsAs, next } of [
        { reply: "I can't access your files from here, so I left the presentation unchanged. Please paste the contents of a.txt.", readsAs: looksLikeConfabulation, next: /^Your last message reached me as a remark about the open document alone/ },
        { reply: "I left the presentation unchanged. The list of the files is in [files.txt](sandbox:/mnt/data/files.txt).", readsAs: looksLikeRemoteArtifactCompletion, next: /^The patch or download link you produced exists only in M365's remote environment/ },
      ]) {
        expect(officeAgentWorkflowOf(officeAgentFor("ppt")!).documentRemark!(reply), reply).toBe(true);
        expect(readsAs(reply), reply).toBe(true);
        officeAgentRuns.length = 0;
        scripted.queue = [{ fullText: reply }, CALL];
        expect((await (await ask("gpt-6.2-sol(ppt)")).json()).choices[0].message.tool_calls[0].function.name, reply).toBe("bash");
        expect(officeAgentRuns, reply).toHaveLength(2);
        expect(officeAgentRuns[1].text, reply).toMatch(next);
      }
    });

    it("is the reply on Word's agent and on Excel's agent, whose workflow has no such remark", async () => {
      for (const model of ["gpt-6.2-sol(word)", "gpt-6.2-sol(excel)"]) {
        officeAgentRuns.length = 0;
        scripted.queue = [{ fullText: REMARK }];
        const res = await ask(model);
        expect((await res.json()).choices[0].message.content, model).toBe(REMARK);
        expect(officeAgentRuns, model).toHaveLength(1);
      }
    });
  });
});

describe("Word's agent as a backend (§78)", () => {
  const tools = [{ type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } }];
  const CALL = { fullText: "```bash\nls\n```" };
  const USED_UP = { fullText: "", result: { value: "OutOfCredits", errorCode: "opus_turn_limit", message: "Word's allowance for Opus55 is used up: 40 of 40 turns for the day (opus_turn_limit); the server would have answered with auto." } };
  const CHAT_REFUSAL_TEXT = "You\u2019ve used your available priority access to the Opus model for today. You can choose another available model or wait until tomorrow to use the Opus model again.";
  let pool = new SessionPool();
  const opener = () => `list files ${Math.random()}`;
  const ask = (model: string, content = opener(), extra: Record<string, unknown> = {}) =>
    handleChatCompletion(ChatCompletionRequest.parse({ model, tools, messages: [{ role: "system", content: "sys" }, { role: "user", content }], ...extra }), pool);
  /** The same conversation's next request: the reply to `content` was a bash call, and its result is `output`. */
  const followUp = (model: string, content: string, output: string) =>
    handleChatCompletion(ChatCompletionRequest.parse({
      model, tools,
      messages: [
        { role: "system", content: "sys" }, { role: "user", content },
        { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "bash", arguments: "{\"command\":\"ls\"}" } }] },
        { role: "tool", tool_call_id: "c1", content: output },
      ],
    }), pool);

  beforeEach(() => {
    scripted.result = null;
    scripted.queue = [];
    scripted.models = [];
    scripted.texts = [];
    scripted.agentFlags = [];
    officeAgentRuns.length = 0;
    pool = new SessionPool();
  });
  afterEach(() => {
    for (const name of ["M365_BACKENDS", "M365_OPUS_FALLBACK_MODEL", "M365_SONNET_FALLBACK_MODEL"]) delete process.env[name];
    resetPriorityAccessState();
    scripted.queue = [];
    scripted.usedUp = null;
  });

  it("refuses a (word) ID when M365_BACKENDS doesn't list word, without sending a turn", async () => {
    process.env.M365_BACKENDS = "chat,cowork";
    const res = await ask("claude-opus-5.5(word)");
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatchObject({ code: "model_backend_not_enabled", param: "model" });
    expect(officeAgentRuns).toEqual([]);
  });

  it("still answers when the account's daily turns on the `chat` backend are used up, and that backend's 429 says so", async () => {
    const LIMIT = "You\u2019ve used your daily chat limit. Please try again tomorrow.";
    scripted.queue = [{ fullText: LIMIT, result: { value: "OutOfCredits", message: LIMIT, errorCode: "TotalTurnDailyQuotaExhausted" } }];
    const refused = await ask("gpt-5.5");
    expect(refused.status).toBe(429);
    const { code, message } = (await refused.json()).error;
    expect(code).toBe("daily_turn_quota_exhausted");
    expect(message).toContain("every model of the `chat` backend is refused until");
    expect(message).toContain("Image generation still works, and so do Word's Copilot agent (the `(word)` models that it serves the account), Excel's Copilot agent (the `(excel)` models that it serves the account) and PowerPoint's Copilot agent (the `(ppt)` models that it serves the account). Upstream said");
    scripted.queue = [CALL];
    expect((await ask("claude-opus-5.5(word)")).status).toBe(200);
    expect(officeAgentRuns).toHaveLength(1);
    // A proxy names only the backends it has.
    process.env.M365_BACKENDS = "chat,word,excel";
    expect((await (await ask("gpt-5.5")).json()).error.message).toContain("Image generation still works, and so do Word's Copilot agent (the `(word)` models that it serves the account) and Excel's Copilot agent (the `(excel)` models that it serves the account). Upstream said");
    process.env.M365_BACKENDS = "chat,word";
    expect((await (await ask("gpt-5.5")).json()).error.message).toContain("Image generation still works, and so does Word's Copilot agent (the `(word)` models that it serves the account). Upstream said");
    process.env.M365_BACKENDS = "chat";
    expect((await (await ask("gpt-5.5")).json()).error.message).toContain("Image generation still works. Upstream said");
  });

  it("gives every (word) model the relay_answer framing, Sonnet 5.5 too, whose default on the `chat` backend is relay", async () => {
    for (const model of ["auto(word)", "claude-sonnet-5.5(word)", "claude-opus-5.5(word)", "gpt-6.2-sol(word)", "NotInTheTable(word)"]) {
      scripted.queue = [CALL];
      expect((await ask(model)).status, model).toBe(200);
      expect(officeAgentRuns.at(-1)!.text, model).toContain("Your answer to each of my messages is just a single ```bash block");
    }
    // On the `chat` backend the same model keeps its own default.
    scripted.queue = [CALL];
    await ask("claude-sonnet-5.5");
    expect(scripted.texts.at(-1)).toContain("guide me through this from my terminal, one command at a time");
    expect(scripted.texts.at(-1)).not.toContain("put as much as you can into one block");
  });

  it("runs a (word) ID on Word's agent: its model, no tool agent, the turn budget's wait, the request's effort, what is left of Word's allowances in usage, the ID echoed", async () => {
    scripted.queue = [{ ...CALL, metering: { ClaudeOpusQueryDaily: 40, ClaudeOpus55QueryDailyWord: 37, ClaudeOpus55QueryWeeklyWord: 43, ClaudeSonnet55DailyWord: 78 } }];
    const budgetCalls = scripted.awaitTurnBudgetCalls.length;
    const res = await ask("claude-opus-5.5(word)", opener(), { reasoning_effort: "high" });
    expect(res.status).toBe(200);
    const body = await res.json();
    expect(body.model).toBe("claude-opus-5.5(word)");
    expect(body.choices[0].message.tool_calls[0].function.name).toBe("bash");
    expect(body.usage).toMatchObject({ x_m365_word_opus55_daily_remaining: 37, x_m365_word_opus55_weekly_remaining: 43, x_m365_word_sonnet55_daily_remaining: 78, x_m365_content_origin: "Word/claude-opus-5.5" });
    expect(body.usage.x_m365_opus_daily_remaining).toBeUndefined(); // the `chat` backend's own
    expect(body.usage.x_m365_conversation_max).toBeUndefined();
    expect(officeAgentRuns).toEqual([expect.objectContaining({ app: "word", model: "claude-opus-5.5", useAgent: false, turn: expect.objectContaining({ reasoningEffort: "high" }) })]);
    expect(scripted.awaitTurnBudgetCalls.length).toBe(budgetCalls + 1); // one throttle for the turns of the `chat` backend and Word's (§78 F238)
  });

  it("continues a Word conversation with what is new, and sends a long turn whole", async () => {
    const content = `${"x".repeat(600_000)} ${Math.random()}`;
    scripted.queue = [CALL, { fullText: "Done." }];
    await ask("auto(word)", content);
    const res = await followUp("auto(word)", content, "a.txt");
    expect(res.status).toBe(200);
    expect(officeAgentRuns).toHaveLength(2);
    expect(officeAgentRuns[0].text.length).toBeGreaterThan(600_000); // one turn, not parts
    expect(officeAgentRuns[1].text).toContain("a.txt");
    expect(officeAgentRuns[1].text).not.toContain("xxxxxxxx");
    expect(officeAgentRuns[1].conversation).toBe(officeAgentRuns[0].conversation);
  });

  it("answers requests on the `chat` backend, Word's agent, Excel's agent and PowerPoint's agent at once: each in a conversation of its own, in whichever order their turns end", async () => {
    const MODELS = ["gpt-5.5", "auto(word)", "auto(excel)", "auto(ppt)"] as const;
    /** One client per backend: its history, and the conversation that each of its turns went into. */
    const clients = MODELS.map((model) => ({ model, messages: [{ role: "user", content: `${model}: ${opener()}` }] as any[], conversations: [] as string[] }));
    /** Send every client's next request, each once the one before it has a turn going, then end the turns in `order`. */
    const round = async (order: readonly number[], reply: (model: string) => string) => {
      const [before, textsBefore] = [scripted.runs, scripted.texts.length];
      const end: Array<() => void> = [];
      const responses: Array<Promise<Response>> = [];
      for (const [i, client] of clients.entries()) {
        scripted.queue.push({ fullText: reply(client.model), hold: new Promise<void>((resolve) => { end[i] = resolve; }) });
        responses.push(handleChatCompletion(ChatCompletionRequest.parse({ model: client.model, messages: [...client.messages] }), pool));
        await vi.waitFor(() => expect(scripted.runs).toBe(before + i + 1));
        client.conversations.push(scripted.convs.at(-1)!);
      }
      // Four turns are going on, and none has ended: no request waited for another backend's turn.
      const sent = scripted.texts.slice(textsBefore);
      for (const i of order) {
        end[i]!();
        const res = await responses[i]!;
        expect(res.status, clients[i]!.model).toBe(200);
        const message = (await res.json()).choices[0].message;
        expect(message.content, clients[i]!.model).toBe(reply(clients[i]!.model));
        clients[i]!.messages.push(message, { role: "user", content: `${clients[i]!.model}: go on` });
      }
      return sent;
    };
    const first = await round([2, 0, 3, 1], (model) => `First reply on ${model}.`);
    // Each turn carried its own client's message, and went to its own backend.
    for (const [i, client] of clients.entries()) expect(first[i], client.model).toContain(client.messages[0].content);
    expect(officeAgentRuns.map((r) => r.app)).toEqual(["word", "excel", "ppt"]);
    expect(new Set(clients.map((c) => c.conversations[0])).size).toBe(4);
    // The next turn of each goes on in its conversation, with what is new alone, while the others' turns go on.
    const second = await round([1, 3, 2, 0], (model) => `Second reply on ${model}.`);
    for (const [i, client] of clients.entries()) {
      expect(client.conversations[1], client.model).toBe(client.conversations[0]);
      expect(second[i], client.model).toContain(`${client.model}: go on`);
      for (const other of clients) expect(second[i], client.model).not.toContain(other.messages[0].content);
    }
    expect(officeAgentRuns.map((r) => r.app)).toEqual(["word", "excel", "ppt", "word", "excel", "ppt"]);
    expect(pool.size).toBe(4);
  });

  describe("a client that names models of several backends", () => {
    const FAILED = { fullText: "", messageType: "Disengaged", result: { value: "Disengaged", errorCode: "error_rai_policy_violation" } };
    const PAIRS = [["auto(word)", "gpt-5.5"], ["gpt-5.5", "auto(word)"], ["gpt-6.2-sol(cowork)", "auto(word)"], ["auto(excel)", "gpt-5.5"], ["auto(word)", "auto(excel)"], ["auto(ppt)", "gpt-5.5"], ["auto(excel)", "auto(ppt)"]] as const;
    /** One session of a client: it sends its whole history with each request, and keeps it as it is when the request fails. */
    const session = (content: string) => {
      const messages: any[] = [{ role: "user", content }];
      /** Ask `model`, whose turn ends as `reply`, and go on with `next`. Resolves to what was sent, and into which conversation. */
      const ask = async (model: string, reply: string | (typeof scripted.queue)[number], next = "") => {
        scripted.queue.push(typeof reply === "string" ? { fullText: reply } : reply);
        const res = await handleChatCompletion(ChatCompletionRequest.parse({ model, messages: [...messages] }), pool);
        const sent = { status: res.status, text: scripted.texts.at(-1)!, conversation: scripted.convs.at(-1)! };
        if (res.status === 200) messages.push((await res.json()).choices[0].message, { role: "user", content: next });
        return sent;
      };
      return { messages, ask };
    };

    it.each(PAIRS)("sends the whole history when it comes back to %s after %s has answered, and then what is new", async (first, second) => {
      const s = session(opener());
      await s.ask(first, "The first reply.", "Which options are there?");
      await s.ask(second, "Options A and B.", "Take option B.");
      const history = s.messages.map((m) => m.content);
      const back = await s.ask(first, "Done.", "And then?");
      for (const content of history) expect(back.text).toContain(content);
      // A request that the other backend doesn't answer changes nothing.
      expect((await s.ask(second, FAILED)).status).toBe(502);
      const next = await s.ask(first, "Nothing more.", "Any other options?");
      expect(next.conversation).toBe(back.conversation);
      expect(next.text).toContain("And then?");
      expect(next.text).not.toContain("Options A and B.");
    });

    it.each(PAIRS)("sends %s the reply of %s that the client kept in place of its own", async (first, second) => {
      const s = session(opener());
      await s.ask(first, "The reply it doesn't keep.");
      s.messages.length = 1;
      await s.ask(second, "The reply it keeps.", "Go on.");
      const history = [...s.messages];
      await s.ask(second, "Another one it doesn't keep.");
      s.messages.length = history.length;
      const { text } = await s.ask(first, "Done.");
      for (const m of history) expect(text).toContain(m.content);
      expect(text).not.toContain("doesn't keep");
    });

    it.each(PAIRS)("goes on in both conversations of two sessions that opened with the same message on %s and %s", async (first, second) => {
      const opening = opener();
      const [a, b] = [session(opening), session(opening)];
      const conversations = [(await a.ask(first, "The first reply.", "a2")).conversation, ""];
      for (const turn of [2, 3, 4]) {
        // The other session is one turn behind, and its request comes while this one's turn runs.
        let running!: ReturnType<typeof a.ask>;
        const go = await new Promise<() => void>((waits) => {
          scripted.gate = { then: waits } as unknown as Promise<void>;
          running = a.ask(first, `One reply of turn ${turn}`, `a${turn + 1}`);
        });
        scripted.gate = null;
        const other = await b.ask(second, `Another of turn ${turn}`, `b${turn}`);
        go();
        for (const [i, sent] of [await running, other].entries()) {
          if (conversations[i]) expect(sent.text).not.toContain(opening);
          conversations[i] ||= sent.conversation;
          expect(sent.conversation).toBe(conversations[i]);
        }
      }
    });

    it.each(PAIRS)("a session that moves to %s from %s doesn't join the one that opened with the same message there", async (first, second) => {
      const opening = opener();
      const [there, moves] = [session(opening), session(opening)];
      const before = await there.ask(first, "There 1", "there 2");
      await moves.ask(second, "Moves 1", "moves 2");
      expect((await moves.ask(second, FAILED)).status).toBe(502); // its conversation starts anew
      for (let i = 0; i < 3; i++) expect((await moves.ask(first, FAILED)).status).toBe(502);
      const moved = await moves.ask(first, "Moved", "moves 3");
      expect(moved.conversation).not.toBe(before.conversation);
      expect(moved.text).toContain("Moves 1");
      expect(pool.size).toBe(3); // one for the requests that failed too
      const after = await there.ask(first, "There 2", "there 3");
      expect(after.conversation).toBe(before.conversation);
      expect(after.text).not.toContain(opening);
      // The longer session's request doesn't hide the reply that the other one got here.
      for (const i of [3, 4]) await there.ask(first, `There ${i}`, `there ${i + 1}`);
      expect((await moves.ask(second, "Back", "moves 4")).text).toContain("Moved");
    });

    it("takes a message that the client wrote itself for another backend's reply only after a request to one", async () => {
      const s = session(opener());
      await s.ask("gpt-5.5", "The first reply.", "two");
      await s.ask("auto(word)", "The second reply.", "three");
      await s.ask("gpt-5.5", "The third reply.", "four");
      s.messages.push({ role: "assistant", content: "(The request failed: timed out.)" }, { role: "user", content: "Once more." });
      const { text } = await s.ask("gpt-5.5", "The fourth reply.");
      expect(text).toContain("Once more.");
      expect(text).not.toContain("The first reply.");
    });

    it("goes on with what is new for a client that changes the replies in its history, also after it has come back", async () => {
      const s = session(opener());
      const changed = async (model: string, reply: string, next: string) => {
        const sent = await s.ask(model, reply, next);
        s.messages.at(-2).content += " (edited)";
        return sent;
      };
      const start = await changed("auto(word)", "One.", "two");
      const second = await changed("auto(word)", "Two.", "three");
      expect(second.conversation).toBe(start.conversation);
      await changed("gpt-5.5", "Three.", "four");
      const back = await changed("auto(word)", "Four.", "five");
      expect(back.text).toContain("Three.");
      const next = await changed("auto(word)", "Five.", "six");
      expect(next.conversation).toBe(back.conversation);
      expect(next.text).not.toContain("Three.");
    });
  });

  it("answers a used-up allowance with the 429 and then answers that model itself until the reset", async () => {
    scripted.queue = [USED_UP];
    const res = await ask("claude-opus-5.5(word)");
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ code: "priority_access_exhausted", param: "day", type: "rate_limit_error" });
    expect(err.message).toMatch(/allowance of Word's Copilot agent for claude-opus-5.5 is used up for today/);
    expect(Number(res.headers.get("Retry-After"))).toBeGreaterThan(0);
    officeAgentRuns.length = 0;
    expect((await ask("claude-opus-5.5(word)")).status).toBe(429);
    expect(officeAgentRuns).toEqual([]);
    // Word's other models, and the `chat` backend's Opus 5.5, count on allowances of their own.
    scripted.queue = [CALL, CALL];
    expect((await ask("claude-sonnet-5.5(word)")).status).toBe(200);
    expect((await ask("claude-opus-5.5")).status).toBe(200);
  });

  it("has the counts of the model's allowance refreshed on every request, an answered 429 included, and on no other backend's", async () => {
    allowanceReads.length = 0;
    scripted.queue = [CALL, USED_UP, CALL];
    await ask("claude-sonnet-5.5(word)");
    await ask("claude-opus-5.5(word)");
    await ask("claude-opus-5.5(word)"); // answered without a turn
    await ask("claude-opus-5.5");
    expect(allowanceReads).toEqual(["claude-sonnet-5.5(word)", "claude-opus-5.5(word)", "claude-opus-5.5(word)"]);
  });

  it("answers the 429 without a turn while the counts leave the model none, and serves it again when they don't", async () => {
    scripted.usedUp = { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "no turn is left for the day (ClaudeOpus55QueryDailyWord is 0, ClaudeOpus55QueryWeeklyWord 43)" };
    const res = await ask("claude-opus-5.5(word)", opener(), { stream: true });
    expect(res.status).toBe(429); // known before the turn, so a streamed request gets the status too
    const err = (await res.json()).error;
    expect(err).toMatchObject({ code: "priority_access_exhausted", param: "day" });
    expect(err.message).toContain("no turn is left for the day (ClaudeOpus55QueryDailyWord is 0");
    expect(officeAgentRuns).toEqual([]);
    scripted.usedUp = null;
    scripted.queue = [CALL];
    expect((await ask("claude-opus-5.5(word)")).status).toBe(200);
  });

  it("runs a saved script on a used-up allowance: that takes no turn", async () => {
    const platform = process.platform;
    Object.defineProperty(process, "platform", { value: "win32" });
    try {
      const write = { type: "function", function: { name: "write", parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } } } } };
      const messages: any[] = [{ role: "system", content: "<cwd>\nC:/work/proj\n</cwd>" }, { role: "user", content: opener() }];
      const send = () => handleChatCompletion(ChatCompletionRequest.parse({ model: "claude-opus-5.5(word)", tools: [...tools, write], messages }), pool);
      scripted.queue = [{ fullText: `\`\`\`bash\npy - <<'EOF'\nprint(${"1+".repeat(5000)}1)\nEOF\n\`\`\`` }];
      const saved = (await (await send()).json()).choices[0].message;
      expect(saved.tool_calls[0].function.name).toBe("write");
      scripted.usedUp = { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "no turn is left for the day" }; // that turn took the last unit
      messages.push({ role: "assistant", content: null, tool_calls: saved.tool_calls }, { role: "tool", tool_call_id: saved.tool_calls[0].id, content: "wrote it" });
      const ran = await send();
      expect(ran.status).toBe(200);
      const call = (await ran.json()).choices[0].message.tool_calls[0];
      expect(JSON.parse(call.function.arguments).command).toMatch(/^bash 'C:\/work\/proj\/m365-cmd-/);
      messages.push({ role: "assistant", content: null, tool_calls: [call] }, { role: "tool", tool_call_id: call.id, content: "10001" });
      expect((await send()).status).toBe(429); // its result needs a turn
      expect(officeAgentRuns).toHaveLength(1);
    } finally {
      Object.defineProperty(process, "platform", { value: platform });
    }
  });

  it("answers the 429 for both models that share an allowance", async () => {
    scripted.queue = [USED_UP];
    expect((await ask("claude-opus-5(word)")).status).toBe(429);
    expect((await ask("claude-opus-4.8(word)")).status).toBe(429);
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("answers a request that the turn budget holds back with its 429, without a turn", async () => {
    try {
      for (const [reason, code] of [["throttle hold", "m365_throttle_hold"], ["refill", "m365_turn_budget"]] as const) {
        scripted.budgetHold = new TurnBudgetHold(reason, 30 * 60_000, Date.now());
        const res = await ask("auto(word)");
        expect(res.status).toBe(429);
        expect(res.headers.get("Retry-After")).toBe("1800");
        expect((await res.json()).error.code).toBe(code);
      }
      expect(officeAgentRuns).toEqual([]);
    } finally {
      scripted.budgetHold = null;
    }
  });

  it("answers a turn that the turn budget holds back when it would be sent again with that 429 too", async () => {
    scripted.queue = [{ fullText: "", fails: new TurnBudgetHold("throttle hold", 30 * 60_000, Date.now()) }];
    const res = await ask("auto(word)");
    expect(res.status).toBe(429);
    expect(res.headers.get("Retry-After")).toBe("1800");
    expect((await res.json()).error.code).toBe("m365_throttle_hold");
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("continues a conversation that opened with more than Chathub keeps for the model of that name, and so does the agent runtime", async () => {
    for (const [model, texts] of [["gpt-6.2-sol(word)", () => officeAgentRuns.map((r) => r.text)], ["gpt-6.2-sol(cowork)", () => runtimeRuns.map((r) => r.text)]] as const) {
      runtimeRuns.length = 0;
      pool = new SessionPool();
      pool.noteUnkeptOpening("gpt-6.2-sol", 250_000);
      const content = `${opener()} ${"x".repeat(300_000)}`;
      scripted.queue = [CALL, { fullText: "Done." }];
      await ask(model, content);
      expect((await followUp(model, content, "a.txt")).status, model).toBe(200);
      expect(texts()).toHaveLength(2);
      expect(texts()[1], model).toContain("a.txt");
      expect(texts()[1].length, model).toBeLessThan(10_000);
    }
  });

  it("serves no other model for a used-up Word allowance: the two fallback variables apply to the chat backend only", async () => {
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    process.env.M365_SONNET_FALLBACK_MODEL = "claude-sonnet-5";
    for (const model of ["claude-opus-5.5(word)", "claude-sonnet-5.5(word)"]) {
      scripted.queue = [USED_UP];
      scripted.models = [];
      officeAgentRuns.length = 0;
      expect((await ask(model)).status, model).toBe(429); // the turn that was refused
      expect((await ask(model)).status, model).toBe(429); // and the next request, without a turn
      expect(officeAgentRuns, model).toHaveLength(1);
      expect(scripted.models, model).toHaveLength(1);
    }
  });

  it("takes no Word reply for the `chat` backend's refusal by its text, and applies none of that backend's ceiling to its length", async () => {
    scripted.queue = [{ fullText: CHAT_REFUSAL_TEXT }, { fullText: "x".repeat(20_000) }];
    const res = await ask("claude-opus-5.5(word)", opener(), { tools: undefined });
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.content).toBe(CHAT_REFUSAL_TEXT);
    expect((await (await ask("claude-opus-5.5(word)", opener(), { tools: undefined })).json()).choices[0].finish_reason).toBe("stop");
    scripted.queue = [{ fullText: "x".repeat(20_000) }];
    const streamed = await (await ask("claude-opus-5.5(word)", opener(), { tools: undefined, stream: true })).text();
    expect([...streamed.matchAll(/"finish_reason":"(\w+)"/g)].map((m) => m[1])).toEqual(["stop"]);
  });

  it("answers a turn billed by credits that the account can't pay with, or has used up, with a 403", async () => {
    for (const [i, errorCode] of ["billing_access_denied", "disabled_by_billing", "error_metering_consumer_credits_exhausted"].entries()) {
      scripted.queue = [{ fullText: "", result: { value: "Forbidden", errorCode, message: "M365 bills Word's ClaudeSlot13 by Copilot credits, and the signed-in account can't pay with them." } }];
      const res = await ask("claude-fable-5.2(word)_credit");
      expect(res.status, errorCode).toBe(403);
      expect((await res.json()).error).toMatchObject({ type: "permission_error", code: "credits_unavailable", param: errorCode });
      expect(officeAgentRuns).toHaveLength(i + 1); // no retry
    }
  });

  it("has a turn wait for the turn budget, but not one that the model contract refuses, which isn't sent", async () => {
    const result = { value: "Forbidden", errorCode: "billing_access_denied", message: "M365 bills Word's ClaudeSlot13 by Copilot credits, and the signed-in account can't pay with them." };
    for (const refused of [false, true]) {
      scripted.refusedByContract = refused;
      scripted.awaitTurnBudgetCalls = [];
      scripted.queue = [{ fullText: "", result }];
      const res = await ask("claude-fable-5.2(word)_credit");
      scripted.refusedByContract = false;
      expect(res.status).toBe(403);
      expect(scripted.awaitTurnBudgetCalls, `refused by the contract: ${refused}`).toHaveLength(refused ? 0 : 1);
    }
  });

  it("re-sends the whole history in a fresh conversation when the server no longer has the conversation", async () => {
    const content = `${opener()} ${"x".repeat(250_000)}`;
    scripted.queue = [CALL, { fullText: "An answer without context.", conversationLost: true }, { fullText: "Done." }];
    await ask("auto(word)", content);
    const res = await followUp("auto(word)", content, "a.txt");
    expect(res.status).toBe(200);
    expect((await res.json()).choices[0].message.content).toBe("Done.");
    expect(officeAgentRuns).toHaveLength(3);
    expect(officeAgentRuns[1].text).not.toContain(content);
    expect(officeAgentRuns[2].text).toContain(content);
    expect(officeAgentRuns[2].text).toContain("a.txt");
    expect(officeAgentRuns[2].conversation).not.toBe(officeAgentRuns[0].conversation);
    // The turn sent into the lost conversation was stopped before its reply: the agent
    // says so with the turn's first annotation, and a Claude entry's reply comes whole at the end.
    expect(officeAgentRuns[1].yielded).toBe(0);
    expect(scripted.signals.at(-2)?.aborted).toBe(true);
    // It says nothing of the length that Chathub keeps.
    expect(pool.unkeptOpeningChars("auto")).toBe(Infinity);
  });

  // Opus 4.8 is for premium accounts only on the `chat` backend, which sends its failed turns once.
  it.each(["auto(word)", "claude-opus-4.8(word)"])("re-sends a failed turn on %s once in a fresh conversation, then says that Word's agent failed it", async (model) => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const failed = { fullText: "", result: { value: "InternalError", errorCode: "AgentDisengaged", message: "Something went wrong. Please try again in a moment or start a new chat." }, turnState: "Failed" };
      scripted.queue = [failed, failed];
      const pending = ask(model);
      await vi.runAllTimersAsync();
      const res = await pending;
      expect(res.status).toBe(502);
      const { error } = await res.json();
      expect(error.message).toMatch(/^Word's Copilot agent failed this turn twice \(AgentDisengaged: Something went wrong/);
      expect(error.type).toBe("upstream_error");
      expect(officeAgentRuns).toHaveLength(2);
      expect(officeAgentRuns[1].conversation).not.toBe(officeAgentRuns[0].conversation);
    } finally {
      vi.useRealTimers();
    }
  });

  it("answers a failed turn of a million characters as too long, without sending it again", async () => {
    const failed = { fullText: "", result: { value: "InternalError", errorCode: "AgentDisengaged", message: "Something went wrong. Please try again in a moment or start a new chat." }, turnState: "Failed" };
    scripted.queue = [failed];
    const res = await ask("auto(word)", `${opener()} ${"x".repeat(1_000_000)}`);
    expect(res.status).toBe(400);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: "AgentDisengaged" });
    expect(err.message).toMatch(/^Word's Copilot agent failed this turn \(AgentDisengaged: Something went wrong.*\), which carried \d+ characters\. It fails this way when the prompt is too long for the model\. /);
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("sends a turn of that length again when it failed in another way", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      scripted.queue = [{ fullText: "", result: { value: "InternalError", errorCode: "error_llm_error" }, turnState: "Failed" }, { fullText: "Done." }];
      const pending = ask("auto(word)", `${opener()} ${"x".repeat(1_000_000)}`);
      await vi.runAllTimersAsync();
      expect((await pending).status).toBe(200);
      expect(officeAgentRuns).toHaveLength(2);
    } finally {
      vi.useRealTimers();
    }
  });

  it.each([["gpt-6.2-sol(word)", "Word"], ["gpt-6.2-sol(excel)", "Excel"]])("answers a turn of any length on %s that the agent ended as too long for the model, or whose message the session refused as too large, with a 400 context_length_exceeded, and doesn't send it again", async (model, app) => {
    for (const [result, said] of [
      [{ value: "InternalError", errorCode: "error_llm_prompt_too_long" }, "It fails this way when the prompt is too long for the model, the conversation before the turn included. Compact the conversation, or use a model that reads more."],
      [{ value: "InternalError", errorCode: "message_too_large", message: "AugLoop refused the turn's signal, of 3000000 characters, as too large (413 payload too large)." }, "The prompt is too long for one message of the app's session, whichever model the turn names. Compact the conversation."],
    ] as const) {
      officeAgentRuns.length = 0;
      scripted.queue = [{ fullText: "", result: { ...result }, turnState: "Failed" }];
      const res = await ask(model);
      expect(res.status, result.errorCode).toBe(400);
      const err = (await res.json()).error;
      expect(err, result.errorCode).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: result.errorCode });
      expect(err.message.startsWith(`${app}'s Copilot agent failed this turn (${result.errorCode}`), result.errorCode).toBe(true);
      expect(err.message.endsWith(` characters. ${said}`), result.errorCode).toBe(true);
      expect(officeAgentRuns, result.errorCode).toHaveLength(1);
    }
  });

  it.each([["auto(word)", "Word"], ["auto(excel)", "Excel"]])("answers a turn of a million characters on %s that ended with error_container_session_execution_error as too long, without sending it again", async (model, app) => {
    // The status was seen on PowerPoint's agent alone.
    scripted.queue = [{ fullText: "", result: { value: "InternalError", errorCode: "error_container_session_execution_error" }, turnState: "Failed" }];
    const res = await ask(model, `${opener()} ${"x".repeat(1_000_000)}`);
    expect(res.status).toBe(400);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ type: "invalid_request_error", code: "context_length_exceeded", param: "error_container_session_execution_error" });
    expect(err.message.startsWith(`${app}'s Copilot agent failed this turn (error_container_session_execution_error), which carried `)).toBe(true);
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("asks once, in the same conversation, for a reply that came without text", async () => {
    // As seen: the model wrote the tool block into its reasoning, where the server had replaced each run of spaces by one.
    scripted.queue = [{ fullText: "", reasoning: ["```bash\npython3 - <<'PY'\nif True:\n print(1)\nPY\n```"] }, { fullText: "```bash\npython3 - <<'PY'\nif True:\n    print(1)\nPY\n```" }];
    const content = opener();
    const res = await ask("auto(word)", content);
    expect(res.status).toBe(200);
    const [call] = (await res.json()).choices[0].message.tool_calls;
    expect(JSON.parse(call.function.arguments).command).toContain("\n    print(1)\n");
    expect(officeAgentRuns).toHaveLength(2);
    expect(officeAgentRuns[1].conversation).toBe(officeAgentRuns[0].conversation);
    expect(officeAgentRuns[1].text).toMatch(/^Your last message reached me with no text in it\. /);
    // The next request goes on in that conversation, with its new messages only.
    scripted.queue = [{ fullText: "Done." }];
    expect((await followUp("auto(word)", content, "1")).status).toBe(200);
    expect(officeAgentRuns).toHaveLength(3);
    expect(officeAgentRuns[2].conversation).toBe(officeAgentRuns[0].conversation);
    expect(officeAgentRuns[2].text).not.toContain("guide me through this from my terminal");
  });

  it("asks for it without the request's attachments, which the turn before had", async () => {
    scripted.queue = [{ fullText: "" }, { fullText: "A chart." }];
    const image = { type: "image_url", image_url: { url: "data:image/png;base64,iVBORw0KGgo=" } };
    const res = await handleChatCompletion(ChatCompletionRequest.parse({ model: "auto(word)", messages: [{ role: "user", content: [{ type: "text", text: opener() }, image] }] }), pool);
    expect(res.status).toBe(200);
    expect(officeAgentRuns.map((r) => r.images.length)).toEqual([1, 0]);
  });

  it("asks for it in a streamed response too: the reasoning once, then the reply", async () => {
    scripted.queue = [{ fullText: "", reasoning: ["```bash\nls\n```"] }, { fullText: "```bash\nls\n```" }];
    const res = await ask("auto(word)", opener(), { stream: true });
    expect(res.status).toBe(200);
    const deltas = (await res.text()).split("\n").filter((l) => l.startsWith("data: {")).map((l) => JSON.parse(l.slice(6)).choices[0]?.delta ?? {});
    expect(deltas.map((d) => d.reasoning_content ?? "").join("")).toBe("```bash\nls\n```");
    expect(deltas.flatMap((d) => d.tool_calls ?? []).map((c) => c.function?.arguments ?? "").join("")).toContain("ls");
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("answers as for any turn when the one that asks for the reply is throttled", async () => {
    scripted.queue = [{ fullText: "" }, { fullText: "", result: { value: "Throttled", errorCode: "error_user_throttled" } }];
    const res = await ask("auto(word)");
    expect(res.status).toBe(429);
    expect((await res.json()).error.code).toBe("m365_throttled");
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("answers with a 502 when the reply asked for comes without text too", async () => {
    scripted.queue = [{ fullText: "" }, { fullText: "" }, { fullText: "not asked for" }];
    const res = await ask("auto(word)");
    expect(res.status).toBe(502);
    expect((await res.json()).error).toMatchObject({ type: "upstream_empty_response", code: "word_no_reply", message: "Word's Copilot agent ended the turn without any reply text (Success), also after it was asked for one." });
    expect(officeAgentRuns).toHaveLength(2);
  });

  it("doesn't answer with the part of a reply that a policy ended", async () => {
    // As the real session: the pieces were streamed, and the text is removed at the end.
    const ENDED = { fullText: "", deltas: ["```bash\nls\n```\n", "and then"], messageType: "Disengaged", result: { value: "Disengaged", errorCode: "error_rai_policy_violation" } };
    scripted.queue = [ENDED, ENDED];
    const res = await ask("gpt-6.1-sol(word)");
    expect(res.status).toBe(502);
    expect((await res.json()).error).toEqual({ message: "Word's Copilot agent refused this request (error_rai_policy_violation).", type: "disengaged", param: "error_rai_policy_violation" });
    expect(officeAgentRuns).toHaveLength(2); // once more in a fresh conversation, as after any Disengaged turn with tools
    // A reply that streams live has reached the client in part: the stream ends in the error.
    scripted.queue = [{ ...ENDED, deltas: ["The first part of an answer that is long enough to be sent on, ", "and more of it."] }];
    const live = await (await ask("gpt-6.1-sol(word)", opener(), { tools: undefined, stream: true })).text();
    expect(live).toContain("The first part of an answer");
    expect(live).toContain("Word's Copilot agent failed this turn after part of its reply had streamed (Disengaged, error_rai_policy_violation)");
    expect(live).toContain('"type":"disengaged"');
    expect(live).not.toContain('"finish_reason":"stop"');
  });

  it("answers a throttled turn with a 429 that names Word's agent", async () => {
    scripted.queue = [{ fullText: "", result: { value: "Throttled", errorCode: "error_user_throttled", message: "Word's agent answered error_user_throttled." } }];
    const res = await ask("auto(word)");
    expect(res.status).toBe(429);
    const err = (await res.json()).error;
    expect(err).toMatchObject({ code: "m365_throttled", param: "error_user_throttled" });
    expect(err.message).toMatch(/^Word's Copilot agent throttled this account/);
    expect(err.message).not.toMatch(/new conversations/);
    expect(err.message).toMatch(/the account's throttle, which counts the turns of the `chat` backend and of Word's agent together/);
    // A model at its capacity is no throttle of the account's.
    scripted.queue = [{ fullText: "", result: { value: "Throttled", errorCode: "error_metering_enterprise_at_capacity", message: "Something went wrong." } }];
    const full = (await (await ask("auto(word)")).json()).error;
    expect(full).toMatchObject({ code: "m365_throttled", param: "error_metering_enterprise_at_capacity" });
    expect(full.message).toBe("Word's Copilot agent throttled the turn (error_metering_enterprise_at_capacity): Something went wrong.");
  });

  it("counts a throttled turn towards the backoff that the `chat` backend's throttled turns count towards, and an answer ends the count", async () => {
    const THROTTLED = { fullText: "", result: { value: "Throttled", errorCode: "error_user_throttled", message: "Something went wrong." } };
    const throttled = async (model: string) => {
      scripted.queue = [THROTTLED];
      expect((await ask(model)).status).toBe(429);
    };
    // Two conversations throttled, on Word's agent and on the `chat` backend, and then an answer: nothing is counted any more.
    await throttled("auto(word)");
    await throttled("gpt-5.5");
    scripted.queue = [CALL];
    expect((await ask("auto(word)")).status).toBe(200);
    await throttled("auto(word)");
    await throttled("gpt-5.5");
    // A model at its capacity isn't the account's throttle.
    scripted.queue = [{ fullText: "", result: { value: "Throttled", errorCode: "error_metering_enterprise_at_capacity", message: "Something went wrong." } }];
    expect((await ask("claude-opus-5.5(word)")).status).toBe(429);
    expect(isDegradationBackoff()).toBe(false);
    // The third in a row, on either: the turns of both are paced.
    await throttled("auto(word)");
    expect(isDegradationBackoff()).toBe(true);
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      for (const model of ["auto(word)", "gpt-5.5"]) {
        const sent = scripted.texts.length;
        scripted.queue = [THROTTLED];
        const paced = ask(model);
        await vi.advanceTimersByTimeAsync(5_000);
        expect(scripted.texts, model).toHaveLength(sent);
        await vi.runAllTimersAsync();
        expect((await paced).status, model).toBe(429);
        expect(scripted.texts, model).toHaveLength(sent + 1);
      }
    } finally {
      vi.useRealTimers();
    }
  });

  it("sends the whole history in a fresh conversation when a request names another (word) model", async () => {
    const content = opener();
    scripted.queue = [CALL, { fullText: "Done." }];
    await ask("auto(word)", content);
    expect((await followUp("gpt-6.2-sol(word)", content, "a.txt")).status).toBe(200);
    expect(officeAgentRuns).toHaveLength(2);
    expect(officeAgentRuns[1].conversation).not.toBe(officeAgentRuns[0].conversation);
    expect(officeAgentRuns[1].text).toContain(content);
    expect(officeAgentRuns[1].text).toContain("a.txt");
  });

  it("names the agent's status when a turn fails after part of its reply was streamed, and doesn't send it again", async () => {
    scripted.queue = [{ fullText: "", deltas: ["The first part of an answer that is long enough to be sent on, ", "and more of it."], turnState: "Failed", result: { value: "InternalError", errorCode: "error_llm_error", message: "Something went wrong." } }];
    const live = await (await ask("gpt-5.6(word)", opener(), { tools: undefined, stream: true })).text();
    expect(live).toContain("The first part of an answer");
    expect(live).toContain("Word's Copilot agent failed this turn after part of its reply had streamed (InternalError, error_llm_error)");
    expect(live).toContain('"type":"upstream_error"');
    expect(officeAgentRuns).toHaveLength(1);
  });

  it("starts the request after a failed one in a fresh conversation", async () => {
    const content = opener();
    scripted.queue = [CALL, { fullText: "" }, { fullText: "" }, { fullText: "Done." }];
    await ask("auto(word)", content);
    expect((await followUp("auto(word)", content, "a.txt")).status).toBe(502);
    const res = await followUp("auto(word)", content, "a.txt");
    expect(res.status).toBe(200);
    expect(officeAgentRuns).toHaveLength(4);
    expect(officeAgentRuns[3].conversation).not.toBe(officeAgentRuns[0].conversation);
    expect(officeAgentRuns[3].text).toContain(content);
  });

  it("starts the request after one that failed twice in a fresh conversation too", async () => {
    const content = opener();
    const FAILED = { fullText: "", turnState: "Failed", result: { value: "InternalError", errorCode: "error_llm_error" } };
    scripted.queue = [CALL, FAILED, FAILED, { fullText: "Done." }];
    await ask("auto(word)", content);
    expect((await followUp("auto(word)", content, "a.txt")).status).toBe(502);
    expect((await followUp("auto(word)", content, "a.txt")).status).toBe(200);
    expect(officeAgentRuns).toHaveLength(4);
    expect(officeAgentRuns[3].conversation).not.toBe(officeAgentRuns[2].conversation);
    expect(officeAgentRuns[3].text).toContain(content);
  });

  it("goes on with the conversation after a request that failed before a turn was sent, the note on the last reply included", async () => {
    const content = opener();
    const NOTE = "only the first of the 2 tool calls in your previous reply was run";
    const refusedUnsent = { fullText: "", unsent: true, result: { value: "Forbidden", errorCode: "billing_access_denied", message: "Not paid for." } };
    scripted.queue = [{ fullText: "```bash\nls\n```\n```bash\npwd\n```" }, refusedUnsent, { fullText: "Done." }];
    await ask("auto(word)", content);
    // The turn budget holds the next request back …
    scripted.budgetHold = new TurnBudgetHold("throttle hold", 30 * 60_000, Date.now());
    try {
      expect((await followUp("auto(word)", content, "a.txt")).status).toBe(429);
    } finally {
      scripted.budgetHold = null;
    }
    expect(officeAgentRuns).toHaveLength(1);
    // … the session refuses the one after it by the model contract …
    expect((await followUp("auto(word)", content, "a.txt")).status).toBe(403);
    // … and the third is answered in the first one's conversation.
    expect((await followUp("auto(word)", content, "a.txt")).status).toBe(200);
    expect(officeAgentRuns).toHaveLength(3);
    expect(officeAgentRuns[2].conversation).toBe(officeAgentRuns[0].conversation);
    expect(officeAgentRuns[2].text).toContain(NOTE);
    expect(officeAgentRuns[2].text).not.toContain(content);
  });

  it("frames a tool request in the user voice: every Word turn is agent-less", async () => {
    scripted.queue = [CALL];
    await ask("gpt-6.2-sol(word)");
    expect(officeAgentRuns[0].text).not.toContain("<system>");
    expect(officeAgentRuns[0].useAgent).toBe(false);
  });
});
