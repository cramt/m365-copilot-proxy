import { afterEach, describe, expect, it, vi } from "vitest";

// /v1/responses and /v1/messages through createApp(), with core's ModelSession scripted as in
// streaming.test.ts: the real handler, tool parsing and SSE framing, no auth or WebSocket.
// A reply is its text, or a turn with no text and an upstream `result` (a throttled turn).
type Reply = string | { result: { value: string; errorCode?: string; message?: string } };
const replies: Reply[] = [];
/** The text and image data URLs of every turn, in order. */
const runs: Array<{ text: string; images: string[] }> = [];
/** What the turn budget (M365_AVOID_THROTTLING) throws before a turn, or null to let it through. */
let budgetHold: Error | null = null;
vi.mock("@m365-copilot/core", async (importActual) => {
  const actual = await importActual<typeof import("@m365-copilot/core")>();
  let ids = 0;
  class FakeModelSession {
    turnCount = 0;
    conversationId = `conv-${++ids}`;
    reset() {}
    newConversation() {
      this.conversationId = `conv-${++ids}`;
      this.turnCount = 0;
    }
    async refreshAgent() {
      return false;
    }
    async run(text: string, _model?: string, _signal?: AbortSignal, _useAgent?: boolean, images: string[] = []) {
      runs.push({ text, images });
      this.turnCount++;
      const reply = replies.shift() ?? "done";
      const full = typeof reply === "string" ? reply : "";
      return {
        fullText: full, hasContent: full.length > 0, result: typeof reply === "string" ? { value: "Success" } : reply.result, metering: null, images: [],
        throttle: { current: this.turnCount, max: 600 }, contentOrigin: "Claude", apology: false, messageType: null,
        messageId: "m1", scores: null, turnCount: 1, turnState: "Completed", reasoning: "",
        async *[Symbol.asyncIterator]() {
          if (full) yield full;
        },
      };
    }
  }
  return {
    ...actual,
    ModelSession: FakeModelSession,
    awaitTurnBudget: async () => {
      if (budgetHold) throw budgetHold;
      return { waitedMs: 0 };
    },
  };
});

const { createApp } = await import("./index.js");
const { TurnBudgetHold, noteRequestOutcome, resetPriorityAccessState } = await import("@m365-copilot/core");
const app = createApp();

// A throttled turn feeds the process's degradation backoff; don't let it stall the next test.
afterEach(() => {
  replies.length = 0;
  runs.length = 0;
  budgetHold = null;
  resetPriorityAccessState();
  noteRequestOutcome(false, "");
});

const CODEX_UA = "codex_cli_rs/0.178.0 (Windows 10.0.26100; x86_64)";
const CLAUDE_UA = "claude-cli/2.1.347 (external, cli)";
const THROTTLED: Reply = { result: { value: "Throttled", errorCode: "PerUserThrottled", message: "Try again later." } };

function post(path: string, body: unknown, userAgent?: string): Promise<Response> {
  const headers: Record<string, string> = { "content-type": "application/json", ...(userAgent ? { "user-agent": userAgent } : {}) };
  return app.fetch(new Request(`http://localhost${path}`, { method: "POST", headers, body: JSON.stringify(body) }));
}

/** An SSE body's frames: each `event:` name with its `data:` JSON. */
async function frames(res: Response): Promise<Array<{ event: string; data: Record<string, any> }>> {
  return (await res.text()).split("\n\n").filter((f) => f.trim()).map((f) => {
    const line = (prefix: string) => f.split("\n").find((l) => l.startsWith(prefix))?.slice(prefix.length).trim() ?? "";
    return { event: line("event:"), data: JSON.parse(line("data:")) };
  });
}

describe("POST /v1/responses", () => {
  it("streams a shell call as Responses events named after their type", async () => {
    replies.push("```bash\nls -la\n```");
    const res = await post("/v1/responses", {
      model: "m365/claude-sonnet",
      stream: true,
      input: [{ type: "message", role: "user", content: "List the files." }],
      tools: [{ type: "function", name: "shell_command", description: "Runs a shell command", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } }],
    });
    expect(res.status).toBe(200);
    expect(res.headers.get("content-type")).toContain("text/event-stream");
    const events = await frames(res);
    expect(events.every((e) => e.event === e.data.type)).toBe(true);
    const done = events.at(-1)!;
    expect(done.event).toBe("response.completed");
    expect(done.data.response.model).toBe("m365/claude-sonnet");
    expect(done.data.response.output).toEqual([expect.objectContaining({ type: "function_call", name: "shell_command", arguments: JSON.stringify({ command: "ls -la" }) })]);
  });

  it("refuses previous_response_id with a 400", async () => {
    const res = await post("/v1/responses", { model: "claude-sonnet", previous_response_id: "resp_1", input: "hi" });
    expect(res.status).toBe(400);
    expect((await res.json()).error.type).toBe("invalid_request_error");
  });

  // Codex's user-agent gets assistant-text errors on /v1/chat/completions (it may sit behind copilot-api);
  // straight to /v1/responses a throttled turn must still fail.
  it("answers a throttled turn that doesn't stream with the handler's 429", async () => {
    replies.push(THROTTLED);
    const res = await post("/v1/responses", { model: "claude-sonnet", input: `hi ${Math.random()}` }, CODEX_UA);
    expect(res.status).toBe(429);
    expect((await res.json()).error).toMatchObject({ type: "rate_limit_error", code: "m365_throttled" });
  });

  it("ends a throttled streaming turn in response.failed, not response.completed", async () => {
    replies.push(THROTTLED);
    const res = await post("/v1/responses", { model: "claude-sonnet", stream: true, input: `hi ${Math.random()}` }, CODEX_UA);
    expect(res.status).toBe(200);
    const events = await frames(res);
    expect(events.map((e) => e.event)).not.toContain("response.completed");
    expect(events.at(-1)).toMatchObject({ event: "response.failed", data: { response: { status: "failed", error: { code: "m365_throttled" } } } });
    expect(JSON.stringify(events)).not.toContain("[m365-proxy:");
  });

  it("sends an image a tool returned up with the turn that carries its output", async () => {
    const PNG = "data:image/png;base64,iVBORw0KGgo=";
    replies.push("It shows a chart.");
    const res = await post("/v1/responses", {
      model: "claude-sonnet",
      input: [
        { type: "message", role: "user", content: `What's in chart.png? ${Math.random()}` },
        { type: "function_call", call_id: "call_1", name: "view_image", arguments: "{\"path\":\"chart.png\"}" },
        { type: "function_call_output", call_id: "call_1", output: [{ type: "input_image", image_url: PNG }] },
      ],
      tools: [{ type: "function", name: "view_image", parameters: { type: "object", properties: { path: { type: "string" } } } }],
    }, CODEX_UA);
    expect(res.status).toBe(200);
    expect(runs.map((r) => r.images)).toEqual([[PNG]]);
  });
});

describe("POST /v1/messages", () => {
  it("streams a Bash call as Messages events", async () => {
    replies.push("```bash\nls\n```");
    const res = await post("/v1/messages", {
      model: "claude-sonnet",
      max_tokens: 1000,
      stream: true,
      messages: [{ role: "user", content: "List the files." }],
      tools: [{ name: "Bash", description: "Run a command", input_schema: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } }],
    });
    expect(res.status).toBe(200);
    const events = await frames(res);
    expect(events[0].event).toBe("message_start");
    expect(events.at(-1)).toEqual({ event: "message_stop", data: { type: "message_stop" } });
    expect(events.find((e) => e.event === "content_block_start")?.data.content_block).toMatchObject({ type: "tool_use", name: "Bash" });
    expect(events.find((e) => e.event === "message_delta")?.data.delta.stop_reason).toBe("tool_use");
  });

  it("answers without streaming as one message", async () => {
    replies.push("Hello there.");
    const res = await post("/v1/messages", { model: "claude-sonnet", max_tokens: 100, messages: [{ role: "user", content: "hi" }] });
    expect(res.status).toBe(200);
    expect(await res.json()).toMatchObject({ type: "message", role: "assistant", content: [{ type: "text", text: "Hello there." }], stop_reason: "end_turn" });
  });

  it("refuses a malformed request in Anthropic's error shape", async () => {
    const res = await post("/v1/messages", { model: "claude-sonnet", messages: [] });
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ type: "error", error: { type: "invalid_request_error" } });
  });

  it("answers a throttled turn that doesn't stream with a 429 rate_limit_error", async () => {
    replies.push(THROTTLED);
    const res = await post("/v1/messages", { model: "claude-sonnet", max_tokens: 100, messages: [{ role: "user", content: `hi ${Math.random()}` }] }, CLAUDE_UA);
    expect(res.status).toBe(429);
    expect(await res.json()).toMatchObject({ type: "error", error: { type: "rate_limit_error" } });
  });

  it("keeps a 429's Retry-After", async () => {
    budgetHold = new TurnBudgetHold("refill", 90_000, null);
    const res = await post("/v1/messages", { model: "claude-sonnet", max_tokens: 100, messages: [{ role: "user", content: `hi ${Math.random()}` }] }, CLAUDE_UA);
    expect(res.status).toBe(429);
    expect(res.headers.get("retry-after")).toBe("90");
    expect(runs).toHaveLength(0);
  });

  it("ends a throttled streaming turn with an error event, not end_turn", async () => {
    replies.push(THROTTLED);
    const res = await post("/v1/messages", { model: "claude-sonnet", max_tokens: 100, stream: true, messages: [{ role: "user", content: `hi ${Math.random()}` }] }, CLAUDE_UA);
    expect(res.status).toBe(200);
    const events = await frames(res);
    expect(events.map((e) => e.event)).not.toContain("message_stop");
    expect(events.at(-1)).toMatchObject({ event: "error", data: { type: "error", error: { type: "rate_limit_error" } } });
  });

  it("sends an image a tool returned up with the turn that carries the result", async () => {
    const PNG = "data:image/png;base64,iVBORw0KGgo=";
    replies.push("A red square.");
    const res = await post("/v1/messages", {
      model: "claude-sonnet",
      max_tokens: 100,
      messages: [
        { role: "user", content: `What's in a.png? ${Math.random()}` },
        { role: "assistant", content: [{ type: "tool_use", id: "toolu_1", name: "Read", input: { file_path: "a.png" } }] },
        { role: "user", content: [{ type: "tool_result", tool_use_id: "toolu_1", content: [{ type: "image", source: { type: "base64", media_type: "image/png", data: "iVBORw0KGgo=" } }] }] },
      ],
      tools: [{ name: "Read", input_schema: { type: "object", properties: { file_path: { type: "string" } } } }],
    }, CLAUDE_UA);
    expect(res.status).toBe(200);
    expect(runs.map((r) => r.images)).toEqual([[PNG]]);
  });
});
