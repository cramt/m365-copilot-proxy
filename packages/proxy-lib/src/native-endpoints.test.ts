import { describe, expect, it, vi } from "vitest";

// /v1/responses and /v1/messages through createApp(), with core's ModelSession scripted as in
// streaming.test.ts: the real handler, tool parsing and SSE framing, no auth or WebSocket.
const replies: string[] = [];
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
    async run() {
      this.turnCount++;
      const full = replies.shift() ?? "done";
      return {
        fullText: full, hasContent: full.length > 0, result: { value: "Success" }, metering: null, images: [],
        throttle: { current: this.turnCount, max: 600 }, contentOrigin: "Claude", apology: false, messageType: null,
        messageId: "m1", scores: null, turnCount: 1, turnState: "Completed", reasoning: "",
        async *[Symbol.asyncIterator]() {
          yield full;
        },
      };
    }
  }
  return { ...actual, ModelSession: FakeModelSession, awaitTurnBudget: async () => ({ waitedMs: 0 }) };
});

const { createApp } = await import("./index.js");
const app = createApp();

function post(path: string, body: unknown): Promise<Response> {
  return app.fetch(new Request(`http://localhost${path}`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(body) }));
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
});
