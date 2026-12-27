import { describe, expect, it } from "vitest";
import { MessagesRequest, countTokens, messagesEvents, messagesToChat } from "./messages.js";

function chatStream(chunks: unknown[]): Response {
  const body = chunks.map((c) => `data: ${JSON.stringify(c)}\n\n`).join("") + "data: [DONE]\n\n";
  return new Response(body, { headers: { "content-type": "text/event-stream" } });
}
const chunk = (delta: Record<string, unknown>, finish: string | null = null, usage?: unknown) => ({
  object: "chat.completion.chunk",
  choices: [{ index: 0, delta, finish_reason: finish }],
  ...(usage ? { usage } : {}),
});
async function collect<T>(gen: AsyncGenerator<T>): Promise<T[]> {
  const out: T[] = [];
  for await (const e of gen) out.push(e);
  return out;
}

describe("messagesToChat", () => {
  it("turns Claude Code's blocks into the chat request the handler takes", () => {
    const chat = messagesToChat(MessagesRequest.parse({
      model: "claude-sonnet",
      max_tokens: 32000,
      system: [
        { type: "text", text: "You are Claude Code." },
        { type: "text", text: "Use the tools.", cache_control: { type: "ephemeral" } },
      ],
      messages: [
        { role: "user", content: [{ type: "text", text: "Fix the bug." }, { type: "image", source: { type: "base64", media_type: "image/png", data: "AAAA" } }] },
        { role: "assistant", content: [{ type: "thinking", thinking: "…", signature: "s" }, { type: "text", text: "Reading it." }, { type: "tool_use", id: "toolu_1", name: "Read", input: { file_path: "a.ts" } }] },
        { role: "user", content: [{ type: "tool_result", tool_use_id: "toolu_1", content: [{ type: "text", text: "const a = 1;" }] }, { type: "text", text: "Go on." }] },
        { role: "assistant", content: [{ type: "tool_use", id: "toolu_2", name: "Bash", input: { command: "false" } }] },
        { role: "user", content: [{ type: "tool_result", tool_use_id: "toolu_2", content: "exit 1", is_error: true }] },
      ],
      tools: [
        { name: "Read", description: "Read a file", input_schema: { type: "object", properties: { file_path: { type: "string" } } } },
        { name: "Bash", input_schema: { type: "object", properties: { command: { type: "string" } } } },
        { type: "web_search_20250305", name: "web_search" },
      ],
      tool_choice: { type: "any" },
      metadata: { user_id: "user_abc_account__session_8f9e0c1d-2b3a-4c5d-9e8f-001122334455" },
      stream: true,
    }));
    expect(chat.messages.map((m) => m.role)).toEqual(["system", "user", "assistant", "tool", "user", "assistant", "tool"]);
    expect(chat.messages[0].content).toBe("You are Claude Code.\n\nUse the tools.");
    expect(chat.messages[1].content).toEqual([
      { type: "text", text: "Fix the bug." },
      { type: "image_url", image_url: { url: "data:image/png;base64,AAAA" } },
    ]);
    expect(chat.messages[2]).toMatchObject({ content: "Reading it.", tool_calls: [{ id: "toolu_1", function: { name: "Read", arguments: "{\"file_path\":\"a.ts\"}" } }] });
    expect(chat.messages[3]).toMatchObject({ tool_call_id: "toolu_1", content: "const a = 1;" });
    expect(chat.messages[4]).toMatchObject({ content: "Go on." });
    expect(chat.messages[6]).toMatchObject({ tool_call_id: "toolu_2", content: "Error: exit 1" });
    // The server tool (web_search) has nothing to run it here.
    expect(chat.tools?.map((t) => t.function.name)).toEqual(["Read", "Bash"]);
    expect(chat).toMatchObject({ model: "claude-sonnet", tool_choice: "required", prompt_cache_key: "8f9e0c1d-2b3a-4c5d-9e8f-001122334455" });
  });

  it("reads Claude Code 2.1's request: an inline system reminder, a JSON user_id, the effort", () => {
    const chat = messagesToChat(MessagesRequest.parse({
      messages: [
        { role: "user", content: [{ type: "text", text: "Fix calc.py." }] },
        { role: "system", content: [{ type: "text", text: "<system-reminder>\n# Environment\n - Platform: win32\n</system-reminder>", cache_control: { type: "ephemeral" } }] },
      ],
      metadata: { user_id: JSON.stringify({ device_id: "d1", account_uuid: "", session_id: "5f0c2a7e-1111-4222-8333-944455556666" }) },
      output_config: { effort: "high" },
      thinking: { type: "adaptive", display: "omitted" },
    }));
    expect(chat.messages).toEqual([
      { role: "user", content: "Fix calc.py." },
      { role: "user", content: "<system-reminder>\n# Environment\n - Platform: win32\n</system-reminder>" },
    ]);
    expect(chat).toMatchObject({ prompt_cache_key: "5f0c2a7e-1111-4222-8333-944455556666", reasoning_effort: "high" });
  });

  it("passes an image a tool returned on as an image part, after its text", () => {
    const chat = messagesToChat(MessagesRequest.parse({
      messages: [
        { role: "user", content: "Look at a.png." },
        { role: "assistant", content: [{ type: "tool_use", id: "toolu_1", name: "Read", input: { file_path: "a.png" } }] },
        { role: "user", content: [{ type: "tool_result", tool_use_id: "toolu_1", content: [{ type: "text", text: "a.png" }, { type: "image", source: { type: "base64", media_type: "image/png", data: "AAAA" } }] }] },
      ],
    }));
    expect(chat.messages[2]).toEqual({ role: "tool", tool_call_id: "toolu_1", content: [{ type: "text", text: "a.png" }, { type: "image_url", image_url: { url: "data:image/png;base64,AAAA" } }] });
  });

  it("streams only when the client does", () => {
    const messages = [{ role: "user", content: "hi" }];
    expect(messagesToChat(MessagesRequest.parse({ messages }))).toMatchObject({ stream: false });
    expect(messagesToChat(MessagesRequest.parse({ messages, stream: true }))).toMatchObject({ stream: true, stream_options: { include_usage: true } });
  });
});

describe("countTokens", () => {
  it("leaves out the base64 payloads the handler uploads instead of prompting", () => {
    const text = { messages: [{ role: "user" as const, content: [{ type: "text", text: "What is this?" }] }] };
    const withImage = { messages: [{ role: "user" as const, content: [{ type: "text", text: "What is this?" }, { type: "image", source: { type: "base64", media_type: "image/png", data: "A".repeat(2_000_000) } }] }] };
    expect(countTokens(withImage)).toBeLessThan(countTokens(text) + 50);
  });
});

describe("messagesEvents", () => {
  it("re-emits a tool turn as thinking, text and tool_use blocks", async () => {
    const res = chatStream([
      chunk({ role: "assistant" }),
      chunk({ reasoning_content: "Look first." }),
      chunk({}),
      chunk({ content: "Checking." }),
      chunk({ tool_calls: [{ index: 0, id: "toolu_x", type: "function", function: { name: "Bash", arguments: "{\"command\":\"ls\"}" } }] }),
      chunk({}, "tool_calls", { prompt_tokens: 100, completion_tokens: 12, total_tokens: 112 }),
    ]);
    const events = await collect(messagesEvents(res, { model: "claude-sonnet", inputTokens: 100 }));
    expect(events.map((e) => e.event)).toEqual([
      "message_start",
      "ping",
      "content_block_start", "content_block_delta", "ping", "content_block_delta", "content_block_stop",
      "content_block_start", "content_block_delta", "content_block_stop",
      "content_block_start", "content_block_delta", "content_block_stop",
      "message_delta",
      "message_stop",
    ]);
    const starts = events.filter((e) => e.event === "content_block_start").map((e) => e.data.content_block);
    expect(starts).toEqual([
      { type: "thinking", thinking: "", signature: "" },
      { type: "text", text: "" },
      { type: "tool_use", id: "toolu_x", name: "Bash", input: {} },
    ]);
    expect(events.find((e) => e.event === "message_delta")!.data).toMatchObject({ delta: { stop_reason: "tool_use" }, usage: { output_tokens: 12 } });
    const message = events.at(-1)!.data.message as Record<string, any>;
    expect(message.content).toEqual([
      { type: "thinking", thinking: "Look first.", signature: "" },
      { type: "text", text: "Checking." },
      { type: "tool_use", id: "toolu_x", name: "Bash", input: { command: "ls" } },
    ]);
  });

  it("ends a failed stream with an error event", async () => {
    const res = chatStream([chunk({ content: "Part" }), { error: { message: "M365 disengaged", type: "upstream_error" } }]);
    const events = await collect(messagesEvents(res, { model: "m", inputTokens: 1 }));
    expect(events.slice(-2)).toEqual([
      { event: "content_block_stop", data: { type: "content_block_stop", index: 0 } },
      { event: "error", data: { type: "error", error: { type: "api_error", message: "M365 disengaged" } } },
    ]);
  });

  it("names a throttled stream's error a rate_limit_error", async () => {
    const res = chatStream([{ error: { message: "M365 Copilot throttled this account", type: "rate_limit_error", code: "m365_throttled" } }]);
    const events = await collect(messagesEvents(res, { model: "m", inputTokens: 1 }));
    expect(events.at(-1)).toMatchObject({ event: "error", data: { error: { type: "rate_limit_error" } } });
  });

  it("gives the whole message the handler's usage", async () => {
    const res = chatStream([chunk({ content: "Hi." }), chunk({}, "stop", { prompt_tokens: 0, completion_tokens: 0, total_tokens: 0 })]);
    const events = await collect(messagesEvents(res, { model: "m", inputTokens: 0 }));
    expect((events.at(-1)!.data.message as Record<string, any>).usage).toEqual({ input_tokens: 0, output_tokens: 0 });
  });
});
