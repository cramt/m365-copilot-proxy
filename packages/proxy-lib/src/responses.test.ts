import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { CODEX_BRIEF, ResponsesRequest, codexCatalog, isCodexClient, responsesEvents, responsesToChat } from "./responses.js";

// The chat handler's stream, as handleChatCompletion sends it: a role chunk, deltas, the finish chunk with usage.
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

describe("responsesToChat", () => {
  it("turns Codex's input items into the chat request the handler takes", () => {
    const { chat, refs } = responsesToChat(ResponsesRequest.parse({
      model: "claude-sonnet",
      instructions: "Be brief.",
      input: [
        { type: "message", role: "developer", content: [{ type: "input_text", text: "<permissions>no network</permissions>" }] },
        { type: "message", role: "user", content: [{ type: "input_text", text: "List the files." }] },
        { type: "reasoning", summary: [], encrypted_content: "x" },
        { type: "message", role: "assistant", content: [{ type: "output_text", text: "Listing them." }] },
        { type: "function_call", call_id: "call_1", name: "shell_command", arguments: "{\"command\":\"ls\"}" },
        { type: "function_call_output", call_id: "call_1", output: "a.txt" },
        { type: "custom_tool_call", call_id: "call_2", name: "apply_patch", input: "*** Begin Patch\n*** End Patch" },
        { type: "custom_tool_call_output", call_id: "call_2", output: [{ type: "input_text", text: "Done!" }] },
      ],
      tools: [
        { type: "function", name: "shell_command", description: "Run a command", parameters: { type: "object", properties: { command: { type: "string" } } } },
        { type: "custom", name: "apply_patch", description: "Patch files", format: { type: "grammar" } },
        { type: "web_search" },
      ],
      tool_choice: "auto",
      prompt_cache_key: "session-1",
      reasoning: { effort: "high" },
      stream: true,
    }));
    expect(chat.messages.map((m) => m.role)).toEqual(["system", "system", "user", "assistant", "tool", "assistant", "tool"]);
    expect(chat.messages[0].content).toBe("Be brief.");
    expect(chat.messages[3]).toMatchObject({ content: "Listing them.", tool_calls: [{ id: "call_1", function: { name: "shell_command", arguments: "{\"command\":\"ls\"}" } }] });
    expect(chat.messages[4]).toMatchObject({ tool_call_id: "call_1", content: "a.txt" });
    expect(JSON.parse(chat.messages[5].tool_calls![0].function.arguments)).toEqual({ input: "*** Begin Patch\n*** End Patch" });
    expect(chat.messages[6]).toMatchObject({ tool_call_id: "call_2", content: "Done!" });
    // The hosted web_search is dropped, and the freeform tool takes one string.
    expect(chat.tools?.map((t) => t.function.name)).toEqual(["shell_command", "apply_patch"]);
    expect(chat.tools?.[1].function.parameters).toMatchObject({ properties: { input: { type: "string" } }, required: ["input"] });
    expect(refs.get("apply_patch")).toEqual({ name: "apply_patch", custom: true });
    expect(chat).toMatchObject({ model: "claude-sonnet", stream: true, tool_choice: "auto", prompt_cache_key: "session-1", reasoning_effort: "high" });
  });

  it("names a tool in a namespace <namespace>__<name>, as Codex 0.173 sends every tool", () => {
    const { chat, refs } = responsesToChat(ResponsesRequest.parse({
      model: "m365/gpt-6.2-sol(chat)_272k",
      input: [
        { type: "additional_tools", role: "developer", tools: [
          { type: "namespace", name: "functions", description: "", tools: [
            { type: "custom", name: "exec", description: "Run JavaScript code to orchestrate/compose tool calls", format: { type: "grammar", syntax: "lark" } },
            { type: "function", name: "wait", parameters: { type: "object", properties: { cell_id: { type: "string" } } } },
          ] },
          { type: "namespace", name: "mcp__docs", tools: [{ type: "function", name: "lookup", parameters: { type: "object", properties: {} } }] },
        ] },
        { type: "message", role: "user", content: "List the files." },
        { type: "custom_tool_call", call_id: "call_1", name: "exec", namespace: "functions", input: "text(1)" },
        { type: "custom_tool_call_output", call_id: "call_1", output: "1" },
      ],
    }));
    expect(chat.tools?.map((t) => t.function.name)).toEqual(["functions__exec", "functions__wait", "mcp__docs__lookup"]);
    expect(refs.get("functions__exec")).toEqual({ name: "exec", namespace: "functions", custom: true });
    expect(chat.messages[1].tool_calls?.[0].function.name).toBe("functions__exec");
    // copilot-api's `m365/` model names reach the same model.
    expect(chat.model).toBe("gpt-6.2-sol(chat)_272k");
  });

  it("sends output with no call (the Codex app's page context) as user text", () => {
    const { chat } = responsesToChat(ResponsesRequest.parse({
      input: [
        { type: "message", role: "user", content: "hi" },
        { type: "function_call_output", name: "browser", output: "page text" },
      ],
    }));
    expect(chat.messages.at(-1)).toEqual({ role: "user", content: "browser output:\npage text" });
  });
});

describe("responsesEvents", () => {
  it("re-emits a tool turn as reasoning, message and call items, in order", async () => {
    const res = chatStream([
      chunk({ role: "assistant" }),
      chunk({ reasoning_content: "Need the file list." }),
      chunk({ content: "Checking." }),
      chunk({ tool_calls: [{ index: 0, id: "call_a", type: "function", function: { name: "shell_command", arguments: "{\"command\":\"ls\"}" } }] }),
      chunk({ tool_calls: [{ index: 1, id: "call_b", type: "function", function: { name: "apply_patch", arguments: "{\"input\":\"*** Begin Patch\"}" } }] }),
      chunk({}, "tool_calls", { prompt_tokens: 120, completion_tokens: 30, total_tokens: 150 }),
    ]);
    const refs = new Map([["apply_patch", { name: "apply_patch", custom: true }]]);
    const events = await collect(responsesEvents(res, { model: "claude-sonnet", refs, inputTokens: 1 }));
    const types = events.map((e) => e.type);
    expect(types[0]).toBe("response.created");
    expect(types.at(-1)).toBe("response.completed");
    expect(types.indexOf("response.reasoning_summary_text.done")).toBeLessThan(types.indexOf("response.output_text.delta"));
    expect(types).toContain("response.function_call_arguments.done");
    expect(types).toContain("response.custom_tool_call_input.done");
    expect(events.map((e) => e.sequence_number)).toEqual(events.map((_, i) => i));

    const done = events.at(-1)!.response as Record<string, any>;
    expect(done.status).toBe("completed");
    expect(done.output.map((o: any) => o.type)).toEqual(["reasoning", "message", "function_call", "custom_tool_call"]);
    expect(done.output[0].summary).toEqual([{ type: "summary_text", text: "Need the file list." }]);
    expect(done.output[1].content).toEqual([{ type: "output_text", text: "Checking.", annotations: [] }]);
    expect(done.output[2]).toMatchObject({ call_id: "call_a", name: "shell_command", arguments: "{\"command\":\"ls\"}", status: "completed" });
    // A custom tool's call goes back as its raw input, not the JSON wrapper the chat side used.
    expect(done.output[3]).toMatchObject({ call_id: "call_b", name: "apply_patch", input: "*** Begin Patch" });
    expect(done.usage).toMatchObject({ input_tokens: 120, output_tokens: 30, total_tokens: 150 });
  });

  it("sends a call back in its tool's namespace", async () => {
    const res = chatStream([
      chunk({ tool_calls: [{ index: 0, id: "call_x", type: "function", function: { name: "functions__exec", arguments: "{\"input\":\"text(1)\"}" } }] }),
      chunk({}, "tool_calls"),
    ]);
    const refs = new Map([["functions__exec", { name: "exec", namespace: "functions", custom: true }]]);
    const events = await collect(responsesEvents(res, { model: "m", refs, inputTokens: 1 }));
    const done = events.at(-1)!.response as Record<string, any>;
    expect(done.output).toEqual([expect.objectContaining({ type: "custom_tool_call", call_id: "call_x", name: "exec", namespace: "functions", input: "text(1)" })]);
  });

  it("ends a failed stream in response.failed", async () => {
    const res = chatStream([chunk({ role: "assistant" }), { error: { message: "M365 disengaged", code: "m365_disengaged" } }]);
    const events = await collect(responsesEvents(res, { model: "m", refs: new Map(), inputTokens: 1 }));
    expect(events.at(-1)).toMatchObject({ type: "response.failed", response: { status: "failed", error: { code: "m365_disengaged", message: "M365 disengaged" } } });
  });

  it("marks a reply cut at the length limit incomplete", async () => {
    const res = chatStream([chunk({ content: "partial" }), chunk({}, "length")]);
    const events = await collect(responsesEvents(res, { model: "m", refs: new Map(), inputTokens: 1 }));
    expect(events.at(-1)).toMatchObject({ type: "response.incomplete", response: { status: "incomplete", incomplete_details: { reason: "max_output_tokens" } } });
  });
});

describe("Codex catalog", () => {
  const saved = { ...process.env };
  afterEach(() => {
    process.env = { ...saved };
  });

  it("recognises Codex by its user-agent or client_version", () => {
    const url = new URL("http://localhost/v1/models");
    expect(isCodexClient("codex_cli_rs/0.130.0 (Windows 10.0.26100; x86_64)", url)).toBe(true);
    expect(isCodexClient("codex_exec/0.130.0", url)).toBe(true);
    expect(isCodexClient("node", new URL("http://localhost/v1/models?client_version=0.130.0"))).toBe(true);
    expect(isCodexClient("pi/1.0", url)).toBe(false);
  });

  it("gives every model the brief, the plain shell and a window M365 keeps", () => {
    delete process.env.M365_CODEX_CONTEXT_WINDOW;
    const { models } = codexCatalog([
      { id: "claude-sonnet" },
      { id: "gpt-6.2-sol(chat)_272k", x_m365_measured_window: 272_000, x_m365_backend: "chat" },
      { id: "claude-opus-5.5(code)_640k_credit", x_m365_measured_window: 640_000, x_m365_backend: "code" },
    ]);
    // A Chat ID's measured window is one turn's; the runtime's stands.
    expect(models.map((m) => [m.slug, m.priority, m.context_window])).toEqual([
      ["claude-sonnet", 1, 450_000],
      ["gpt-6.2-sol(chat)_272k", 2, 225_000],
      ["claude-opus-5.5(code)_640k_credit", 3, 640_000],
    ]);
    expect(models[0]).toMatchObject({ base_instructions: CODEX_BRIEF, shell_type: "shell_command", apply_patch_tool_type: "freeform", supports_parallel_tool_calls: false });
    const efforts = (m: Record<string, unknown>) => (m.supported_reasoning_levels as { effort: string }[]).map((l) => l.effort);
    expect(efforts(models[1])).toEqual(["low", "medium", "high"]);
    expect(efforts(models[2])).toEqual(["low", "medium", "high", "xhigh", "max"]);
  });

  it("reads the instructions from M365_CODEX_INSTRUCTIONS_FILE", () => {
    const dir = mkdtempSync(join(tmpdir(), "codex-brief-"));
    try {
      writeFileSync(join(dir, "brief.md"), "Use the shell.\n");
      process.env.M365_CODEX_INSTRUCTIONS_FILE = join(dir, "brief.md");
      const [entry] = codexCatalog([{ id: "claude-sonnet" }]).models;
      expect(entry.base_instructions).toBe("Use the shell.");
      expect((entry.model_messages as Record<string, unknown>).instructions_template).toBe("Use the shell.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
