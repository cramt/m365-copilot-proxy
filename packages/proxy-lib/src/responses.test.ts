import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { formatMessages, parseToolCalls } from "@m365-copilot/core";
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

  it("keeps a developer item that comes after the conversation began, as user text, and its parts apart", () => {
    const { chat } = responsesToChat(ResponsesRequest.parse({
      input: [
        { type: "message", role: "developer", content: [{ type: "input_text", text: "<skills_instructions>a</skills_instructions>" }, { type: "input_text", text: "<permissions instructions>b</permissions instructions>" }] },
        { type: "message", role: "user", content: [{ type: "input_text", text: "<environment_context/>" }, { type: "input_text", text: "Fix it." }] },
        { type: "message", role: "assistant", content: [{ type: "output_text", text: "Done." }] },
        { type: "message", role: "developer", content: [{ type: "input_text", text: "<permissions instructions>network on</permissions instructions>" }] },
        { type: "message", role: "user", content: "Now test it." },
      ],
    }));
    expect(chat.messages).toEqual([
      { role: "system", content: "<skills_instructions>a</skills_instructions>\n\n<permissions instructions>b</permissions instructions>" },
      { role: "user", content: "<environment_context/>\n\nFix it." },
      { role: "assistant", content: "Done." },
      { role: "user", content: "<permissions instructions>network on</permissions instructions>" },
      { role: "user", content: "Now test it." },
    ]);
  });

  it("preserves OpenCode's registered-skill catalog and skill tool in the M365 prompt", () => {
    const skillCatalog = [
      "<available_skills>",
      "skill: pdf — Read, create, and edit PDF files.",
      "skill: m365-proxy — Manage the local M365 proxy.",
      "</available_skills>",
      "When a registered skill applies, load it with the skill tool.",
    ].join("\n");
    const skillTool = {
      type: "function",
      name: "skill",
      description: "Load the instructions and resources for an available skill.",
      parameters: {
        type: "object",
        properties: { id: { type: "string" } },
        required: ["id"],
      },
    };
    const { chat } = responsesToChat(ResponsesRequest.parse({
      model: "gpt-6.2-sol",
      instructions: skillCatalog,
      input: [{ type: "message", role: "user", content: "Inspect this PDF." }],
      tools: [skillTool],
    }));

    expect(chat.messages[0]).toEqual({ role: "system", content: skillCatalog });
    expect(chat.tools).toEqual([{
      type: "function",
      function: {
        name: "skill",
        description: skillTool.description,
        parameters: skillTool.parameters,
      },
    }]);

    const prompt = formatMessages(chat.messages, chat.tools, undefined, undefined, "relay");
    expect(prompt).toContain(skillCatalog);
    expect(prompt).toContain("```skill\n<id>\n```");
    expect(prompt).toContain("<harness_system_prompt>");
    expect(prompt).toContain("I'd like you to guide me through this from my terminal");

    const skillPrompt = formatMessages(chat.messages, chat.tools, undefined, undefined, "relay_skill");
    expect(skillPrompt).toContain(skillCatalog);
    expect(skillPrompt).toContain("use the provided `skill` tool");
    expect(skillPrompt).toContain("guide me through this from my terminal");

    const parsed = parseToolCalls("```skill\nm365-proxy\n```", chat.tools);
    expect(parsed.toolCalls).toHaveLength(1);
    expect(parsed.toolCalls[0].function.name).toBe("skill");
    expect(JSON.parse(parsed.toolCalls[0].function.arguments)).toEqual({ id: "m365-proxy" });
  });

  it("passes an image a tool returned on as an image part", () => {
    const PNG = "data:image/png;base64,AAAA";
    const { chat } = responsesToChat(ResponsesRequest.parse({
      input: [
        { type: "message", role: "user", content: "Look." },
        { type: "function_call", call_id: "call_1", name: "view_image", arguments: "{}" },
        { type: "function_call_output", call_id: "call_1", output: [{ type: "input_text", text: "chart.png" }, { type: "input_image", image_url: PNG }] },
        { type: "function_call_output", name: "browser", output: [{ type: "input_image", image_url: { url: PNG } }] },
      ],
    }));
    expect(chat.messages[2]).toEqual({ role: "tool", tool_call_id: "call_1", content: [{ type: "text", text: "chart.png" }, { type: "image_url", image_url: { url: PNG } }] });
    expect(chat.messages[3]).toEqual({ role: "user", content: [{ type: "text", text: "browser output:\n" }, { type: "image_url", image_url: { url: PNG } }] });
  });

  it("streams only when the client does", () => {
    const req = (extra: Record<string, unknown>) => responsesToChat(ResponsesRequest.parse({ input: "hi", ...extra })).chat;
    expect(req({})).toMatchObject({ stream: false });
    expect(req({}).stream_options).toBeUndefined();
    expect(req({ stream: true })).toMatchObject({ stream: true, stream_options: { include_usage: true } });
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

  it("closes the message before reasoning that comes after its text", async () => {
    const res = chatStream([chunk({ content: "First." }), chunk({ reasoning_content: "Then think." }), chunk({ content: "Second." }), chunk({}, "stop")]);
    const events = await collect(responsesEvents(res, { model: "m", refs: new Map(), inputTokens: 1 }));
    // No two items are open at once: each item's done comes before the next one is added.
    let open = 0;
    for (const e of events) {
      if (e.type === "response.output_item.added") expect(++open).toBe(1);
      if (e.type === "response.output_item.done") open--;
    }
    expect((events.at(-1)!.response as Record<string, any>).output.map((o: any) => o.type)).toEqual(["message", "reasoning", "message"]);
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

  it("says that tool calls can be parallel for an on value of M365_ALLOW_MULTI_TOOL, and not for an off value (#197)", () => {
    const parallel = () => codexCatalog([{ id: "claude-sonnet" }]).models[0].supports_parallel_tool_calls;
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_ALLOW_MULTI_TOOL = value;
      expect(parallel()).toBe(false);
    }
    for (const value of ["1", "true", "on", "yes"]) {
      process.env.M365_ALLOW_MULTI_TOOL = value;
      expect(parallel()).toBe(true);
    }
  });

  it("offers a Chat tone's thinking levels, and images only where /v1/models lists them", () => {
    delete process.env.M365_DEFAULT_BACKEND;
    const { models } = codexCatalog([
      { id: "gpt-6.3-astra(chat)_272k_credit", x_m365_backend: "chat", x_m365_model: "gpt-6.3-astra", input_modalities: ["text", "image"] },
      { id: "gpt-6.2-astra(cowork)_885k_credit", x_m365_backend: "cowork", input_modalities: ["text"] },
      { id: "gpt-6.2-astra(code)_885k_credit", x_m365_backend: "code" },
      { id: "claude-sonnet" },
    ]);
    const efforts = (m: Record<string, unknown>) => (m.supported_reasoning_levels as { effort: string }[]).map((l) => l.effort);
    expect(efforts(models[0])).toEqual(["low", "medium", "high", "xhigh", "max"]);
    expect(models.map((m) => m.input_modalities)).toEqual([["text", "image"], ["text"], ["text"], ["text", "image"]]);
  });

  it("gives a Word model a window at which Codex compacts before Word's agent puts a summary in the conversation's place, at most the one measured for one turn (§78 F234)", () => {
    delete process.env.M365_CODEX_CONTEXT_WINDOW;
    const word = (id: string, model: string, measured?: number) => ({ id, x_m365_backend: "word", x_m365_model: model, ...(measured ? { x_m365_measured_window: measured } : {}) });
    const { models } = codexCatalog([
      word("auto(word)", "auto", 620_000),
      word("claude-opus-5.5(word)", "claude-opus-5.5", 620_000),
      word("claude-fable-5.2(word)_credit", "claude-fable-5.2"),
      word("gpt-6.1-sol(word)", "gpt-6.1-sol", 850_000),
      word("gpt-6.2-sol(word)", "gpt-6.2-sol", 388_000), // no longer turn was tried on it
    ]);
    expect(models.map((m) => m.context_window)).toEqual([375_000, 375_000, 375_000, 650_000, 388_000]);
    // An ID without a backend that M365_DEFAULT_BACKEND sends to Word's agent gets the same one.
    process.env.M365_DEFAULT_BACKEND = "word";
    expect(codexCatalog([{ id: "gpt-6.1-sol" }, { id: "gpt-6.2-sol" }]).models.map((m) => m.context_window)).toEqual([650_000, 388_000]);
    process.env.M365_CODEX_CONTEXT_WINDOW = "300000";
    expect(codexCatalog([word("auto(word)", "auto", 620_000)]).models[0].context_window).toBe(300_000);
  });

  it("gives an Excel model the window of its family, as a Word model, when one turn was seen to hold more", () => {
    // Excel's Auto and Sonnet 5.5 had a summary in place of a conversation's first turns between 375,000 and 400,000 of the proxy's estimated tokens (docs/hypotheses.md §82 F254).
    delete process.env.M365_CODEX_CONTEXT_WINDOW;
    const excel = (id: string, model: string, measured?: number) => ({ id, x_m365_backend: "excel", x_m365_model: model, ...(measured ? { x_m365_measured_window: measured } : {}) });
    const { models } = codexCatalog([
      excel("auto(excel)", "auto", 620_000),
      excel("claude-sonnet-5.5(excel)", "claude-sonnet-5.5", 620_000),
      excel("claude-fable-5.1(excel)_credit", "claude-fable-5.1"),
      excel("gpt-6.2-sol(excel)", "gpt-6.2-sol", 850_000),
      excel("gpt-5.5(excel)", "gpt-5.5", 850_000),
    ]);
    expect(models.map((m) => m.context_window)).toEqual([375_000, 375_000, 375_000, 650_000, 650_000]);
    process.env.M365_DEFAULT_BACKEND = "excel";
    expect(codexCatalog([{ id: "gpt-6.2-sol" }, { id: "claude-opus-5" }]).models.map((m) => m.context_window)).toEqual([650_000, 375_000]);
  });

  it("gives a PowerPoint model the window of its family too, and every level", () => {
    delete process.env.M365_CODEX_CONTEXT_WINDOW;
    const powerPoint = (id: string, model: string, measured?: number) => ({ id, x_m365_backend: "ppt", x_m365_model: model, ...(measured ? { x_m365_measured_window: measured } : {}) });
    const { models } = codexCatalog([
      powerPoint("auto(ppt)", "auto", 650_000),
      powerPoint("claude-sonnet-5.6(ppt)", "claude-sonnet-5.6", 650_000),
      powerPoint("gpt-6.2-sol(ppt)", "gpt-6.2-sol", 850_000),
      powerPoint("gpt-6.3-astra(ppt)_credit", "gpt-6.3-astra"),
    ]);
    expect(models.map((m) => m.context_window)).toEqual([375_000, 375_000, 650_000, 650_000]);
    expect((models[1].supported_reasoning_levels as { effort: string }[]).map((l) => l.effort)).toEqual(["low", "medium", "high", "xhigh", "max"]);
    expect(models[1].input_modalities).toEqual(["text"]);
    process.env.M365_DEFAULT_BACKEND = "ppt";
    expect(codexCatalog([{ id: "gpt-6.2-sol" }, { id: "claude-sonnet-5.6" }]).models.map((m) => m.context_window)).toEqual([650_000, 375_000]);
  });

  it("gives a Word model the levels Word's agent takes, whatever levels the `chat` backend's model of that name has", () => {
    const [word, chat] = codexCatalog([
      { id: "claude-sonnet-5(word)", x_m365_backend: "word", x_m365_model: "claude-sonnet-5" },
      { id: "claude-sonnet-5(chat)_640k", x_m365_backend: "chat", x_m365_model: "claude-sonnet-5", input_modalities: ["text", "image"] },
    ]).models;
    const efforts = (m: Record<string, unknown>) => (m.supported_reasoning_levels as { effort: string }[]).map((l) => l.effort);
    expect(efforts(word)).toEqual(["low", "medium", "high", "xhigh", "max"]);
    expect(efforts(chat)).toEqual(["low", "medium", "high"]);
    expect(word.input_modalities).toEqual(["text"]);
  });

  it("treats an ID without a backend as M365_DEFAULT_BACKEND sends it", () => {
    process.env.M365_DEFAULT_BACKEND = "cowork";
    const [sonnet, chatOnly] = codexCatalog([{ id: "claude-sonnet-5.5" }, { id: "claude-sonnet-5" }]).models;
    const efforts = (m: Record<string, unknown>) => (m.supported_reasoning_levels as { effort: string }[]).map((l) => l.effort);
    expect(efforts(sonnet)).toEqual(["low", "medium", "high", "xhigh", "max"]);
    expect(sonnet.input_modalities).toEqual(["text"]);
    expect(efforts(chatOnly)).toEqual(["low", "medium", "high"]);
    expect(chatOnly.input_modalities).toEqual(["text", "image"]);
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
