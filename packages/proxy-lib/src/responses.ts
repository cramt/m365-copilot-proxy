import { readFileSync } from "node:fs";
import { defaultBackend, envFlag, officeAgentFor, officeAgentModelFor, resolveModelRoute, thinkingLevelsForModel } from "@m365-copilot/core";
import { z } from "zod/v4";
import { chatEvents, estimateTokens, gatewayModelId, randomId, sseFrame, type ChatUsage } from "./chat-events.js";
import { handleChatCompletion, type SessionPool } from "./handler.js";
import { ChatCompletionRequest } from "./schemas.js";

type ChatBody = z.infer<typeof ChatCompletionRequest>;

// POST /v1/responses: the OpenAI Responses API, which is the only API Codex
// speaks. Codex used to reach the proxy through copilot-api, a second
// translation hop with failure modes of its own (hosted tools refused with a
// 400, "Tool Call Tips" contradicting the shell routing, error chunks it can't
// read). Here a Responses request becomes a chat-completions request for the
// same handler, and its stream comes back as Responses events: Codex can point
// straight at the proxy (wire_api = "responses").

export const ResponsesRequest = z.object({
  model: z.string().optional(),
  instructions: z.string().nullish(),
  input: z.union([z.string(), z.array(z.any())]).optional(),
  tools: z.array(z.any()).nullish(),
  tool_choice: z.any().optional(),
  stream: z.boolean().optional(),
  prompt_cache_key: z.string().nullish(),
  reasoning: z.object({ effort: z.string().nullish() }).passthrough().nullish(),
  previous_response_id: z.string().nullish(),
  user: z.string().nullish(),
}).passthrough();
export type ResponsesRequest = z.infer<typeof ResponsesRequest>;

// Tools the model provider runs itself. M365 has none of them, and passing them
// on as functions would let the model call what nothing executes.
const HOSTED_TOOLS = new Set(["web_search", "web_search_preview", "tool_search", "image_generation", "file_search", "code_interpreter", "computer_use", "computer_use_preview", "local_shell", "mcp"]);

type ChatTool = { type: "function"; function: { name: string; description?: string; parameters?: unknown } };

/** A tool as Codex declared it: its own name, the namespace it's in, and whether it's custom (freeform). */
export interface ResponsesToolRef {
  name: string;
  namespace?: string;
  custom: boolean;
}

const CUSTOM_TOOL_PARAMETERS = { type: "object", properties: { input: { type: "string", description: "The tool's raw input" } }, required: ["input"] };

/** The name the model sees: `<namespace>__<name>` for a tool in a namespace, as copilot-api names them
 *  (Code Mode's `exec` in `functions` is `functions__exec`, which the shell routing knows). */
function exposedName(name: string, namespace?: string | null): string {
  return namespace ? `${namespace.replace(/\./g, "_")}__${name}` : name;
}

/** Codex's tools as function tools, and what each name stands for. A custom (freeform) tool takes
 *  one `input` string. Codex 0.173 sends every tool in a namespace, and a call must go back in its own. */
export function responsesTools(list: readonly unknown[]): { tools: ChatTool[]; refs: Map<string, ResponsesToolRef> } {
  const tools: ChatTool[] = [];
  const refs = new Map<string, ResponsesToolRef>();
  const add = (raw: unknown, namespace?: string): void => {
    const t = raw as Record<string, any>;
    if (!t || typeof t !== "object") return;
    if (t.type === "namespace" && Array.isArray(t.tools)) {
      const inner = typeof t.name === "string" && t.name ? (namespace ? `${namespace}.${t.name}` : t.name) : namespace;
      for (const tool of t.tools) add(tool, inner);
      return;
    }
    if (typeof t.name !== "string" || !t.name || HOSTED_TOOLS.has(t.type)) return;
    const custom = t.type === "custom";
    if (!custom && t.type !== "function" && t.type !== undefined) return;
    const name = exposedName(t.name, namespace);
    if (refs.has(name)) return;
    refs.set(name, { name: t.name, ...(namespace ? { namespace } : {}), custom });
    tools.push({ type: "function", function: { name, description: t.description, parameters: custom ? CUSTOM_TOOL_PARAMETERS : t.parameters ?? { type: "object", properties: {} } } });
  };
  for (const t of list) add(t);
  return { tools, refs };
}

function partText(part: Record<string, any>): string | null {
  if (typeof part === "string") return part;
  if (["input_text", "output_text", "text", "summary_text"].includes(part?.type) && typeof part.text === "string") return part.text;
  if (part?.type === "refusal" && typeof part.refusal === "string") return part.refusal;
  return null;
}

function imageUrl(part: Record<string, any>): string | null {
  if (part?.type !== "input_image") return null;
  const url = typeof part.image_url === "string" ? part.image_url : part.image_url?.url;
  return typeof url === "string" && url ? url : null;
}

/** A tool's output: its text, or, when it holds images (Codex's `view_image`), text and image parts,
 *  so the handler attaches each image to the turn that carries the output. */
function toolOutput(output: unknown): string | Record<string, unknown>[] {
  if (typeof output === "string") return output;
  if (!Array.isArray(output)) return output == null ? "" : JSON.stringify(output);
  const text = output.map((p) => partText(p)).filter((t): t is string => !!t).join("\n");
  const images = output.map(imageUrl).filter((u): u is string => !!u).map((url) => ({ type: "image_url", image_url: { url } }));
  return images.length ? [...(text ? [{ type: "text", text }] : []), ...images] : text;
}

function messageContent(content: unknown, role: string): unknown {
  if (typeof content === "string" || content == null) return content ?? "";
  if (!Array.isArray(content)) return String(content);
  const parts: Record<string, unknown>[] = [];
  for (const p of content) {
    const text = partText(p);
    const url = imageUrl(p);
    if (text !== null) parts.push({ type: "text", text });
    else if (url) parts.push({ type: "image_url", image_url: { url } });
    else if (p?.type === "input_file" && p.file_data) parts.push({ type: "file", file: { filename: p.filename, file_data: p.file_data } });
  }
  // Assistant turns are plain text to the chat handler.
  if (role === "assistant") return parts.map((p) => p.text ?? "").join("");
  // Text alone reads as one text, its parts apart: the handler joins parts with nothing between them,
  // which ran Codex's `</skills_instructions><permissions instructions>` together.
  if (parts.every((p) => p.type === "text")) return parts.map((p) => p.text).join("\n\n");
  return parts;
}

/** A Responses request as the chat-completions request the handler takes, and what each tool name stands for. */
export function responsesToChat(req: ResponsesRequest): { chat: ChatBody; refs: Map<string, ResponsesToolRef> } {
  const items = typeof req.input === "string" ? [{ type: "message", role: "user", content: req.input }] : req.input ?? [];
  const extraTools: unknown[] = [];
  const messages: Record<string, any>[] = [];
  if (req.instructions?.trim()) messages.push({ role: "system", content: req.instructions });
  // Calls go on the assistant turn just before them, which Codex sends as a separate message item.
  const assistant = (): Record<string, any> => {
    const last = messages.at(-1);
    if (last?.role === "assistant") return last;
    const msg = { role: "assistant", content: "" as string | null, tool_calls: [] as unknown[] };
    messages.push(msg);
    return msg;
  };
  const started = () => messages.some((m) => m.role !== "system");
  for (const raw of items) {
    const item = raw as Record<string, any>;
    const type = item?.type ?? (item?.role ? "message" : undefined);
    switch (type) {
      case "message": {
        // Developer (and system) items before the conversation are its system prompt; one Codex adds
        // later (new permissions, turn context) goes as user text, since a follow-up turn sends no
        // system message (formatDeltaMessages) and the item would be lost.
        const instructions = item.role === "developer" || item.role === "system";
        const role = instructions ? (started() ? "user" : "system") : item.role ?? "user";
        const content = messageContent(item.content, role);
        if (role === "assistant" && messages.at(-1)?.role === "assistant" && !(messages.at(-1)!.tool_calls?.length)) {
          messages.at(-1)!.content = `${messages.at(-1)!.content ?? ""}${content}`;
        } else if (!(Array.isArray(content) && content.length === 0) && content !== "") messages.push({ role, content });
        break;
      }
      case "function_call": {
        const msg = assistant();
        (msg.tool_calls ??= []).push({ id: item.call_id ?? item.id, type: "function", function: { name: exposedName(item.name, item.namespace), arguments: typeof item.arguments === "string" ? item.arguments : JSON.stringify(item.arguments ?? {}) } });
        break;
      }
      case "custom_tool_call": {
        const msg = assistant();
        (msg.tool_calls ??= []).push({ id: item.call_id ?? item.id, type: "function", function: { name: exposedName(item.name, item.namespace), arguments: JSON.stringify({ input: item.input ?? "" }) } });
        break;
      }
      case "function_call_output":
      case "custom_tool_call_output": {
        const output = toolOutput(item.output);
        // Context the Codex app adds as an output with no call (its page snapshot) goes as user text.
        if (item.call_id) messages.push({ role: "tool", tool_call_id: item.call_id, content: output });
        else {
          const label = `${item.name ?? "Tool"} output:\n`;
          messages.push({ role: "user", content: typeof output === "string" ? `${label}${output}` : [{ type: "text", text: label }, ...output] });
        }
        break;
      }
      case "additional_tools":
        extraTools.push(...(Array.isArray(item.tools) ? item.tools : []));
        break;
      default:
        break; // reasoning, web_search_call and the rest: nothing M365 can use
    }
  }
  for (const m of messages) if (m.role === "assistant" && !m.tool_calls?.length) delete m.tool_calls;
  const { tools, refs } = responsesTools([...extraTools, ...(req.tools ?? [])]);
  const choice = req.tool_choice;
  const toolChoice = typeof choice === "string" && ["auto", "none", "required"].includes(choice)
    ? choice
    : choice && typeof choice === "object" && typeof choice.name === "string"
      ? { type: "function", function: { name: exposedName(choice.name, choice.namespace) } }
      : undefined;
  const model = gatewayModelId(req.model);
  const chat = ChatCompletionRequest.parse({
    ...(model ? { model } : {}),
    messages,
    // The client's own choice: a request that doesn't stream gets the handler's JSON, with its real
    // status (a 429's Retry-After included) and its bounded budget wait.
    stream: Boolean(req.stream),
    ...(req.stream ? { stream_options: { include_usage: true } } : {}),
    ...(tools.length ? { tools } : {}),
    ...(toolChoice && tools.length ? { tool_choice: toolChoice } : {}),
    ...(req.prompt_cache_key ? { prompt_cache_key: req.prompt_cache_key } : {}),
    ...(req.user ? { user: req.user } : {}),
    ...(req.reasoning?.effort ? { reasoning_effort: req.reasoning.effort } : {}),
  });
  return { chat, refs };
}

function responsesUsage(usage: ChatUsage | undefined, fallbackIn: number, fallbackOut: number) {
  const input = usage?.prompt_tokens ?? fallbackIn;
  const output = usage?.completion_tokens ?? fallbackOut;
  return { input_tokens: input, input_tokens_details: { cached_tokens: 0 }, output_tokens: output, output_tokens_details: { reasoning_tokens: 0 }, total_tokens: input + output };
}

/**
 * The chat handler's reply as Responses events, as they arrive: the chain of thought as a
 * reasoning summary (Codex shows it while the turn runs), the text as a message, each tool call
 * as a function_call or, for a custom tool, a custom_tool_call. A failure ends in response.failed.
 */
export async function* responsesEvents(chatRes: Response, opts: { model: string; refs: ReadonlyMap<string, ResponsesToolRef>; inputTokens: number }): AsyncGenerator<{ type: string; [k: string]: unknown }> {
  const id = randomId("resp");
  const created = Math.floor(Date.now() / 1000);
  const output: Record<string, any>[] = [];
  let seq = 0;
  const base = (status: string, extra: Record<string, unknown> = {}) => ({ id, object: "response", created_at: created, status, model: opts.model, output, parallel_tool_calls: false, tool_choice: "auto", tools: [], ...extra });
  const ev = (type: string, data: Record<string, unknown>) => ({ type, sequence_number: seq++, ...data });

  let reasoning: { item: Record<string, any>; index: number; text: string } | null = null;
  let message: { item: Record<string, any>; index: number; text: string } | null = null;
  const tools = new Map<number, { item: Record<string, any>; index: number; args: string; custom: boolean }>();
  let outChars = 0;

  const closeReasoning = function* () {
    if (!reasoning) return;
    const { item, index, text } = reasoning;
    yield ev("response.reasoning_summary_text.done", { item_id: item.id, output_index: index, summary_index: 0, text });
    yield ev("response.reasoning_summary_part.done", { item_id: item.id, output_index: index, summary_index: 0, part: { type: "summary_text", text } });
    item.summary = [{ type: "summary_text", text }];
    yield ev("response.output_item.done", { output_index: index, item });
    reasoning = null;
  };
  const closeMessage = function* () {
    if (!message) return;
    const { item, index, text } = message;
    const part = { type: "output_text", text, annotations: [] };
    yield ev("response.output_text.done", { item_id: item.id, output_index: index, content_index: 0, text });
    yield ev("response.content_part.done", { item_id: item.id, output_index: index, content_index: 0, part });
    item.content = [part];
    item.status = "completed";
    yield ev("response.output_item.done", { output_index: index, item });
    message = null;
  };

  yield ev("response.created", { response: base("in_progress") });
  yield ev("response.in_progress", { response: base("in_progress") });
  for await (const e of chatEvents(chatRes)) {
    switch (e.kind) {
      case "ping":
        yield ev("response.in_progress", { response: base("in_progress") });
        break;
      case "reasoning": {
        yield* closeMessage();
        if (!reasoning) {
          const item = { type: "reasoning", id: randomId("rs"), summary: [] as unknown[] };
          reasoning = { item, index: output.push(item) - 1, text: "" };
          yield ev("response.output_item.added", { output_index: reasoning.index, item: { ...item } });
          yield ev("response.reasoning_summary_part.added", { item_id: item.id, output_index: reasoning.index, summary_index: 0, part: { type: "summary_text", text: "" } });
        }
        reasoning.text += e.text;
        yield ev("response.reasoning_summary_text.delta", { item_id: reasoning.item.id, output_index: reasoning.index, summary_index: 0, delta: e.text });
        break;
      }
      case "text": {
        yield* closeReasoning();
        if (!message) {
          const item = { type: "message", id: randomId("msg"), role: "assistant", status: "in_progress", content: [] as unknown[] };
          message = { item, index: output.push(item) - 1, text: "" };
          yield ev("response.output_item.added", { output_index: message.index, item: { ...item } });
          yield ev("response.content_part.added", { item_id: item.id, output_index: message.index, content_index: 0, part: { type: "output_text", text: "", annotations: [] } });
        }
        message.text += e.text;
        outChars += e.text.length;
        yield ev("response.output_text.delta", { item_id: message.item.id, output_index: message.index, content_index: 0, delta: e.text });
        break;
      }
      case "tool_start": {
        yield* closeReasoning();
        yield* closeMessage();
        const ref = opts.refs.get(e.name);
        const custom = ref?.custom ?? false;
        const common = { call_id: e.id, name: ref?.name ?? e.name, ...(ref?.namespace ? { namespace: ref.namespace } : {}) };
        const item = custom
          ? { type: "custom_tool_call", id: randomId("ctc"), ...common, input: "", status: "in_progress" }
          : { type: "function_call", id: randomId("fc"), ...common, arguments: "", status: "in_progress" };
        tools.set(e.index, { item, index: output.push(item) - 1, args: "", custom });
        yield ev("response.output_item.added", { output_index: output.length - 1, item: { ...item } });
        break;
      }
      case "tool_args": {
        const t = tools.get(e.index);
        if (!t) break;
        t.args += e.text;
        outChars += e.text.length;
        if (!t.custom) yield ev("response.function_call_arguments.delta", { item_id: t.item.id, output_index: t.index, delta: e.text });
        break;
      }
      case "error":
        yield* closeReasoning();
        yield* closeMessage();
        yield ev("response.failed", { response: base("failed", { error: { code: e.code ?? "server_error", message: e.message } }) });
        return;
      case "finish": {
        yield* closeReasoning();
        yield* closeMessage();
        for (const t of tools.values()) {
          if (t.custom) {
            let input = t.args;
            try {
              const parsed = JSON.parse(t.args);
              if (typeof parsed?.input === "string") input = parsed.input;
            } catch {}
            t.item.input = input;
            yield ev("response.custom_tool_call_input.delta", { item_id: t.item.id, output_index: t.index, delta: input });
            yield ev("response.custom_tool_call_input.done", { item_id: t.item.id, output_index: t.index, input });
          } else {
            t.item.arguments = t.args;
            yield ev("response.function_call_arguments.done", { item_id: t.item.id, output_index: t.index, arguments: t.args });
          }
          t.item.status = "completed";
          yield ev("response.output_item.done", { output_index: t.index, item: t.item });
        }
        const status = e.reason === "length" ? "incomplete" : "completed";
        yield ev(status === "incomplete" ? "response.incomplete" : "response.completed", {
          response: base(status, { usage: responsesUsage(e.usage, opts.inputTokens, Math.ceil(outChars / 4)), ...(status === "incomplete" ? { incomplete_details: { reason: "max_output_tokens" } } : {}) }),
        });
        return;
      }
    }
  }
}

/** Handle POST /v1/responses: streamed as SSE, or one response object. */
export async function handleResponses(req: ResponsesRequest, pool: SessionPool, opts: { signal?: AbortSignal; userAgent?: string | null } = {}): Promise<Response> {
  if (req.previous_response_id) {
    return jsonError(400, "previous_response_id isn't supported: send the whole conversation as input (store: false).", "invalid_request_error");
  }
  let converted: ReturnType<typeof responsesToChat>;
  try {
    converted = responsesToChat(req);
  } catch (err: any) {
    return jsonError(400, `Unsupported Responses request: ${err?.message ?? err}`, "invalid_request_error");
  }
  if (converted.chat.messages.length === 0) return jsonError(400, "input is empty", "invalid_request_error");
  // Errors come back as the handler's error chunk, which responsesEvents turns into response.failed:
  // the text a gateway's client needs instead would read as a completed turn here.
  const chatRes = await handleChatCompletion(converted.chat, pool, { signal: opts.signal, userAgent: opts.userAgent ?? null, streamErrors: "chunk" });
  // A request refused before any stream (bad model, throttled, …) keeps its status.
  if (!chatRes.ok) return chatRes;
  const events = responsesEvents(chatRes, { model: req.model ?? converted.chat.model, refs: converted.refs, inputTokens: estimateTokens(req.input) + estimateTokens(req.instructions ?? "") });
  if (!req.stream) {
    let last: Record<string, any> | null = null;
    for await (const e of events) if (e.type === "response.completed" || e.type === "response.incomplete" || e.type === "response.failed") last = e;
    const response = (last?.response ?? null) as Record<string, any> | null;
    if (!response) return jsonError(502, "M365 returned no response", "server_error");
    if (response.status === "failed") return jsonError(502, response.error?.message ?? "M365 request failed", response.error?.code ?? "server_error");
    return new Response(JSON.stringify(response), { status: 200, headers: { "Content-Type": "application/json" } });
  }
  const enc = new TextEncoder();
  const stream = new ReadableStream<Uint8Array>({
    async pull(controller) {
      try {
        const { value, done } = await events.next();
        if (done) controller.close();
        else controller.enqueue(enc.encode(sseFrame(value.type, value)));
      } catch (err: any) {
        controller.enqueue(enc.encode(sseFrame("response.failed", { type: "response.failed", response: { status: "failed", error: { code: "server_error", message: err?.message ?? String(err) } } })));
        controller.close();
      }
    },
    cancel() {
      void events.return(undefined);
    },
  });
  return new Response(stream, { status: 200, headers: { "Content-Type": "text/event-stream", "Cache-Control": "no-cache", Connection: "keep-alive" } });
}

function jsonError(status: number, message: string, code: string): Response {
  return new Response(JSON.stringify({ error: { message, type: code, code } }), { status, headers: { "Content-Type": "application/json" } });
}

// --- Codex's model catalog --------------------------------------------------------------
//
// Codex sets itself up from the provider's catalog (GET /models?client_version=…): its
// system prompt (base_instructions / model_messages), its tool mode, shell and patch
// tools. Left to copilot-api's catalog, Codex sends OpenAI's own 20k-character prompt
// ("You are Codex, an agent based on GPT-6…"), which M365's models refuse to play, and
// runs in Code Mode, where the one shell-like tool takes JavaScript. Served here, every
// model gets a short user-voice brief and direct tools: a shell (Codex 0.157 runs
// shell_command as exec_command) and apply_patch, which the proxy's shell routing
// handles without a wrapper. Codex fetches it only when told to (model_catalog_url,
// docs/claude-code-codex.md); the same JSON works as a static model_catalog_json.

/** The brief that cut Codex's M365 turns per task from 5.3 to 2.3 live (docs/claude-code-codex.md). */
export const CODEX_BRIEF =
  "I'm working on a project in the current directory of my computer. My terminal tools run the commands and file edits you ask for, and I send you back their output. Please work through the task step by step with those tools, and finish with a short answer.";

/** Codex asks for its catalog with its own User-Agent (`codex_cli_rs/…`, `codex_exec/…`) and `?client_version=`. */
export function isCodexClient(userAgent: string | null | undefined, url: URL): boolean {
  return /^codex[_\-\s]/i.test(userAgent?.trim() ?? "") || url.searchParams.has("client_version");
}

function codexInstructions(): string {
  const file = process.env.M365_CODEX_INSTRUCTIONS_FILE?.trim();
  if (file) {
    try {
      return readFileSync(file, "utf8").trim() || CODEX_BRIEF;
    } catch {}
  }
  return CODEX_BRIEF;
}

/** The window Codex compacts against: what M365 keeps of a conversation whole (hypotheses §47), not
 *  the advertised 1M. A Chat ID's measured window (`_272k`) is what one turn reads, and so is that of an
 *  Office app's model, so it only caps that; the agent runtime (Cowork, Code) keeps the history itself, so
 *  its measured window stands. An Office app's agent puts a summary in place of a conversation that is
 *  longer than about 1.7M characters of code and text on Auto, 1.6M to 2.0M on Sonnet 5.5 and 3.1M on
 *  GPT-6.1 Sol, the entries measured that far, and sooner when the text is denser (§78 F234; Excel's Auto
 *  and Sonnet 5.5 between 1.50M and 1.60M characters of dense logs, §82 F254). On PowerPoint's agent the
 *  GPT-6.2 Sol entry named the marked line of each of the seven logs of a conversation of 1.9M characters: no
 *  summary was seen up to that length, and one that kept those lines wouldn't have shown (§85 F267). Codex
 *  adds up the proxy's estimates, 4 UTF-8 bytes a token (usage.ts), and compacts at 90%: here at 1.35M and
 *  2.34M. */
function codexWindow(id: string, runtime: boolean, measured?: number, officeFamily?: "Claude" | "GPT"): number {
  const fixed = Number(process.env.M365_CODEX_CONTEXT_WINDOW);
  if (fixed > 0) return fixed;
  if (runtime && measured && measured > 0) return measured;
  const kept = officeFamily ? (officeFamily === "GPT" ? 650_000 : 375_000) : /claude/i.test(id) ? 450_000 : 225_000;
  return measured && measured > 0 ? Math.min(kept, measured) : kept;
}

/** Efforts a Codex user can pick: the agent runtime also takes xhigh and max (core aether.ts), and so do
 *  an Office app's agent (core office-agent.ts) and a Chat tone with thinking levels (core copilot.ts);
 *  Chat ignores an effort for the other tones. */
const CHAT_EFFORTS = ["low", "medium", "high"];
const RUNTIME_EFFORTS = [...CHAT_EFFORTS, "xhigh", "max"];

export function codexModelEntry(
  id: string,
  priority: number,
  opts: { measured?: number; backend?: string; instructions?: string; inputModalities?: readonly string[]; model?: string } = {},
): Record<string, unknown> {
  const instructions = opts.instructions ?? codexInstructions();
  const runtime = opts.backend === "cowork" || opts.backend === "code";
  const officeApp = opts.backend ? officeAgentFor(opts.backend) : undefined;
  // An ID without a backend is listed without its measured window (M365_DEFAULT_BACKEND can send it to the app's agent).
  const officeModel = officeApp && officeAgentModelFor(officeApp, opts.model ?? id);
  const window = codexWindow(id, runtime, opts.measured ?? officeModel?.window, officeModel?.family);
  const chat = !runtime && officeApp === undefined;
  // An Office app's models carry the names of the `chat` backend's, whose thinking levels aren't theirs.
  const levels = chat ? thinkingLevelsForModel(opts.model ?? id) : [];
  const efforts = !chat ? RUNTIME_EFFORTS : levels.length ? levels : CHAT_EFFORTS;
  return {
    slug: id,
    display_name: id,
    description: "Microsoft 365 Copilot, through m365-copilot-proxy",
    default_reasoning_level: "medium",
    supported_reasoning_levels: efforts.map((effort) => ({ effort, description: `${effort} reasoning effort` })),
    shell_type: process.env.M365_CODEX_SHELL_TYPE?.trim() || "shell_command",
    visibility: "list",
    supported_in_api: true,
    priority,
    minimal_client_version: [0, 0, 0],
    availability_nux: null,
    upgrade: null,
    base_instructions: instructions,
    model_messages: { instructions_template: instructions },
    supports_reasoning_summaries: true,
    supports_reasoning_summary_parameter: true,
    default_reasoning_summary: "auto",
    support_verbosity: false,
    default_verbosity: "medium",
    apply_patch_tool_type: process.env.M365_CODEX_APPLY_PATCH?.trim() || "freeform",
    web_search_tool_type: "text",
    supports_search_tool: false,
    truncation_policy: { mode: "tokens", limit: 10_000 },
    // One tool call per turn unless M365_ALLOW_MULTI_TOOL: say so, and Codex asks for one at a time.
    supports_parallel_tool_calls: envFlag("M365_ALLOW_MULTI_TOOL"),
    supports_image_detail_original: false,
    // What /v1/models says (Chat takes images, the agent runtime and an Office app's agent don't), else by backend.
    input_modalities: opts.inputModalities ?? (chat ? ["text", "image"] : ["text"]),
    context_window: window,
    max_context_window: window,
    auto_compact_token_limit: null,
    effective_context_window_percent: 90,
    tool_mode: process.env.M365_CODEX_TOOL_MODE?.trim() || "direct",
    use_responses_lite: false,
    multi_agent_version: null,
    multi_agent_reasoning_effort: null,
    experimental_supported_tools: [],
    include_skills_usage_instructions: false,
    include_apps_usage_instructions: false,
    include_plugin_usage_instructions: false,
    prefer_websockets: false,
    supports_reasoning_effort_updates: false,
    supports_experimental_context: false,
    guardian: null,
    node_repl_auto_review_required: false,
    node_repl_disabled: true,
    requires_sandboxed_review: false,
    auto_review_model_override: null,
    model_specialty: null,
    comp_hash: null,
    default_service_tier: null,
    service_tiers: [],
    additional_speed_tiers: [],
  };
}

/** The catalog for the models /v1/models lists, in its order. An ID without a backend goes where the
 *  handler sends it (M365_DEFAULT_BACKEND, read once). */
export function codexCatalog(models: readonly { id: string; x_m365_measured_window?: number; x_m365_backend?: string; x_m365_model?: string; input_modalities?: readonly string[] }[]): { models: Record<string, unknown>[] } {
  const instructions = codexInstructions();
  const bare = defaultBackend();
  return {
    models: models.map((m, i) => codexModelEntry(m.id, i + 1, {
      measured: m.x_m365_measured_window,
      backend: m.x_m365_backend ?? resolveModelRoute(m.id, bare).backend,
      instructions,
      inputModalities: m.input_modalities,
      model: m.x_m365_model,
    })),
  };
}
