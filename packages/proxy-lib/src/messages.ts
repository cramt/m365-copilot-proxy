import { z } from "zod/v4";
import { chatEvents, estimateTokens, gatewayModelId, randomId, sseFrame } from "./chat-events.js";
import { handleChatCompletion, type SessionPool } from "./handler.js";
import { ChatCompletionRequest } from "./schemas.js";
import { reportsUsage } from "./usage.js";

// POST /v1/messages: the Anthropic Messages API, which is the only API Claude
// Code speaks. As with /v1/responses, a request becomes a chat-completions
// request for the same handler, and its stream comes back live as Messages
// events, so Claude Code can point straight at the proxy (ANTHROPIC_BASE_URL)
// instead of going through copilot-api.

type ChatBody = z.infer<typeof ChatCompletionRequest>;

export const MessagesRequest = z.object({
  model: z.string().optional(),
  system: z.union([z.string(), z.array(z.any())]).nullish(),
  // Claude Code 2.1 also sends `system` messages between the turns (its environment reminder).
  messages: z.array(z.object({ role: z.enum(["user", "assistant", "system"]), content: z.union([z.string(), z.array(z.any())]) }).passthrough()).min(1),
  tools: z.array(z.any()).nullish(),
  tool_choice: z.any().optional(),
  stream: z.boolean().optional(),
  max_tokens: z.number().optional(),
  metadata: z.object({ user_id: z.string().nullish() }).passthrough().nullish(),
  output_config: z.object({ effort: z.string().nullish() }).passthrough().nullish(),
}).passthrough();
export type MessagesRequest = z.infer<typeof MessagesRequest>;

function blockText(block: any): string | null {
  if (typeof block === "string") return block;
  return block?.type === "text" && typeof block.text === "string" ? block.text : null;
}

/** A system prompt sent as blocks (Claude Code sends several, with cache_control) as one text. */
function systemText(system: MessagesRequest["system"]): string {
  if (!system) return "";
  if (typeof system === "string") return system;
  return system.map(blockText).filter((t): t is string => !!t?.trim()).join("\n\n");
}

/** A tool result's content: its text, or, when it holds images (Claude Code's Read of an image file),
 *  text and image parts, so the handler attaches each image to the turn that carries the result. */
function resultContent(content: unknown, isError: boolean): string | Record<string, unknown>[] {
  const prefix = isError ? "Error: " : "";
  if (typeof content === "string") return `${prefix}${content}`;
  if (!Array.isArray(content)) return `${prefix}${content == null ? "" : JSON.stringify(content)}`;
  const text = `${prefix}${content.map(blockText).filter((t): t is string => !!t).join("\n")}`;
  const images = content.filter((b) => b?.type === "image").map(imagePart).filter((p): p is Record<string, unknown> => !!p);
  return images.length ? [...(text ? [{ type: "text", text }] : []), ...images] : text;
}

function imagePart(block: any): Record<string, unknown> | null {
  const src = block?.source;
  if (src?.type === "base64" && src.data) return { type: "image_url", image_url: { url: `data:${src.media_type ?? "image/png"};base64,${src.data}` } };
  if (src?.type === "url" && src.url) return { type: "image_url", image_url: { url: src.url } };
  return null;
}

function documentPart(block: any): Record<string, unknown> | null {
  const src = block?.source;
  if (src?.type === "base64" && src.data) return { type: "file", file: { filename: block.title ?? "document.pdf", file_data: `data:${src.media_type ?? "application/pdf"};base64,${src.data}` } };
  if (src?.type === "text" && typeof src.data === "string") return { type: "text", text: src.data };
  return null;
}

/** Claude Code's session id, from metadata.user_id: `user_…_account_…_session_<uuid>`, or (2.x) JSON with
 *  `session_id`. It keys the M365 conversation, as copilot-api did. */
function sessionKey(userId: string | null | undefined): string | undefined {
  if (!userId) return undefined;
  const legacy = /_session_(.+)$/.exec(userId)?.[1];
  if (legacy) return legacy;
  try {
    const parsed = JSON.parse(userId);
    if (typeof parsed?.session_id === "string" && parsed.session_id) return parsed.session_id;
  } catch {}
  return userId;
}

/** A Messages request as the chat-completions request the handler takes. */
export function messagesToChat(req: MessagesRequest): ChatBody {
  const messages: Record<string, any>[] = [];
  const system = systemText(req.system);
  if (system.trim()) messages.push({ role: "system", content: system });
  for (const m of req.messages) {
    const blocks = typeof m.content === "string" ? [{ type: "text", text: m.content }] : m.content;
    if (m.role === "system") {
      // User text, as copilot-api sends it: a follow-up turn drops system messages, and
      // Sonnet 5 reads a <system> block in the turn as an injection (AGENTS.md).
      const text = blocks.map(blockText).filter((t): t is string => !!t?.trim()).join("\n\n");
      if (text) messages.push({ role: "user", content: text });
      continue;
    }
    if (m.role === "assistant") {
      const text = blocks.map(blockText).filter((t): t is string => t !== null).join("");
      const calls = blocks.filter((b: any) => b?.type === "tool_use").map((b: any) => ({ id: b.id, type: "function", function: { name: b.name, arguments: JSON.stringify(b.input ?? {}) } }));
      if (text || calls.length) messages.push({ role: "assistant", content: text, ...(calls.length ? { tool_calls: calls } : {}) });
      continue;
    }
    // A user turn: its tool results first (they answer the assistant's calls), then what the user wrote.
    const parts: Record<string, unknown>[] = [];
    for (const b of blocks) {
      if (b?.type === "tool_result") {
        messages.push({ role: "tool", tool_call_id: b.tool_use_id, content: resultContent(b.content, !!b.is_error) });
        continue;
      }
      const text = blockText(b);
      const part = text !== null ? { type: "text", text } : b?.type === "image" ? imagePart(b) : b?.type === "document" ? documentPart(b) : null;
      if (part) parts.push(part);
    }
    if (parts.length) messages.push({ role: "user", content: parts.every((p) => p.type === "text") ? parts.map((p) => p.text).join("\n\n") : parts });
  }
  const tools = (req.tools ?? [])
    .filter((t: any) => t && typeof t.name === "string" && (t.type === undefined || t.type === "custom"))
    .map((t: any) => ({ type: "function", function: { name: t.name, description: t.description, parameters: t.input_schema ?? { type: "object", properties: {} } } }));
  const c = req.tool_choice as Record<string, any> | undefined;
  const toolChoice = c?.type === "auto" ? "auto" : c?.type === "any" ? "required" : c?.type === "none" ? "none" : c?.type === "tool" && c.name ? { type: "function", function: { name: c.name } } : undefined;
  const key = sessionKey(req.metadata?.user_id);
  const model = gatewayModelId(req.model);
  return ChatCompletionRequest.parse({
    ...(model ? { model } : {}),
    messages,
    // The client's own choice: a request that doesn't stream gets the handler's JSON, with its real
    // status (a 429's Retry-After included) and its bounded budget wait.
    stream: Boolean(req.stream),
    ...(req.stream ? { stream_options: { include_usage: true } } : {}),
    ...(tools.length ? { tools } : {}),
    ...(toolChoice && tools.length ? { tool_choice: toolChoice } : {}),
    ...(key ? { prompt_cache_key: key } : {}),
    // Claude Code's effort: the reasoning effort of the agent runtime (Cowork, Code) and of an Office
    // app's agent, and on Chat the thinking level of a tone that has levels.
    ...(req.output_config?.effort ? { reasoning_effort: req.output_config.effort } : {}),
  });
}

const STOP_REASON: Record<string, string> = { tool_calls: "tool_use", length: "max_tokens", stop: "end_turn" };

/** The chat handler's reply as Messages events, as they arrive: thinking, text and tool_use blocks. */
export async function* messagesEvents(chatRes: Response, opts: { model: string; inputTokens: number }): AsyncGenerator<{ event: string; data: Record<string, unknown> }> {
  const id = randomId("msg");
  const content: Record<string, any>[] = [];
  // Set by start() and close(); the cast keeps TS from narrowing it to null in the loop below.
  let open = null as { index: number; type: string } | null;
  const tools = new Map<number, { index: number; args: string }>();
  let outChars = 0;
  const close = function* () {
    if (!open) return;
    if (open.type === "thinking") yield { event: "content_block_delta", data: { type: "content_block_delta", index: open.index, delta: { type: "signature_delta", signature: "" } } };
    yield { event: "content_block_stop", data: { type: "content_block_stop", index: open.index } };
    open = null;
  };
  const start = function* (block: Record<string, any>) {
    yield* close();
    const index = content.push(block) - 1;
    open = { index, type: block.type };
    const shown = block.type === "tool_use" ? { ...block, input: {} } : block.type === "thinking" ? { ...block, thinking: "" } : { ...block, text: "" };
    yield { event: "content_block_start", data: { type: "content_block_start", index, content_block: shown } };
  };
  yield { event: "message_start", data: { type: "message_start", message: { id, type: "message", role: "assistant", model: opts.model, content: [], stop_reason: null, stop_sequence: null, usage: { input_tokens: opts.inputTokens, output_tokens: 1 } } } };
  for await (const e of chatEvents(chatRes)) {
    switch (e.kind) {
      case "ping":
        yield { event: "ping", data: { type: "ping" } };
        break;
      case "reasoning":
        if (open?.type !== "thinking") yield* start({ type: "thinking", thinking: "", signature: "" });
        content[open!.index].thinking += e.text;
        yield { event: "content_block_delta", data: { type: "content_block_delta", index: open!.index, delta: { type: "thinking_delta", thinking: e.text } } };
        break;
      case "text":
        if (open?.type !== "text") yield* start({ type: "text", text: "" });
        content[open!.index].text += e.text;
        outChars += e.text.length;
        yield { event: "content_block_delta", data: { type: "content_block_delta", index: open!.index, delta: { type: "text_delta", text: e.text } } };
        break;
      case "tool_start":
        yield* start({ type: "tool_use", id: e.id, name: e.name, input: {} });
        tools.set(e.index, { index: open!.index, args: "" });
        break;
      case "tool_args": {
        const t = tools.get(e.index);
        if (!t) break;
        t.args += e.text;
        outChars += e.text.length;
        try {
          content[t.index].input = JSON.parse(t.args);
        } catch {}
        yield { event: "content_block_delta", data: { type: "content_block_delta", index: t.index, delta: { type: "input_json_delta", partial_json: e.text } } };
        break;
      }
      case "error":
        yield* close();
        yield { event: "error", data: { type: "error", error: { type: anthropicErrorType(e.status, e.type), message: e.message } } };
        return;
      case "finish": {
        yield* close();
        const usage = { input_tokens: e.usage?.prompt_tokens ?? opts.inputTokens, output_tokens: e.usage?.completion_tokens ?? Math.ceil(outChars / 4) };
        yield { event: "message_delta", data: { type: "message_delta", delta: { stop_reason: tools.size ? "tool_use" : STOP_REASON[e.reason] ?? "end_turn", stop_sequence: null }, usage: { output_tokens: usage.output_tokens } } };
        // The whole message, for a client that doesn't stream (the stream's frame is only its type).
        yield { event: "message_stop", data: { type: "message_stop", message: { id, type: "message", role: "assistant", model: opts.model, content, usage } } };
        return;
      }
    }
  }
}

const ERROR_TYPE: Record<number, string> = { 400: "invalid_request_error", 401: "authentication_error", 403: "permission_error", 404: "not_found_error", 413: "request_too_large", 429: "rate_limit_error", 529: "overloaded_error" };

/** A failed turn's Anthropic error type: by its status when it had one (a failure before the stream),
 *  else by the handler's error type (an error chunk); `api_error` for the rest. */
function anthropicErrorType(status: number | undefined, type: string | undefined): string {
  if (status && ERROR_TYPE[status]) return ERROR_TYPE[status];
  return type && Object.values(ERROR_TYPE).includes(type) ? type : "api_error";
}

export function anthropicError(status: number, message: string): Response {
  return new Response(JSON.stringify({ type: "error", error: { type: ERROR_TYPE[status] ?? "api_error", message } }), { status, headers: { "Content-Type": "application/json" } });
}

/** Handle POST /v1/messages: streamed as SSE, or one message. */
export async function handleMessages(req: MessagesRequest, pool: SessionPool, opts: { signal?: AbortSignal; userAgent?: string | null } = {}): Promise<Response> {
  let chat: ChatBody;
  try {
    chat = messagesToChat(req);
  } catch (err: any) {
    return anthropicError(400, `Unsupported Messages request: ${err?.message ?? err}`);
  }
  // Errors come back as the handler's error chunk, which messagesEvents turns into an `error` event:
  // the text a gateway's client needs instead would read as a finished turn here.
  const chatRes = await handleChatCompletion(chat, pool, { signal: opts.signal, userAgent: opts.userAgent ?? null, streamErrors: "chunk" });
  if (!chatRes.ok) {
    const body = await chatRes.json().catch(() => null) as Record<string, any> | null;
    const res = anthropicError(chatRes.status, body?.error?.message ?? `HTTP ${chatRes.status}`);
    const retryAfter = chatRes.headers.get("retry-after");
    if (retryAfter) res.headers.set("Retry-After", retryAfter);
    return res;
  }
  const model = req.model ?? chat.model;
  // M365_REPORT_USAGE=0 reports zeros, as the handler does.
  const events = messagesEvents(chatRes, { model, inputTokens: reportsUsage() ? countTokens(req) : 0 });
  if (!req.stream) {
    let message: Record<string, any> | null = null;
    let stopReason = "end_turn";
    for await (const e of events) {
      if (e.event === "error") {
        const error = e.data.error as { type?: string; message?: string } | undefined;
        const status = Number(Object.entries(ERROR_TYPE).find(([, t]) => t === error?.type)?.[0]) || 502;
        return anthropicError(status, String(error?.message ?? "M365 request failed"));
      }
      if (e.event === "message_delta") stopReason = String((e.data.delta as any)?.stop_reason ?? stopReason);
      if (e.event === "message_stop") message = e.data.message as Record<string, any>;
    }
    if (!message) return anthropicError(502, "M365 returned no message");
    return new Response(JSON.stringify({ ...message, stop_reason: stopReason, stop_sequence: null }), { status: 200, headers: { "Content-Type": "application/json" } });
  }
  const enc = new TextEncoder();
  const stream = new ReadableStream<Uint8Array>({
    async pull(controller) {
      try {
        const { value, done } = await events.next();
        if (done) controller.close();
        else controller.enqueue(enc.encode(sseFrame(value.event, value.event === "message_stop" ? { type: "message_stop" } : value.data)));
      } catch (err: any) {
        controller.enqueue(enc.encode(sseFrame("error", { type: "error", error: { type: "api_error", message: err?.message ?? String(err) } })));
        controller.close();
      }
    },
    cancel() {
      void events.return(undefined);
    },
  });
  return new Response(stream, { status: 200, headers: { "Content-Type": "text/event-stream", "Cache-Control": "no-cache", Connection: "keep-alive" } });
}

/** POST /v1/messages/count_tokens: an estimate (4 UTF-8 bytes a token), as the chat handler counts:
 *  without the base64 payloads of images and documents, which the handler uploads, not prompts. */
export function countTokens(req: Pick<MessagesRequest, "system" | "messages" | "tools">): number {
  return estimateTokens(req.system ?? "") + estimateTokens(withoutPayloads(req.messages)) + estimateTokens(req.tools ?? []);
}

/** A value with each base64 `source` (an image's or a document's) emptied of its data. */
function withoutPayloads(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(withoutPayloads);
  if (!value || typeof value !== "object") return value;
  const v = value as Record<string, unknown>;
  if (v.type === "base64" && typeof v.data === "string") return { ...v, data: "" };
  return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, withoutPayloads(x)]));
}
