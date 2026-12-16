// The proxy's own chat-completions stream, read back as events. The native
// Responses (/v1/responses, Codex) and Messages (/v1/messages, Claude Code)
// endpoints run each request through handleChatCompletion and re-emit what it
// streams in their client's protocol, so the M365 side stays one code path.

export interface ChatUsage {
  prompt_tokens?: number;
  completion_tokens?: number;
  total_tokens?: number;
}

export type ChatEvent =
  | { kind: "reasoning"; text: string }
  | { kind: "text"; text: string }
  | { kind: "tool_start"; index: number; id: string; name: string }
  | { kind: "tool_args"; index: number; text: string }
  | { kind: "ping" }
  | { kind: "finish"; reason: string; usage?: ChatUsage }
  // `type` is the handler's error type (`rate_limit_error`, `invalid_request_error`, `upstream_error`…),
  // `code` its code, or the type when it has none; `retryAfter` is in seconds.
  | { kind: "error"; message: string; code?: string; type?: string; status?: number; retryAfter?: number };

/** The `data:` JSON chunks of an SSE body, until `[DONE]` or its end. A consumer that stops early
 *  (the client hung up) cancels the body, so the chat handler's stream doesn't run on unread. */
export async function* sseJsonChunks(body: ReadableStream<Uint8Array>): AsyncGenerator<Record<string, any>> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let buf = "";
  let ended = false;
  try {
    for (;;) {
      const { value, done } = await reader.read();
      if (done) {
        ended = true;
        break;
      }
      buf = (buf + decoder.decode(value, { stream: true })).replace(/\r\n/g, "\n");
      let end: number;
      while ((end = buf.indexOf("\n\n")) >= 0) {
        const frame = buf.slice(0, end);
        buf = buf.slice(end + 2);
        for (const line of frame.split("\n")) {
          if (!line.startsWith("data:")) continue;
          const data = line.slice(5).trim();
          if (data === "[DONE]") {
            ended = true;
            return;
          }
          try {
            yield JSON.parse(data);
          } catch {}
        }
      }
    }
  } finally {
    if (!ended) await reader.cancel().catch(() => {});
    reader.releaseLock();
  }
}

/** An error body from the chat handler (`{error: {message, type, code}}`), as an event. */
export async function errorEvent(res: Response): Promise<ChatEvent> {
  const text = await res.text().catch(() => "");
  let message = text.slice(0, 500) || `HTTP ${res.status}`;
  let code: string | undefined;
  let type: string | undefined;
  try {
    const parsed = JSON.parse(text);
    if (typeof parsed?.error?.message === "string") message = parsed.error.message;
    if (typeof parsed?.error?.type === "string") type = parsed.error.type;
    code = typeof parsed?.error?.code === "string" ? parsed.error.code : type;
  } catch {}
  const retryAfter = Number(res.headers.get("retry-after"));
  return { kind: "error", message, code, type, status: res.status, ...(retryAfter > 0 ? { retryAfter } : {}) };
}

/**
 * What a chat-completions Response carries, in order: the chain of thought
 * (`reasoning_content`), the text, each tool call (its start, then its
 * arguments), keep-alives, and how the turn finished. A non-streamed reply
 * comes out as the same events.
 */
export async function* chatEvents(res: Response): AsyncGenerator<ChatEvent> {
  if (!res.ok) {
    yield await errorEvent(res);
    return;
  }
  if (!(res.headers.get("content-type") ?? "").includes("text/event-stream")) {
    const body = (await res.json().catch(() => null)) as Record<string, any> | null;
    const msg = body?.choices?.[0]?.message;
    if (!msg) {
      yield { kind: "error", message: body?.error?.message ?? "The chat handler returned no message" };
      return;
    }
    if (typeof msg.reasoning_content === "string" && msg.reasoning_content) yield { kind: "reasoning", text: msg.reasoning_content };
    if (typeof msg.content === "string" && msg.content) yield { kind: "text", text: msg.content };
    for (const [i, tc] of (msg.tool_calls ?? []).entries()) {
      yield { kind: "tool_start", index: i, id: tc.id, name: tc.function?.name ?? "" };
      if (tc.function?.arguments) yield { kind: "tool_args", index: i, text: tc.function.arguments };
    }
    yield { kind: "finish", reason: body?.choices?.[0]?.finish_reason ?? "stop", usage: body?.usage };
    return;
  }
  if (!res.body) {
    yield { kind: "error", message: "The chat handler's stream has no body" };
    return;
  }
  const started = new Set<number>();
  let finish: { reason: string; usage?: ChatUsage } | null = null;
  for await (const chunk of sseJsonChunks(res.body)) {
    if (chunk.error) {
      const retryAfter = Number(chunk.error.retry_after);
      yield {
        kind: "error",
        message: chunk.error.message ?? "M365 request failed",
        code: chunk.error.code ?? chunk.error.type,
        type: chunk.error.type,
        ...(retryAfter > 0 ? { retryAfter } : {}),
      };
      return;
    }
    const choice = chunk.choices?.[0];
    if (!choice) {
      if (chunk.usage && finish) finish.usage = chunk.usage;
      continue;
    }
    const delta = choice.delta ?? {};
    let carried = false;
    if (typeof delta.reasoning_content === "string" && delta.reasoning_content) {
      carried = true;
      yield { kind: "reasoning", text: delta.reasoning_content };
    }
    if (typeof delta.content === "string" && delta.content) {
      carried = true;
      yield { kind: "text", text: delta.content };
    }
    for (const tc of delta.tool_calls ?? []) {
      carried = true;
      const index = typeof tc.index === "number" ? tc.index : 0;
      if (!started.has(index)) {
        started.add(index);
        yield { kind: "tool_start", index, id: tc.id ?? `call_${index}`, name: tc.function?.name ?? "" };
      }
      if (tc.function?.arguments) yield { kind: "tool_args", index, text: tc.function.arguments };
    }
    if (choice.finish_reason) finish = { reason: choice.finish_reason, usage: chunk.usage ?? undefined };
    else if (!carried) yield { kind: "ping" };
  }
  yield { kind: "finish", reason: finish?.reason ?? "stop", usage: finish?.usage };
}

/** Estimated tokens for a body the client sends (4 UTF-8 bytes a token, as the chat handler counts). */
export function estimateTokens(value: unknown): number {
  return Math.ceil(Buffer.byteLength(typeof value === "string" ? value : JSON.stringify(value ?? ""), "utf8") / 4);
}

/** An SSE frame with an `event:` line, as the Responses and Messages APIs send them. */
export function sseFrame(event: string, data: unknown): string {
  return `event: ${event}\ndata: ${JSON.stringify(data)}\n\n`;
}

export function randomId(prefix: string): string {
  return `${prefix}_${crypto.randomUUID().replace(/-/g, "")}`;
}

/** A model ID as copilot-api names it, `m365/<id>` (the provider name its setup uses), is the proxy's
 *  `<id>`: a client moved off the gateway keeps its model names and its saved threads. */
export function gatewayModelId(model: string | null | undefined): string | undefined {
  return model?.replace(/^m365\//i, "") || undefined;
}
