import type { FetchApp } from "@m365-copilot/proxy-lib";
import { CliError, httpError } from "./errors.js";
import { loadProxyLib } from "./lazy.js";

// Chat turns go through the proxy's own OpenAI-compatible handler, in process
// (proxy-lib's createApp(): sign-in, model routing, retries, throttle handling),
// or through a running proxy with `--proxy <url>`, whose session pool and
// throttle state then serve the CLI too.

export type ContentPart =
  | { type: "text"; text: string }
  | { type: "image_url"; image_url: { url: string } }
  | { type: "file"; file: { filename: string; file_data: string } };

export interface ChatMessage {
  role: "system" | "user" | "assistant";
  content: string | ContentPart[];
}

export interface ChatRequest {
  model: string;
  messages: ChatMessage[];
  reasoningEffort?: string;
  signal?: AbortSignal;
  onText?: (delta: string) => void;
  onReasoning?: (delta: string) => void;
}

export interface ChatResult {
  model: string;
  text: string;
  reasoning: string;
  finishReason: string | null;
  usage: Record<string, unknown> | null;
}

export interface ChatTarget {
  /** A running proxy's base URL (`http://127.0.0.1:4143/v1`); in process when absent. */
  proxyUrl?: string;
  apiKey?: string;
  /** For tests: the in-process app. */
  app?: FetchApp;
}

let inProcess: FetchApp | null = null;

async function app(target: ChatTarget): Promise<FetchApp> {
  if (target.app) return target.app;
  // StreamHub turns search the user's OneDrive and SharePoint unless Work IQ is off
  // (docs/hypotheses.md §64 F182); a shell question doesn't want that. M365_WORK_IQ=1 turns it on.
  process.env.M365_WORK_IQ ??= "0";
  return (inProcess ??= (await loadProxyLib()).createApp());
}

/** The request body the CLI sends, as `--dry-run` shows it. */
export function chatBody(req: ChatRequest): Record<string, unknown> {
  return {
    model: req.model,
    messages: req.messages,
    stream: true,
    stream_options: { include_usage: true },
    ...(req.reasoningEffort ? { reasoning_effort: req.reasoningEffort } : {}),
  };
}

export function chatUrl(target: ChatTarget): string {
  return target.proxyUrl ? `${target.proxyUrl.replace(/\/+$/, "")}/chat/completions` : "in-process://m365-proxy/v1/chat/completions";
}

export async function chatComplete(req: ChatRequest, target: ChatTarget = {}): Promise<ChatResult> {
  const body = JSON.stringify(chatBody(req));
  const headers: Record<string, string> = { "content-type": "application/json", accept: "text/event-stream", "user-agent": "m365-copilot-api" };
  if (target.apiKey) headers.authorization = `Bearer ${target.apiKey}`;
  let res: Response;
  if (target.proxyUrl) {
    try {
      res = await fetch(chatUrl(target), { method: "POST", headers, body, signal: req.signal });
    } catch (err: any) {
      if (req.signal?.aborted) throw err;
      throw new CliError("runtime", `Can't reach the proxy at ${target.proxyUrl}: ${err?.cause?.code ?? err?.message ?? err}`, { hints: ["Start it, or leave out --proxy to run in process."] });
    }
  } else {
    res = await (await app(target)).fetch(new Request("http://m365-copilot-api.local/v1/chat/completions", { method: "POST", headers, body, signal: req.signal }));
  }
  if (!res.ok) throw await responseError(res);
  return readChatStream(res, req);
}

async function responseError(res: Response): Promise<CliError> {
  const text = await res.text().catch(() => "");
  let message = `HTTP ${res.status}`;
  let code: string | undefined;
  try {
    const err = JSON.parse(text)?.error;
    if (typeof err?.message === "string") message = err.message;
    if (typeof err?.code === "string") code = err.code;
    else if (typeof err?.type === "string") code = err.type;
  } catch {
    if (text) message = `${message}: ${text.slice(0, 300)}`;
  }
  const retry = Number(res.headers.get("retry-after"));
  return httpError(res.status, message, code, Number.isFinite(retry) && retry > 0 ? retry : undefined);
}

/** An OpenAI chat-completions SSE stream: text and reasoning deltas, usage, and in-stream errors. */
export async function readChatStream(res: Response, req: Pick<ChatRequest, "model" | "onText" | "onReasoning">): Promise<ChatResult> {
  const result: ChatResult = { model: req.model, text: "", reasoning: "", finishReason: null, usage: null };
  if (!res.body) return result;
  const decoder = new TextDecoder();
  let buf = "";
  const handle = (line: string): void => {
    if (!line.startsWith("data:")) return;
    const data = line.slice(5).trim();
    if (!data || data === "[DONE]") return;
    let chunk: any;
    try { chunk = JSON.parse(data); } catch { return; }
    if (chunk?.error) {
      const retry = Number(chunk.error.retry_after);
      throw httpError(chunk.error.code === "m365_throttled" ? 429 : 502, String(chunk.error.message ?? "upstream error"), chunk.error.code ?? chunk.error.type, Number.isFinite(retry) && retry > 0 ? retry : undefined);
    }
    if (typeof chunk?.model === "string") result.model = chunk.model;
    if (chunk?.usage) result.usage = chunk.usage;
    const choice = chunk?.choices?.[0];
    const delta = choice?.delta ?? {};
    if (typeof delta.reasoning_content === "string" && delta.reasoning_content) {
      result.reasoning += delta.reasoning_content;
      req.onReasoning?.(delta.reasoning_content);
    }
    if (typeof delta.content === "string" && delta.content) {
      result.text += delta.content;
      req.onText?.(delta.content);
    }
    if (choice?.finish_reason) result.finishReason = choice.finish_reason;
  };
  for await (const chunk of res.body as unknown as AsyncIterable<Uint8Array>) {
    buf = (buf + decoder.decode(chunk, { stream: true })).replace(/\r\n/g, "\n");
    let nl: number;
    while ((nl = buf.indexOf("\n")) >= 0) {
      const line = buf.slice(0, nl);
      buf = buf.slice(nl + 1);
      handle(line);
    }
  }
  if (buf) handle(buf);
  return result;
}

export interface ImageResult {
  bytes: Buffer;
  mimeType: string;
}

/** One picture from M365's image tool (`/v1/images/generations`). */
export async function generateImage(prompt: string, options: { orientation?: string; style?: string; signal?: AbortSignal }, target: ChatTarget = {}): Promise<ImageResult> {
  const body = JSON.stringify({ prompt, response_format: "b64_json", ...(options.orientation ? { orientation: options.orientation } : {}), ...(options.style ? { style: options.style } : {}) });
  const headers: Record<string, string> = { "content-type": "application/json", "user-agent": "m365-copilot-api" };
  if (target.apiKey) headers.authorization = `Bearer ${target.apiKey}`;
  const res = target.proxyUrl
    ? await fetch(`${target.proxyUrl.replace(/\/+$/, "")}/images/generations`, { method: "POST", headers, body, signal: options.signal })
    : await (await app(target)).fetch(new Request("http://m365-copilot-api.local/v1/images/generations", { method: "POST", headers, body, signal: options.signal }));
  if (!res.ok) throw await responseError(res);
  const json = (await res.json()) as { data?: { b64_json?: string }[] };
  const b64 = json.data?.[0]?.b64_json;
  if (!b64) throw new CliError("api", "M365 answered without an image");
  const bytes = Buffer.from(b64, "base64");
  return { bytes, mimeType: sniffImage(bytes) };
}

export function sniffImage(bytes: Uint8Array): string {
  if (bytes[0] === 0x89 && bytes[1] === 0x50) return "image/png";
  if (bytes[0] === 0xff && bytes[1] === 0xd8) return "image/jpeg";
  if (bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[8] === 0x57) return "image/webp";
  if (bytes[0] === 0x47 && bytes[1] === 0x49) return "image/gif";
  return "application/octet-stream";
}
