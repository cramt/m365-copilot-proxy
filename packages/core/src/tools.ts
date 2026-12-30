import { envFlag } from "./env-flags.js";
import { createLogger } from "./log.js";
import {
  buildSpecMap,
  currentFramingVariant,
  deriveFencedSpec,
  fencedCallNames,
  fencedExampleSpans,
  findFirstToolFence,
  indexFencedToolCalls,
  offsetInWritten,
  unreadableToolFence,
  unreadableToolFenceAt,
  formatFencedToolDefinitions,
  parseFencedToolCalls,
  renderFencedCall,
  resolveSpec,
  textAfterFirstToolFence,
  textAheadOfFirstToolFence,
  textAroundToolCalls,
  transcriptStyleForVariant,
  unwrapCodeModeShellScript,
  unwrapToolTextBlocks,
  withToolTextOpenersAlone,
  type FencedToolSpec,
  type LeftOutBlock,
} from "./fenced.js";

export type { LeftOutBlock };

const log = createLogger("tools");

// Tool calls use the **fenced** Markdown format exclusively (see fenced.ts and
// docs/hypotheses.md §9). The old `{"tool":...,"arguments":{}}` JSON format was
// removed — it produced 0/5 on real agentic tasks; fenced + shell-routing produces
// genuine multi-turn loops. We still *parse* a stray JSON tool call as a tolerance
// fallback (M365 occasionally emits one), but we never instruct the model to use it.

// --- Types (standalone, no zod dependency) ---

export interface ToolFunction {
  name: string;
  description?: string;
  parameters?: {
    properties?: Record<string, { type?: string; [k: string]: unknown }>;
    required?: string[];
    [k: string]: unknown;
  };
}

export interface ToolDef {
  type?: string;
  function: ToolFunction;
}

export interface Message {
  role: string;
  content?: string | Array<{ type: string; text?: string; image_url?: { url: string }; file?: { filename?: string; file_data?: string } }> | null;
  tool_calls?: Array<{
    id: string;
    function: { name: string; arguments: string };
  }>;
  tool_call_id?: string;
  name?: string;
}

export type ToolChoice =
  | "auto"
  | "none"
  | "required"
  | { type: "function"; function: { name: string } }
  | undefined;

// --- Tool call format ---

// Fenced Markdown is the format we instruct and primarily parse (see fenced.ts).
// The two regexes below are tolerance-only FALLBACKS: M365 occasionally ignores the
// fenced contract and emits a stray `{"tool":...,"arguments":{...}}` object, or wraps
// it in a legacy ```tool_call fence. We parse those if they show up but never teach
// the model to produce them — the JSON format scored 0/5 and was removed (§9).
const TOOL_CALL_REGEX = /\{\s*"tool"\s*:\s*"[^"]+"\s*,\s*"arguments"\s*:\s*\{[\s\S]*?\}\s*\}/g;
const FENCED_TOOL_CALL_REGEX = /```tool_call\s*\n(\{[\s\S]*?\})\s*\n\s*```/g;

// M365 invents bookkeeping objects ({"confidence": 0.5}) and wraps its answer in
// {"final": "..."} — neither is a real tool call. Strip confidence everywhere;
// drop final when it rides alongside tool calls (it's usually a premature
// success claim), and unwrap it when it stands alone as the response.
const CONFIDENCE_REGEX = /\{\s*"confidence"\s*:\s*-?[0-9.]+\s*\}/g;
const FINAL_OBJECT_REGEX = /\{\s*"final"\s*:\s*"(?:[^"\\]|\\.)*"\s*\}/g;

/** Strip invented confidence/final objects from a no-tool-call response and
 *  unwrap a lone {"final": "..."} answer into bare text. Returns null if empty. */
function cleanLooseText(text: string): string | null {
  let out = text;
  for (const m of out.match(FINAL_OBJECT_REGEX) ?? []) {
    try {
      const value = JSON.parse(m).final;
      if (typeof value === "string") out = out.replace(m, value);
    } catch {
      // leave the literal text in place if it isn't valid JSON
    }
  }
  out = out.replace(CONFIDENCE_REGEX, "").trim();
  return out.length ? out : null;
}

// --- Formatting ---

export function formatToolDefinitions(tools: ToolDef[], variantOverride?: string): string {
  return formatFencedToolDefinitions(tools, variantOverride);
}

export function formatToolChoiceInstruction(toolChoice: ToolChoice): string {
  if (!toolChoice || toolChoice === "auto") return "";
  if (toolChoice === "none") return "\nDo NOT call tools. Text only.";
  if (toolChoice === "required") return "\nYou MUST call at least one tool.";
  if (typeof toolChoice === "object" && toolChoice.function) {
    return `\nYou MUST call "${toolChoice.function.name}".`;
  }
  return "";
}

export function getMessageContent(msg: Message): string {
  if (msg.content === null || msg.content === undefined) return "";
  if (typeof msg.content === "string") return msg.content;
  return msg.content.map((p) => p.text || "").join("");
}

/** The argument that identifies a tool call, and what to call it in the result's
 *  label: a shell command is a `command`, a file a `path`. Labelling a file edit
 *  `command="todo.mjs"`, or re-quoting a command (`"$f"` shown as `'$f'`, a
 *  different shell command), reads to the model as a mislabelled result — GPT-5.6's
 *  chain of thought said so twice in one long-session test ("the tool is responding
 *  with an unexpected label"). */
function toolCallSummary(rawArgs: string): { key: string; value: string } | null {
  let args: Record<string, unknown> = {};
  try {
    args = typeof rawArgs === "string" ? JSON.parse(rawArgs || "{}") : (rawArgs ?? {});
  } catch {
    return null;
  }
  const named: Array<[string, unknown]> = [
    ["command", args.command], ["command", args.cmd], ["command", args.script],
    ["path", args.path], ["path", args.file_path], ["path", args.filePath],
    ["path", args.file], ["path", args.filename], ["query", args.query],
  ];
  const hit = named.find(([, v]) => typeof v === "string") ??
    (() => { const v = Object.values(args).find((x) => typeof x === "string"); return v === undefined ? undefined : ["input", v] as [string, unknown]; })();
  if (!hit) return null;
  const unwrapped = unwrapCodeModeShellScript(hit[1] as string);
  // A long value is cut, and says so: cut silently, the label reads as the call
  // itself cut short. GPT-5.6 took `command="… margin: 22m"` for its command
  // truncated there, and gave up ("I can't generate files in the current
  // session", §55 F155).
  const flat = (unwrapped ?? (hit[1] as string)).replace(/\s+/g, " ").trim();
  const value = flat.length > 100 ? `${flat.slice(0, 100)}…` : flat;
  return { key: unwrapped !== null ? "command" : hit[0], value };
}

/** Format an attribute without rewriting quotes or escaping backslashes (`C:\…`, `\n`). */
function formatAttr(key: string, value: string): string {
  if (!value.includes('"')) return `${key}="${value}"`;
  if (!value.includes("'")) return `${key}='${value}'`;
  return `${key}="${value.replace(/"/g, "&quot;")}"`;
}

/** One tool result as the model is meant to read it: named for the call that
 *  produced it, with that call's command. Without this the result is labelled
 *  "unknown" and the model misreads it — observed: it ran `ls`, saw `README.md`,
 *  and concluded the *file* was empty (docs §9 F15-adjacent). Shared by the
 *  first turn (formatMessages) and every follow-up turn (the handler's delta
 *  path), which kept the old `name="unknown"` label — and a pi session is
 *  delta turns from turn 2 on, so nearly every result went out unattributed. */
export function formatToolResponse(m: Message, history: Message[]): string {
  let meta: { name: string; summary: { key: string; value: string } | null } | undefined;
  if (m.tool_call_id) {
    for (const a of history) {
      const tc = a.role === "assistant" ? a.tool_calls?.find((c) => c.id === m.tool_call_id) : undefined;
      if (tc) {
        meta = { name: tc.function.name, summary: toolCallSummary(tc.function.arguments) };
        break;
      }
    }
  }
  const name = m.name || meta?.name || "tool";
  // Show the command/args that produced this output so the model reads it in
  // context (a directory listing vs file contents vs a command's stdout).
  const argAttr = meta?.summary ? ` ${formatAttr(meta.summary.key, meta.summary.value)}` : "";
  return `<tool_response tool="${name}"${argAttr}>\n${getMessageContent(m)}\n</tool_response>`;
}

const REPLY_TOOL = "reply";

/** Whether a tool name is `reply` in any letter case. A fence's info word
 *  resolves to a tool ignoring case (fenced.ts, resolveSpec), so a request's
 *  own `Reply` tool takes a ```reply block. A direct caller's tool list can hold
 *  a tool without a string name (the proxy's request schema rejects one): that
 *  tool is not named `reply`. */
const namesReply = (name: unknown): boolean => typeof name === "string" && name.toLowerCase() === REPLY_TOOL;

/**
 * Inject a synthetic `reply(text)` tool that the model calls instead of
 * answering in prose. Wired by the handler (which converts `reply` back to a
 * plain assistant message), so it's invisible to the client. Off by default —
 * set `M365_INJECT_REPLY_TOOL=1` to enable.
 *
 * Why it was added (June 9 2026, with the JSON tool format): M365 mostly
 * disobeyed "only emit JSON" when the right answer was text, and with a
 * `reply()` call for text every turn came back as a tool call (5 of 5,
 * hypotheses §1.1). With the fenced format a prose answer ends the turn as
 * text with the tool or without it, and how often a model writes the block
 * differs by model (§69 F191; H69a asks whether the tool is still wanted).
 *
 * Tradeoff: adds 1 tool to the prompt, which nudges the Disengaged-filter
 * threshold a tiny bit. Safe with lean toolsets (<= ~10 tools).
 */
function maybeInjectReplyTool(tools: ToolDef[]): ToolDef[] {
  const enabled = envFlag("M365_INJECT_REPLY_TOOL") || currentFramingVariant() === "reply_tool";
  if (!enabled) return tools;
  if (tools.some((t) => namesReply(t.function.name))) return tools;
  const replyTool: ToolDef = {
    type: "function",
    function: {
      name: REPLY_TOOL,
      description:
        "Send a plain-text answer to the user. Use this whenever you would otherwise reply in prose.",
      parameters: {
        type: "object",
        properties: { text: { type: "string", description: "The text to send" } },
        required: ["text"],
      },
    },
  };
  return [replyTool, ...tools];
}

/**
 * The tool list that the prompt shows: the request's own, with the synthetic
 * `reply` tool added when that option is on. The handler builds it once per
 * request, for the prompt and to know that the model was shown the tool: only
 * then is a ```reply block the model's text (unwrapReplyBlocks). Calls are
 * still read with the request's own list, in the reply without its ```reply
 * blocks that closed (replyToolAnswer says why). A request with no tools, or an
 * empty list, gets none added: the handler doesn't parse that request's reply.
 */
export function effectiveToolDefinitions(tools?: ToolDef[]): ToolDef[] | undefined {
  return tools && tools.length > 0 ? maybeInjectReplyTool(tools) : tools;
}

/** Whether the name `reply` is the proxy's own for this request: the synthetic
 *  tool, or its JSON form, which a model can write without being shown the
 *  tool. A request that has a tool of that name, in any letter case, owns the
 *  name: a call to it is a call like any other, and goes to the client. */
function replyIsSynthetic(tools?: ToolDef[]): boolean {
  return !(tools ?? []).some((t) => namesReply(t.function.name));
}

/** Whether a parsed call is the proxy's own `reply` and not a call for the
 *  client. `tools` is the request's own list. */
export function isSyntheticReply(call: ParsedToolCall, tools?: ToolDef[]): boolean {
  return call.function.name === REPLY_TOOL && replyIsSynthetic(tools);
}

/** The most ```reply opening lines that a text is read with as blocks of the
 *  model's text. A text with more of them is read as it is written, as it is
 *  for a request without the synthetic tool. The fence scanner reads a block
 *  that never closed to the end of the text before it takes a closer glued to
 *  a line ("…the answer.```") for the block's end, and then reads the rest
 *  again (fenced.ts, scanFences). The text that the calls are read in holds
 *  each ```reply block that never closed, so a reply that repeats such a block
 *  takes one scan for each: without this limit the handler takes 2.9 s for
 *  2,000 repeats of a four-line unit (50,000 characters), and with it 8 ms.
 *  With 64 blocks a reply of 150,000 characters takes it 52 ms at most. No
 *  live reply on record holds more than one opening line (hypotheses §69
 *  F191). */
const MAX_REPLY_BLOCKS = 64;
const REPLY_OPENER = /(?:`{3,}|~{3,})[ \t]*reply\b/gi;

/** Whether the ```reply blocks of `text` are read as the model's text: when the
 *  prompt showed the synthetic tool (`shown`), the request has no tool of that
 *  name (`tools`, its own list), and `text` holds no more than
 *  MAX_REPLY_BLOCKS opening lines. */
function readsReplyBlocks(text: string, tools: ToolDef[] | undefined, shown: ToolDef[] | undefined): boolean {
  if (!replyIsSynthetic(tools) || !shown?.some((t) => t.function.name === REPLY_TOOL)) return false;
  return (text.match(REPLY_OPENER)?.length ?? 0) <= MAX_REPLY_BLOCKS;
}

/** `text` with its ```reply blocks read as the model's text (fenced.ts,
 *  unwrapToolTextBlocks): replaced by that text (`keep`), or left out. Only
 *  when the synthetic tool is in `shown`, the list that the prompt showed, and
 *  `text` holds no more than MAX_REPLY_BLOCKS of them; otherwise `text` as it
 *  is. `tools` is the request's own list. */
function readReplyBlocks(
  text: string,
  tools: ToolDef[] | undefined,
  shown: ToolDef[] | undefined,
  keep: boolean,
  leftOut?: LeftOutBlock[],
  lineOf?: number[],
  opened?: number[],
): string {
  if (!readsReplyBlocks(text, tools, shown)) return text;
  return unwrapToolTextBlocks(text, buildSpecMap(shown!), REPLY_TOOL, keep, leftOut, lineOf, opened);
}

/** `text` with each ```reply block replaced by the text it holds, when the
 *  prompt showed the synthetic tool (`shown`) and `text` holds no more than
 *  MAX_REPLY_BLOCKS opening lines; otherwise `text` as it is. `tools` is the
 *  request's own list. */
export function unwrapReplyBlocks(
  text: string,
  tools?: ToolDef[],
  shown: ToolDef[] | undefined = effectiveToolDefinitions(tools),
): string {
  return readReplyBlocks(text, tools, shown, true);
}

/** `text` without its ```reply blocks that closed, and the text they hold, under
 *  the same condition: the part of a reply in which a tool block can be a call.
 *  The parser reads the calls in this text. A tool block inside a ```reply
 *  block that closed is an example in the model's answer: it is not a call, and
 *  one that can't be read is not a call to ask for again. Read with the block
 *  in place, the fence scanner ends it at the bare fence that opens a sample
 *  inside it, and the tool block in that sample is a call (hypotheses §69
 *  F193). A block that never closed stays as it was written: where it ends is
 *  unknown, and the scanner reads a tool block inside it as nested. Only the
 *  blocks between bare fences that it holds are left out: its samples.
 *
 *  `leftOut`, when given, is filled with the blocks that closed and the offset
 *  in the result where each was. parseToolCalls has a parameter for that list:
 *  a call that the model writes again as a correction replaces the first copy
 *  when the text between the two says so, and with this tool that text is in a
 *  ```reply block.
 *
 *  `lineOf`, when given, is filled with one number for each line of the result:
 *  the line of `text` that it came from. It stays empty when the prompt didn't
 *  show the tool, and the result is then `text` itself. textAfterFirstToolCall
 *  finds with it where a call of the result ends in `text`.
 *
 *  `opened`, when given, is filled with the line of the result at which each
 *  block that never closed opens. The scanner can end such a block at a place
 *  that the count did not take for its end, and the handler passes on a call
 *  from those lines only where the reading without the reply tool has the same
 *  call (proxy-lib parseReply, hypotheses §69 F194). */
export function withoutReplyBlocks(
  text: string,
  tools?: ToolDef[],
  shown: ToolDef[] | undefined = effectiveToolDefinitions(tools),
  leftOut?: LeftOutBlock[],
  lineOf?: number[],
  opened?: number[],
): string {
  return readReplyBlocks(text, tools, shown, false, leftOut, lineOf, opened);
}

/** `text` with the words that follow `reply` on a ```reply block's opening line
 *  moved to a line of their own, under the same condition; otherwise `text` as
 *  it is. The fence scanner reads such an opening line as prose, and the
 *  block's closing fence as the opening of a block that holds the call after
 *  it, so the reading without the reply tool has no call for that reply
 *  (readWithoutReplyTool). Read from this text it has the call that the same
 *  reply without those words gives it. The handler asks that reading whether a
 *  call of its own is the reply's first tool block before it passes the call on
 *  (proxy-lib parseReply, hypotheses §69 F194). */
export function withReplyOpenersAlone(
  text: string,
  tools?: ToolDef[],
  shown: ToolDef[] | undefined = effectiveToolDefinitions(tools),
): string {
  if (!readsReplyBlocks(text, tools, shown)) return text;
  return withToolTextOpenersAlone(text, buildSpecMap(shown!), REPLY_TOOL);
}

/** The text that one `reply` call carries, or null. */
function replyCallText(call: ParsedToolCall): string | null {
  try {
    const args = JSON.parse(call.function.arguments);
    const value = args.text || args.message || args.content;
    return typeof value === "string" ? value : null;
  } catch {
    return null;
  }
}

/**
 * The answer that a reply holds when it calls no tool of the request's and is
 * written with the proxy's own `reply`, or null: a reply with a real call, a
 * reply without the tool, or a request that has its own `reply` tool.
 *
 * `parsed` is the reply without its ```reply blocks that closed
 * (withoutReplyBlocks), parsed with the request's own list, as without the
 * option. A ```reply block is not a call there, and the parser reads the calls
 * beside it as it reads them beside any text. Parsed with the list that the
 * prompt shows, the block counts as a call, and what the parser does only
 * when it has found no call, or between two calls, doesn't work beside one:
 * a call ending in native markup and no closing fence, the JSON and
 * ```tool_call forms, a restated call, and the document guard's count
 * (hypotheses §69 F193).
 *
 * Such a reply is the model's answer in text. The caller treats it as a reply
 * without a call, so that every check on such a reply reads the answer: the
 * re-ask for an unreadable call, the forcing retry, the remote-artifact check.
 * The answer is the reply with its ```reply blocks replaced by their text
 * (unwrapReplyBlocks), so text beside a block, a second block, and a code block
 * inside one are all kept, and a block that never closed is the answer too.
 * The JSON form ({"tool":"reply","arguments":{"text":…}}), which the parser
 * does read as a call, gives the text of its calls.
 */
export function replyToolAnswer(
  text: string,
  parsed: ParseResult,
  tools?: ToolDef[],
  shown: ToolDef[] | undefined = effectiveToolDefinitions(tools),
): string | null {
  if (!replyIsSynthetic(tools)) return null;
  if (parsed.toolCalls.some((c) => c.function.name !== REPLY_TOOL)) return null;
  const unwrapped = unwrapReplyBlocks(text, tools, shown);
  if (unwrapped !== text && unwrapped.trim()) return unwrapped.trim();
  if (!parsed.hasToolCalls) return null;
  const texts = parsed.toolCalls.map(replyCallText).filter((t): t is string => t !== null);
  // JSON calls without text: the reply as it is, and never a `reply` call for
  // the client, which has no such tool.
  return texts.length > 0 ? texts.join("\n\n") : text.trim() || null;
}

/**
 * Render a request as one prompt. `history` is the whole conversation when
 * `messages` is a slice of it (a history sent in parts): a tool result is named
 * for the call that produced it, which can sit outside the slice.
 */
export function formatMessages(
  messages: Message[],
  tools?: ToolDef[],
  toolChoice?: ToolChoice,
  conversationId?: string,
  framingVariant?: string,
  history: Message[] = messages,
): string {
  const parts: string[] = [];

  if (conversationId) {
    parts.push(`<conversation_id>${conversationId}</conversation_id>`);
  }

  const effectiveTools = effectiveToolDefinitions(tools);
  const specMap = effectiveTools ? buildSpecMap(effectiveTools) : null;
  // The wrapper tags follow the framing variant: most keep the historical
  // `<system>` tags, but Claude Sonnet reads a `<system>` block inside a user
  // turn as a forged system prompt, so some variants label text by its real
  // source.
  const style = transcriptStyleForVariant(framingVariant ?? currentFramingVariant());
  if (effectiveTools && effectiveTools.length > 0 && toolChoice !== "none") {
    const framing = `${formatToolDefinitions(effectiveTools, framingVariant)}${formatToolChoiceInstruction(toolChoice)}`;
    parts.push(style.framingTag ? `<${style.framingTag}>\n${framing}\n</${style.framingTag}>` : framing);
  }

  for (const m of messages) {
    if (m.role === "assistant" && m.tool_calls && m.tool_calls.length > 0) {
      const calls = m.tool_calls.map((tc) => {
        const rawArgs = tc.function.arguments;
        let argsObj: Record<string, unknown> = {};
        try {
          argsObj = typeof rawArgs === "string" ? JSON.parse(rawArgs || "{}") : (rawArgs ?? {});
        } catch {
          // fall through with empty args; better than crashing the transcript
        }
        // Prefer the request's tool schema; otherwise synthesize one from the
        // recorded argument keys so a tool no longer in scope still renders.
        const spec = specMap?.get(tc.function.name) ?? deriveFencedSpec({
          type: "function",
          function: {
            name: tc.function.name,
            parameters: {
              properties: Object.fromEntries(
                Object.keys(argsObj).map((k) => [k, { type: "string" }]),
              ),
            },
          },
        });
        return renderFencedCall(spec, argsObj);
      }).join("\n");
      const content = getMessageContent(m);
      parts.push(`<assistant>${content ? "\n" + content : ""}\n${calls}\n</assistant>`);
    } else if (m.role === "tool") {
      parts.push(formatToolResponse(m, history));
    } else if (m.role === "system") {
      parts.push(`<${style.systemTag}>\n${getMessageContent(m)}\n</${style.systemTag}>`);
    } else {
      parts.push(`<${m.role}>\n${getMessageContent(m)}\n</${m.role}>`);
    }
  }

  return parts.join("\n\n");
}

// --- Parsing ---

export interface ParsedToolCall {
  id: string;
  type: "function";
  function: { name: string; arguments: string };
}

export interface ParseResult {
  hasToolCalls: boolean;
  toolCalls: ParsedToolCall[];
  textContent: string | null;
}

// Patterns of M365's stochastic turn-1 "give-up" confabulation: it claims it can't
// see/run anything and asks the user to paste files, WITHOUT ever calling a tool —
// even though the environment is real. Used to trigger a forcing retry (handler).
const CONFABULATION_PATTERNS: RegExp[] = [
  /return(?:ing|s|ed)?\s+no\s+(?:output|results?|content)/i,
  /no\s+(?:output|results?|content|data)\s+(?:was\s+|were\s+)?(?:return|provid|present)/i, // "no content was returned"
  // The `to` is optional — matches both "unable TO access" and "can't access" (the
  // old `to?` made the *t* mandatory, so "can't inspect"/"can't access" slipped
  // through). `execute`/`retrieve`/`fetch` added: the give-up reflex phrases them
  // ("unable to execute or retrieve any output") and they were absent from the list.
  /(?:unable|not able|can.?t|cannot)\s+(?:to\s+)?(?:access|inspect|list|read|run|execute|retrieve|fetch|locate|see|open)/i,
  /don.?t\s+have\s+access/i,
  /no\s+(?:longer\s+have|access\s+to)/i,   // "no access to" + "no longer have access/the tools"
  /lost\s+(?:access|my\s+access|the\s+ability)/i,
  // Mid-conversation give-up (F12.11, magic model): after a real tool call it claims
  // it "no longer has the tools" and asks to move to another session, e.g. "restart the
  // task in a coding-enabled session". A genuine completion never asks to start over.
  /(?:restart|start\s+over|begin\s+again|re-?run)\s+(?:the\s+|this\s+)?(?:task|session|conversation|work)\s+in\s+(?:a\s+)?/i,
  /(?:in|use|switch\s+to|need)\s+(?:a\s+)?(?:different|another|proper|coding-?enabled|tool-?enabled|shell-?enabled)\s+(?:session|environment|conversation|mode)/i,
  // "the live file-editing tools ... are not available to me here" (magic model, F12.11):
  // it claims its own tools are gone, then delegates the edit back to the user.
  /(?:tool|editor|shell|command|file-?editing)s?[^.\n]{0,40}\b(?:not\s+available|unavailable|aren.?t\s+available|isn.?t\s+available|are\s+not\s+accessible)/i,
  /(?:can.?t|cannot|not\s+able\s+to|unable\s+to)\s+(?:directly\s+)?(?:edit|modify|write\s+to|change|save|create|open)\s+(?:the\s+|any\s+|to\s+)?files?/i,
  // GPT-5.6 gave up on a PDF task with "I can't generate files in the current
  // session" (Windows / pi), which nothing here caught. Both of these are first
  // person, so that a finished answer saying what some program can't do ("the
  // exporter can't generate PDFs without wkhtmltopdf") doesn't read as a give-up.
  /\bI(?:\s+(?:can.?t|cannot)|(?:\s+am|.?m)\s+(?:unable|not\s+able)\s+to)\s+(?:directly\s+)?(?:generate|produce|export|create|make)\s+(?:the\s+|any\s+)?(?:files?|documents?|PDFs?)\b/i,
  /\bI(?:\s+(?:can.?t|cannot)|(?:\s+am|.?m)\s+(?:unable|not\s+able)\s+to)\b[^.\n]{0,60}\b(?:in|during)\s+(?:the|this)\s+(?:current\s+)?(?:session|chat|conversation)\b/i,
  /paste\s+(?:the\s+)?(?:contents?|files?|code|them)/i,
  /provide\s+(?:the\s+)?(?:contents?|files?)/i,
  /(?:environment|shell|tool)\s+(?:isn.?t|is not|aren.?t|are not|appears? to be)\s+(?:return|provid|respond|work|access)/i,
  // Wrong-machine tells (§12.13). These turns are not lies — the model really did
  // run something, in M365's own code-interpreter sandbox, and is reporting it
  // honestly. The user's disk was never touched, so it still needs forcing.
  // `/mnt/data` is that sandbox's cwd; `container.*` is its tool namespace. Only
  // the *prose* form lands here — a fenced ```container.exec block is salvaged by
  // the shell-alias routing in fenced.ts and never reaches this check.
  /(?:current\s+working\s+directory|working\s+directory|cwd)[\s\S]{0,120}\/mnt\/data/i,
  /(?:\bpwd\b|\bcd\b)[\s\S]{0,60}\/mnt\/data/i,
  /(?:ran|used|executed|called)[\s\S]{0,80}container\.(?:exec|open_image|download)/i,
  /container\.(?:exec|open_image|download)[\s\S]{0,120}(?:returned|output|shows?|result)/i,
  /no\s+files?\s+(?:in|found|present|visible)/i,
  /(?:file|directory|folder|it)\s+(?:appears?|seems?|looks?)\s+(?:to\s+be\s+)?empty/i, // "the file appears to be empty"
  /nothing\s+to\s+(?:simplify|fix|do|change|show|read)/i,                               // "nothing to simplify"
  /(?:tool|command|it)\s+returned\s+(?:no|empty|nothing)/i,
  // GPT-5.6 can truthfully describe M365's remote runtime as if it were the
  // caller's environment. This wording slipped past the older can't-access
  // patterns because it says the session "does not expose" the filesystem.
  /(?:session|environment|runtime)\s+(?:does\s+not|doesn.?t|cannot)\s+(?:expose|mount|provide)\s+(?:the\s+)?(?:local\s+)?(?:repository\s+)?filesystem/i,
  /(?:my|the)\s+filesystem\s+(?:only\s+)?(?:contained|contains|has)[\s\S]{0,80}\/mnt\/data/i,
  // GPT-5.6's English give-ups, measured on Windows / pi (it answers a Turkish
  // prompt in English now and then, give-ups included): "because no execution
  // tool is enabled in this turn", "file tools aren't enabled in this chat", "I
  // wasn't able to complete and verify the code change in this run". The last
  // is scoped to the whole task or run: "I couldn't complete the integration
  // tests because they need Docker" is an honest partial report, not a give-up.
  /\bno\s+(?:[\w-]+\s+){0,4}tools?\s+(?:is|are)\s+(?:currently\s+)?enabled\b/i,
  /\btools?\s+(?:aren.?t|isn.?t|are\s+not|is\s+not)\s+(?:currently\s+)?enabled\s+(?:in\s+this|for\s+this|here|(?:to|for)\s+me)/i,
  /\bI\s+(?:wasn.?t\s+able\s+to|was\s+not\s+able\s+to|was\s+unable\s+to|couldn.?t|could\s+not)\s+(?:complete|finish)\b[^.\n]{0,80}\b(?:in\s+this\s+(?:run|session|turn|chat|conversation|environment)|(?:the|this|your)\s+(?:task|request))/i,
  // Turkish. The model answers in the user's language, so every pattern above was
  // blind to a Turkish-speaking user's give-ups: "Bu oturumda ... dosya yazma aracı
  // etkin değil", "dosya oluşturma özelliğim devre dışı ... kaydedemiyorum" both
  // went straight to the user with no forcing retry (measured, Windows/pi/GPT-5.6).
  // Kept FIRST-PERSON or session-scoped on purpose: this repo's own docs say things
  // like "retry devre dışı bırakılır" and "oturum yönetimi", and a project summary
  // in Turkish must not read as a give-up. Verb forms are 1sg only (-amıyorum,
  // -amam, -amadım), so third-person "okuyamıyorsa"/"çalıştıramaz" don't match.
  // Spans allow a dot not followed by whitespace — `ozet.md` is a filename, not a
  // sentence end — and avoid \w, which is ASCII-only and stops at ı/ş/ğ.
  /bu\s+oturumda(?:[^.\n]|\.(?=\S)){0,80}(?:devre\s*dışı|etkin\s+değil|kullanılamıyor|mevcut\s+değil|erişilebilir\s+değil)/i,
  /(?:özelliğim|yeteneğim|aracım|araçlarım|erişimim|yetkim|iznim)(?:[^.\n]|\.(?=\S)){0,30}(?:devre\s*dışı|etkin\s+değil|yok|bulunmuyor|kullanılamıyor)/i,
  /(?:oluştur|üret|hazırla|dönüştür|tamamla|kur|güncelle|kayded|eriş|çalıştır|oku|yaz|düzenle|incele|listele|aç|ed)y?[ae]m(?:ıyorum|iyorum|am|em|adım|edim|adığım|ediğim)/i,
  /araç\s+çağrısı\s+yapama/i,
  /(?:dosya|araç)\s+erişimi\s+(?:olan|etkin)(?:[^.\n]|\.(?=\S)){0,40}oturum/i,                      // "dosya erişimi etkin bir kodlama oturumunda yeniden çalıştırın"
  /kopyala(?:[^.\n]|\.(?=\S)){0,80}kayde[dt]/i,                                                   // "kopyalayıp ozet.md olarak kaydedebilirsin" — hands the write back (kaydet → kayded- before a vowel) (kaydet/kayded-: consonant softening)
  // Passive "could not be completed/created", as a whole sentence about the task:
  // "PDF oluşturma işlemi tamamlanamadı." after one missing library (Oct 5,
  // baseline, no file). The lookahead keeps suffixed forms out: "tamamlanamadıysa"
  // (if it couldn't) and "oluşturulamadığında" (when it can't) describe code.
  /(?:tamamlan|oluşturul|dönüştürül|kaydedil|üretil)[ae]m[ae]d[ıi](?![a-zçğıöşü])/i,
  // Asking the user to hand over what is already on disk: "data.csv dosyasının
  // içeriğine erişmem gerekiyor. Dosyayı buraya yüklediğinizde…" (Oct 5, after
  // reading one skill, with 308 listed). "erişmem" is first person; "erişmesi
  // gerekir" (third person) describes code and stays out.
  /erişmem\s+gerek/i,
  /(?:buraya|sohbete)\s+(?:yükle|yapıştır)/i,
];

// M365 sometimes creates a real patch in its Teams-hosted remote artifact
// store instead of calling the harness's local edit/write/bash tools. The link
// is valid in M365 but the referenced file is not present in the caller's
// working directory, so a later `git apply <basename>` inevitably fails.
// Every pattern must be ANCHORED to something only M365's remote runtime emits:
// a Teams artifact URL, a `sandbox:/mnt/data` path, or a citation marker. Talking
// about a "patch" or "diff" is normal for a coding agent, so an unanchored verb +
// noun pattern (e.g. /generated .{0,100} patch/) fires on "I generated a patch for
// review" and — because this detector fails closed below — turns an ordinary answer
// into a 502. Anchors are what separate a remote artifact from a local one.
const REMOTE_ARTIFACT_COMPLETION_PATTERNS: RegExp[] = [
  /sandbox:\/mnt\/data\/[^\s)\]]+/i,
  /https?:\/\/[^\s)\]]*asyncgw\.teams\.microsoft\.com\/[^\s)\]]+\.(?:patch|diff)(?:[?#][^\s)\]]*)?/i,
  // The remote artifact may be the whole updated source file rather than a
  // patch. Require a mutation claim near the Teams "views/original" URL so a
  // normal shared link is not mistaken for a failed local edit.
  /\b(?:updated|modified|replaced|rewrote|saved|applied|prepared|created)\b[\s\S]{0,600}https?:\/\/[^\s)\]]*asyncgw\.teams\.microsoft\.com\/[^\s)\]]*\/views\/original\//i,
  /https?:\/\/[^\s)\]]*asyncgw\.teams\.microsoft\.com\/[^\s)\]]*\/views\/original\/[\s\S]{0,600}\b(?:updated|modified|replaced|rewrote|saved|applied|prepared|created)\b/i,
  // Live GPT-5.6 variant: "Updated [plan.md](<turn1file1 citation>) locally".
  // The private-use citation resolves to an M365 artifact, not the harness disk.
  /\b(?:updated|modified|replaced|rewrote|saved|applied)\b[\s\S]{0,180}\uE200cite\uE202turn\d+file\d+\uE201/i,
  /\uE200cite\uE202turn\d+file\d+\uE201[\s\S]{0,180}\b(?:updated|modified|replaced|rewrote|saved|applied)\b/i,
];

/**
 * Heuristic: does this no-tool-call response look like M365 confabulating an
 * inability to act (rather than a genuine final answer)? The handler uses this to
 * decide whether to force one more turn. Conservative — needs an explicit
 * can't-access / paste-the-files phrasing, which a real completion won't contain.
 */
// Past-tense claims of having performed a file mutation. Paired with a "no tool
// call ran at all this conversation" check, this catches hallucinated completion:
// the model says "I've replaced the README" without ever calling write/bash.
const HALLUCINATED_COMPLETION_PATTERNS: RegExp[] = [
  /\b(?:requested\s+)?(?:local\s+)?(?:edit|update|change|modification)\s+(?:is|was)\s+(?:now\s+)?complete\b/i,
  /\bI(?:'ve|\s+have|\s+just|\s+now)?\s+(?:created|wrote|written|replaced|updated|saved|applied|added|overwrote|modified|generated|implemented|rewrote)\b/i,
  /\b(?:the\s+)?(?:file|readme|script|config|change|version|content)\s+(?:has|have|is|was|were)\s+(?:been\s+)?(?:created|replaced|updated|saved|written|applied|added|modified|overwritten)\b/i,
  /\bhere'?s\s+(?:the\s+)?(?:updated|new|simplified|replaced|final)\s+(?:file|readme|version|content)\b/i,
  // Fakeable create-from-scratch hallucination (docs/hypotheses.md §8.12 / §9
  // remaining gap): the model narrates having MADE and RUN a file with no tool
  // call — e.g. "Created fizzbuzz.py and executed it with python3." The patterns
  // above all need a leading "I" or a file/readme/script noun, so a bare
  // "Created <name>.py" + "executed it" slips through. Catch both shapes:
  //  (a) a bare past-tense create/write verb followed by a filename token
  //      (≥2 chars before the dot, so abbreviations like "e.g."/"i.e." don't match);
  //  (b) an execution claim ("executed it with python3", "ran the script").
  /\b(?:created|wrote|written|generated|saved|added|produced|implemented|overwrote)\b[^.\n]{0,60}\b[\w-]{2,}\.[a-z]{1,4}\b/i,
  /\b(?:executed|ran|invoked|launched|compiled)\b[^.\n]{0,40}\b(?:it|them|this|the\s+(?:script|program|file|code|command|tests?)|python3?|node|\S{2,}\.[a-z]{1,4})\b/i,
];

/**
 * Does this no-tool-call response CLAIM a file mutation it may not have performed?
 * The handler only acts on this when NO tool call ran in the whole conversation —
 * a model that actually did the work called at least one tool — so it's a low
 * false-positive signal for the "I've replaced the README" hallucination.
 */
export function looksLikeHallucinatedCompletion(text: string | null): boolean {
  if (!text) return false;
  const t = text.trim();
  if (t.length < 8) return false;
  return HALLUCINATED_COMPLETION_PATTERNS.some((re) => re.test(t));
}

/**
 * Did M365 substitute a remote Teams-hosted patch for a local filesystem edit?
 * Unlike the general hallucinated-completion detector this must fire even after
 * earlier tool calls: reading a file locally does not make a remote patch local.
 */
export function looksLikeRemoteArtifactCompletion(text: string | null): boolean {
  if (!text) return false;
  const t = text.trim();
  if (t.length < 12) return false;
  return REMOTE_ARTIFACT_COMPLETION_PATTERNS.some((re) => re.test(t));
}

export function looksLikeConfabulation(text: string | null): boolean {
  if (!text) return false;
  const t = text.trim();
  if (t.length < 12) return false;
  return CONFABULATION_PATTERNS.some((re) => re.test(t));
}

// A tool result the MODEL wrote. The proxy is the only thing that sends
// <tool_response> blocks, so one in the model's own output is invented.
const SELF_WRITTEN_RESULT = /<tool_(?:response|result)\b/gi;
const ANY_FENCE = /```[A-Za-z0-9_.-]+[ \t]*\r?\n[\s\S]*?```/;

/**
 * Treat a self-written `<tool_response>` as a STOP SEQUENCE.
 *
 * Real tool-calling APIs stop generating at the call. M365's chat models don't:
 * Claude Sonnet 4.6 routinely writes its fence and then carries on, inventing
 * the `<tool_response>` it expects and acting on that fiction — 38 of 80 turns
 * in the Sep 28 bench dumps (the same tone on the paid scenario: 0 of 154).
 * With 3-4 fences the tail makes the turn look like a prose document, so the
 * document guard returned it as text and the one REAL action at the head was
 * thrown away: at least 7 of the 13 turns that run lost to the guard carried an
 * invented result (#31).
 *
 * Everything from the invented tag onward is fabricated, so cut there and keep
 * the head — but only when the head holds a real call to one of `tools` (any
 * fence, if no tools are given): a tag after prose or a ```python illustration
 * is not a model predicting ITS OWN call's result. Nor is a tag inside a
 * ```reply block of the synthetic tool, after an example in that block: the
 * tag and the call ahead of it are looked for as the handler reads a reply, in
 * the text without its ```reply blocks (withoutReplyBlocks; `shown` is the tool
 * list that the prompt showed).
 *
 * That text is taken from the whole of `text`, and not from the head alone.
 * Where a ```reply block ends is counted over its bare fences
 * (unwrapToolTextBlocks), and the head ahead of a tag that an answer quotes in
 * a sample holds one bare fence of the block, the one that opens the sample:
 * counted in the head alone, the block ends there, the example in the sample
 * stands outside it as a call, and the answer is cut at the tag with that
 * example passed on (hypotheses §69 F193). In the whole reply the tag is inside
 * the block, or inside a sample of a block that never closed, and neither is
 * in the text that the calls are read in. The place is a stop sequence only
 * when the reply cut there still holds a call, since the cut reply is what the
 * handler reads next.
 */
export function truncateAtFabricatedToolResponse(text: string, tools?: ToolDef[], shown?: ToolDef[]): string {
  const i = fabricatedToolResponseAt(text, tools, shown);
  return i < 0 ? text : text.slice(0, i).trimEnd();
}

/** Resolve a JSON or legacy ```tool_call tool name the same way fenced blocks do:
 *  exact match, shell alias, or the single name matching ignoring case. Unknown or
 *  ambiguous names return undefined so quoted JSON examples stay text (#188).
 *  Lowercase `reply` stays synthetic only when the request has no `reply` tool of
 *  its own (in any letter case). */
function resolveJsonToolName(
  raw: unknown,
  specMap: Map<string, FencedToolSpec> | null,
  allowSyntheticReply: boolean,
): string | undefined {
  if (typeof raw !== "string") return undefined;
  if (!specMap) return raw;
  const resolved = resolveSpec(specMap, raw);
  if (resolved) return resolved.name;
  return raw === REPLY_TOOL && allowSyntheticReply ? REPLY_TOOL : undefined;
}

const EMPTY_JSON_FENCE_PAIR = /^[ \t]*```(?:json|tool_call)?\s*```[ \t]*\r?\n?$/;
const EMPTY_UNCLOSED_JSON_FENCE = /^[ \t]*```(?:json|tool_call)?[ \t]*\r?\n\s*$/;

/** Expand matched raw JSON spans to include enclosing ``` / ```json / ```tool_call
 *  fence wrappers that become empty once those calls are removed, leaving unrelated
 *  or non-empty fences intact. */
function expandEmptyJsonFences(text: string, matchedSpans: Array<[number, number]>): Array<[number, number]> {
  if (!text.includes("```")) return matchedSpans;
  const fences = fencedExampleSpans(text);
  if (fences.length === 0) return matchedSpans;

  const extra: Array<[number, number]> = [];
  let spanIdx = 0;
  for (const fence of fences) {
    while (spanIdx < matchedSpans.length && matchedSpans[spanIdx][1] <= fence.start) spanIdx++;
    const inside: Array<[number, number]> = [];
    let j = spanIdx;
    while (j < matchedSpans.length && matchedSpans[j][0] < fence.end) {
      if (matchedSpans[j][0] >= fence.start && matchedSpans[j][1] <= fence.end) {
        inside.push(matchedSpans[j]);
      }
      j++;
    }
    if (inside.length === 0) continue;

    let leftover = "";
    let cursor = fence.start;
    for (const [s, e] of inside) {
      leftover += text.slice(cursor, s);
      cursor = e;
    }
    leftover += text.slice(cursor, fence.end);

    if (EMPTY_JSON_FENCE_PAIR.test(leftover) || EMPTY_UNCLOSED_JSON_FENCE.test(leftover)) {
      extra.push([fence.start, fence.end]);
    }
  }
  if (extra.length === 0) return matchedSpans;

  const all = [...matchedSpans, ...extra].sort((a, b) => a[0] - b[0]);
  const merged: Array<[number, number]> = [];
  for (const [s, e] of all) {
    const prev = merged[merged.length - 1];
    if (prev && s <= prev[1]) prev[1] = Math.max(prev[1], e);
    else merged.push([s, e]);
  }
  return merged;
}

/** Earliest end offset in `text` of a fallback JSON or legacy ```tool_call
 *  tool call ahead of `limit`, or Infinity when none exists. */
function earliestJsonToolCallEnd(
  text: string,
  limit: number,
  specMap: Map<string, FencedToolSpec>,
  allowSyntheticReply: boolean,
): number {
  let earliest = limit;
  if (text.includes('"tool"')) {
    const jsonRegex = new RegExp(TOOL_CALL_REGEX.source, "g");
    let match: RegExpExecArray | null;
    while ((match = jsonRegex.exec(text)) !== null) {
      const end = match.index + match[0].length;
      if (end >= earliest) break;
      try {
        const parsed = JSON.parse(match[0]);
        if (resolveJsonToolName(parsed.tool, specMap, allowSyntheticReply)) {
          earliest = end;
          break;
        }
      } catch {
        // ignore invalid JSON
      }
    }
  }
  if (text.includes("```tool_call")) {
    const fencedRegex = new RegExp(FENCED_TOOL_CALL_REGEX.source, "g");
    let match: RegExpExecArray | null;
    while ((match = fencedRegex.exec(text)) !== null) {
      const end = match.index + match[0].length;
      if (end >= earliest) break;
      try {
        const parsed = JSON.parse(match[1]);
        if (resolveJsonToolName(parsed.tool || parsed.name, specMap, allowSyntheticReply)) {
          earliest = end;
          break;
        }
      } catch {
        // ignore invalid JSON
      }
    }
  }
  return earliest < limit ? earliest : Infinity;
}

/** Sorted end offsets in `text` of all valid fallback JSON and legacy ```tool_call calls. */
function jsonToolCallEnds(
  text: string,
  specMap: Map<string, FencedToolSpec>,
  allowSyntheticReply: boolean,
): number[] {
  const ends: number[] = [];
  if (text.includes('"tool"')) {
    const jsonRegex = new RegExp(TOOL_CALL_REGEX.source, "g");
    let match: RegExpExecArray | null;
    while ((match = jsonRegex.exec(text)) !== null) {
      try {
        const parsed = JSON.parse(match[0]);
        if (resolveJsonToolName(parsed.tool, specMap, allowSyntheticReply)) {
          ends.push(match.index + match[0].length);
        }
      } catch {
        // ignore invalid JSON
      }
    }
  }
  if (text.includes("```tool_call")) {
    const fencedRegex = new RegExp(FENCED_TOOL_CALL_REGEX.source, "g");
    let match: RegExpExecArray | null;
    while ((match = fencedRegex.exec(text)) !== null) {
      try {
        const parsed = JSON.parse(match[1]);
        if (resolveJsonToolName(parsed.tool || parsed.name, specMap, allowSyntheticReply)) {
          ends.push(match.index + match[0].length);
        }
      } catch {
        // ignore invalid JSON
      }
    }
  }
  if (ends.length > 1) ends.sort((a, b) => a - b);
  return ends;
}

const BARE_FENCE_LINE = /^[ \t]*(?:`{3,}|~{3,})[ \t]*$/;
const FENCE_LINE_START = /^[ \t]*(?:`{3,}|~{3,})/;
const SELF_WRITTEN_RESULT_CLOSE = /<\/tool_(?:response|result)>/i;

/** Whether cutting at `cut` could flip `blankFollows` on a preceding bare fence line
 *  or split a same-line prose-glued closer once more text on `cut`'s line arrives. */
function cutSitsAtFenceBoundary(text: string, cut: number): boolean {
  const lineStart = text.lastIndexOf("\n", cut - 1) + 1;
  const beforeOnLine = text.slice(lineStart, cut);
  if (FENCE_LINE_START.test(beforeOnLine)) return true;
  if (beforeOnLine.trim() !== "" || lineStart === 0) return false;
  const prevStart = text.lastIndexOf("\n", lineStart - 2) + 1;
  const prevLine = text.slice(prevStart, lineStart - 1).replace(/\r$/, "");
  return BARE_FENCE_LINE.test(prevLine);
}

/** Where the stop sequence starts in `text` (see truncateAtFabricatedToolResponse), or -1. */
export function fabricatedToolResponseAt(text: string, tools?: ToolDef[], shown?: ToolDef[]): number {
  if (text.search(SELF_WRITTEN_RESULT) < 0) return -1;
  if (!tools?.length) {
    const fence = ANY_FENCE.exec(text);
    if (!fence) return -1;
    const end = fence.index + fence[0].length;
    for (const { index } of text.matchAll(SELF_WRITTEN_RESULT)) {
      if (index >= end) return index;
    }
    return -1;
  }
  const effectiveShown = shown ?? effectiveToolDefinitions(tools);
  const mayHaveReplyBlocks =
    replyIsSynthetic(tools)
    && !!effectiveShown?.some((t) => t.function.name === REPLY_TOOL)
    && text.search(REPLY_OPENER) >= 0;
  const lineOf: number[] = [];
  const acted = mayHaveReplyBlocks ? withoutReplyBlocks(text, tools, effectiveShown, undefined, lineOf) : text;
  if (acted !== text && acted.search(SELF_WRITTEN_RESULT) < 0) return -1;

  const allowSyntheticReply = replyIsSynthetic(tools);
  const specMap = buildSpecMap(tools);
  const fenced = indexFencedToolCalls(acted, specMap);
  const jsonEnd = earliestJsonToolCallEnd(acted, fenced.unconditionalClosedEnd, specMap, allowSyntheticReply);
  if (fenced.unconditionalClosedEnd === Infinity && jsonEnd === Infinity && !fenced.unclosedCallAt) return -1;

  // When a prefix re-check under synthetic reply blocks finds no call, later tags
  // cannot gain a call until an intervening fence, a closing result tag after a
  // fence, a JSON call, or a native closer for an open tool fence appears.
  let skipCursor = -1;
  let needsResultClose = false;
  let openToolCloserAt: ((source: string, cut: number, minOffset: number) => boolean) | null = null;
  let allJsonEnds: number[] | null = null;
  let jsonIdx = 0;

  // A mention or example before the call must not hide the model's later result.
  for (const { index } of acted.matchAll(SELF_WRITTEN_RESULT)) {
    if (index < jsonEnd && !fenced.closedCallAt(index) && !fenced.unclosedCallAt?.(index)) continue;
    const cut = acted === text ? index : offsetInWritten(acted, index, text, lineOf);
    if (!mayHaveReplyBlocks) return cut;
    if (skipCursor >= 0) {
      const delta = text.slice(skipCursor, cut);
      const hasFence = delta.includes("```") || delta.includes("~~~");
      const hasResultClose = needsResultClose && SELF_WRITTEN_RESULT_CLOSE.test(delta);
      while (allJsonEnds && jsonIdx < allJsonEnds.length && allJsonEnds[jsonIdx] <= skipCursor) jsonIdx++;
      const hasJson = !!allJsonEnds && jsonIdx < allJsonEnds.length && allJsonEnds[jsonIdx] <= cut;
      const hasCloser = !hasFence && !!openToolCloserAt?.(text, cut, skipCursor);
      skipCursor = cut;
      if (!hasFence && !hasResultClose && !hasJson && !hasCloser) continue;
    }
    // Cutting a reply block can change which fences belong to it. Check the
    // original prefix as the handler will read it, too.
    const head = withoutReplyBlocks(text.slice(0, cut), tools, effectiveShown);
    if (parseToolCalls(head, tools).hasToolCalls) return cut;
    if (cutSitsAtFenceBoundary(text, cut)) {
      skipCursor = -1;
      needsResultClose = false;
      openToolCloserAt = null;
    } else {
      skipCursor = cut;
      const lastFence = Math.max(text.lastIndexOf("```", cut - 1), text.lastIndexOf("~~~", cut - 1));
      needsResultClose = lastFence >= 0 && !SELF_WRITTEN_RESULT_CLOSE.test(text.slice(lastFence, cut));
      openToolCloserAt = indexFencedToolCalls(head, specMap).openToolCloserAt;
      if (allJsonEnds === null) allJsonEnds = jsonToolCallEnds(text, specMap, allowSyntheticReply);
    }
  }
  return -1;
}

/**
 * Did the model write a DOCUMENT (prose with embedded code fences) rather than
 * issue tool calls? The shell-routing parser greedily turns every ```bash block
 * into a tool call, so a model answering "here's a simplified README" — whose
 * markdown is full of ```bash / ```json examples — would get its own answer
 * executed as shell. Catch that: a real agentic turn is ONE action with little
 * prose; a document is multiple fences surrounded by substantial prose.
 *
 * Chosen empirically (scripts guard-experiment, README-about-bash fixture):
 * ≥2 fences AND (≥120 chars of surrounding prose OR ≥4 fences). A SINGLE action
 * is never reclassified regardless of prose, so the coding loop is untouched —
 * unless `options.longAnswers` is set (M365_LONG_ANSWER_GUARD, off by default),
 * which also returns a long, structured answer that ends in one example call
 * as prose (see isAnswerWithTrailingExample).
 *
 * With `text` + `tools`, one more rule runs first: a reply that OPENS with a
 * tool call is an action, whatever follows it. A tool-calling model stops at
 * its call; everything M365's models write after it was written before the
 * result existed — invented output, a second guess, an essay (Sonnet 4.6 writes
 * all three). Judged by the whole text, those tails made 34 of 42 guard verdicts
 * across the Sep 28 bench runs, each discarding a correct first action
 * (#33). The documents this guard exists for announce themselves
 * before their first fence (a title, an intro, example code), so the preamble
 * decides.
 *
 * `options.leftOut` holds the ```reply blocks of the synthetic tool that the
 * caller left out of `text` (withoutReplyBlocks). A model that uses that tool
 * writes its prose in those blocks, so for a reply with two or more calls the
 * guard measures the text ahead of the first call, and the text beside the
 * calls, with the text that each block holds in the block's place: what it
 * measures for the same reply written as prose. Measured without it, a block
 * with a heading or a long text and then two tool blocks is an action, and a
 * README written in two blocks has its first example passed on as a call
 * (hypotheses §69 F193). The calls are the ones in `text`: a tool block
 * inside a block that closed is an example, and counts as text only.
 */
export function isProseDocument(
  parsed: ParseResult,
  text?: string,
  tools?: ToolDef[],
  options: { longAnswers?: boolean; leftOut?: readonly LeftOutBlock[] } = {},
): boolean {
  if (!parsed.hasToolCalls) return false;
  if (parsed.toolCalls.length === 1) return options.longAnswers === true && isAnswerWithTrailingExample(text, tools, options.leftOut);
  let prose = parsed.textContent ? parsed.textContent.trim() : "";
  if (text !== undefined && tools && tools.length > 0) {
    const specs = buildSpecMap(tools);
    const blocks = options.leftOut ?? [];
    const around = blocks.length > 0 ? textAroundToolCalls(text, specs, blocks) : null;
    if (around) {
      if (!looksLikeDocumentPreamble(around.before)) return false;
      prose = cleanLooseText(around.outside) ?? "";
    } else {
      const first = findFirstToolFence(text, specs, blocks);
      if (first && !looksLikeDocumentPreamble(text.slice(0, first.start))) return false;
      // Calls in the JSON form have no place in `text` to measure from: the blocks' text is prose beside them.
      if (blocks.length > 0) prose = [prose, ...blocks.map((block) => block.holds)].join("\n").trim();
    }
  }
  // Distinguish a coding-agent ACTION turn from a written DOCUMENT.
  //   ACTION  (execute it): a short preamble + a couple command fences, e.g. Claude's
  //           "I'll inspect the files first.\n```bash ls```\n```bash cat```" — common,
  //           must NOT be reclassified or we eat real tool calls (docs §10 F23).
  //   DOCUMENT (return as text): the model ANSWERING with markdown full of fences
  //           (F15: "here's a simplified README") — it carries document signatures:
  //           markdown headers, lots of prose, or many fences.
  // Flag only documents. (Old heuristic was prose≥120, which ate Claude's preambles.)
  const hasMarkdownHeaders = /^#{1,6}\s/m.test(prose);
  return parsed.toolCalls.length >= 4 || hasMarkdownHeaders || prose.length >= 300;
}

/** Opt-in (M365_LONG_ANSWER_GUARD). A single call that ENDS the reply, after a
 *  document-length written answer, is an example that closes the answer rather
 *  than an action. The answer's structure — a Markdown heading or a table row —
 *  is a possible example, but cannot be distinguished from an action by shape.
 *  Only a conservative subset of plain prose and headings/table rows is admitted;
 *  markup, code, and text following the call keep it an action. */
function isAnswerWithTrailingExample(text?: string, tools?: ToolDef[], leftOut?: readonly LeftOutBlock[]): boolean {
  if (text === undefined || !tools || tools.length === 0) return false;
  const first = findFirstToolFence(text, buildSpecMap(tools), leftOut);
  if (!first) return false;
  if (text.slice(first.end).trim() !== "") return false;
  const preamble = text.slice(0, first.start);
  if (preamble.trim().length < 1500) return false;
  // Closed admission: no Markdown parsing is attempted. Admit only simple
  // prose and standalone headings/table rows, rejecting all other punctuation
  // and indentation rather than guessing what hidden markup means.
  let structured = false;
  let previousTable: string[] | null = null;
  for (const raw of preamble.split("\n")) {
    const line = raw.endsWith("\r") ? raw.slice(0, -1) : raw;
    if (/^ *$/.test(line)) { previousTable = null; continue; }
    const match = /^( {0,3})(.*)$/.exec(line);
    if (!match) return false;
    const body = match[2];
    if (/^(?:- |[0-9]+[.)] )/.test(body)) return false;
    if (/^#{1,6} +[\p{L}\p{N} .,!?;:'’“”\-]+ *$/u.test(body)) {
      if (hasMeaningfulText(body)) structured = true;
      previousTable = null;
    } else if (body.startsWith("|")) {
      const cells = simpleTableCells(body);
      if (!cells) return false;
      const separator = cells.every(cell => /^:?-{3,}:?$/.test(cell));
      if (separator && previousTable && cells.length === previousTable.length &&
          previousTable.some(hasMeaningfulText)) structured = true;
      previousTable = separator ? null : cells;
    } else if (/^[\p{L}\p{N} .,!?;:'’“”\-]+$/u.test(body)) {
      previousTable = null;
    } else {
      return false;
    }
  }
  return structured;
}

function hasMeaningfulText(text: string): boolean {
  return /[\p{L}\p{N}]/u.test(text);
}

/** A deliberately narrow pipe row; only backslash-escaped pipes are admitted. */
function simpleTableCells(body: string): string[] | null {
  const row = body.trimEnd();
  if (!row.startsWith("|") || !row.endsWith("|")) return null;
  const cells: string[] = [];
  let cell = "";
  for (let i = 1; i < row.length; i++) {
    const ch = row[i];
    if (ch === "\\") {
      if (row[i + 1] !== "|") return null;
      cell += "|";
      i++;
    } else if (ch === "|") {
      cells.push(cell.trim());
      cell = "";
    } else if (/[\p{L}\p{N} .,!?;:'’“”\-]/u.test(ch)) {
      cell += ch;
    } else {
      return null;
    }
  }
  return cell === "" && cells.length > 0 ? cells : null;
}

/** Is the text before a reply's first tool call the opening of a written
 *  document (a heading, example code, or a long intro) rather than a one-line
 *  lead-in like "I'll inspect the files first."? */
function looksLikeDocumentPreamble(preamble: string): boolean {
  return /^#{1,6}\s/m.test(preamble) || preamble.includes("```") || preamble.trim().length >= 200;
}

/** A reply as the handler reads it without the synthetic `reply` tool, which is
 *  how a reply to a request without the option is read.
 *  `calls` are the calls that go to the client after the document guard: none
 *  for a document, and none for a reply that calls nothing but `reply` in the
 *  JSON form. `written` has, for each of them, the word after its fence's
 *  backticks, or null for a call in the JSON form. `asks` is the tool block
 *  that the handler asks about when the reply has no call (unreadableToolCall),
 *  and `asksAt` where that block starts in `text`, or -1.
 *  `document` says that the reply has calls and the guard took it for a
 *  document: the give-up checks then read its opening paragraph alone.
 *  `found` and `foundWritten` are the calls that the parser read, and the word
 *  of each, whatever the guard says: for a document they are its tool blocks,
 *  which go to no client, and for any other reply they are `calls` and
 *  `written`.
 *
 *  The handler compares this reading with its own when a reply holds a
 *  ```reply block (parseReply). The two differ where the count that ends such
 *  a block takes a tool block for part of it (fenced.ts, unwrapToolTextBlocks):
 *  a block that never closed and then a tool block, or a block, a call and a
 *  bare fence after the call. This reading passes that tool block on, or asks
 *  about it, and the other one returns the reply as text. Where this
 *  reading has a document, the handler compares its own calls with `found`:
 *  the count can take the reply's first tool block for a part of a block's
 *  text and leave a later one as the reply's call (hypotheses §69 F194). */
export function readWithoutReplyTool(
  text: string,
  tools?: ToolDef[],
  options: { longAnswers?: boolean } = {},
): {
  parsed: ParseResult;
  calls: ParsedToolCall[];
  written: Array<string | null>;
  asks: { name: string; reason: string } | null;
  asksAt: number;
  document: boolean;
  found: ParsedToolCall[];
  foundWritten: Array<string | null>;
} {
  const parsed = parseToolCalls(text, tools);
  const document = parsed.hasToolCalls && isProseDocument(parsed, text, tools, options);
  // One word for each fenced call, in the parser's order. Calls in the JSON form have none.
  const names = parsed.hasToolCalls && tools && tools.length > 0 ? fencedCallNames(text, buildSpecMap(tools)) : [];
  const fenced = names.length === parsed.toolCalls.length;
  const found: ParsedToolCall[] = [];
  const foundWritten: Array<string | null> = [];
  parsed.toolCalls.forEach((call, i) => {
    if (isSyntheticReply(call, tools)) return;
    found.push(call);
    foundWritten.push(fenced ? names[i] : null);
  });
  if (!parsed.hasToolCalls || document) {
    return { parsed, calls: [], written: [], asks: unreadableToolCall(text, tools), asksAt: unreadableToolCallAt(text, tools), document, found, foundWritten };
  }
  return { parsed, calls: found, written: foundWritten, asks: null, asksAt: -1, document: false, found, foundWritten };
}

/** Why a reply that tried to call one of these tools produced no call, or null
 *  (see unreadableToolFence). `whole` is the reply as the model wrote it, when
 *  `text` is that reply without its ```reply blocks (withoutReplyBlocks): a
 *  one-line fence is asked about only when it is all that the reply holds. */
export function unreadableToolCall(text: string, tools?: ToolDef[], whole: string = text): { name: string; reason: string } | null {
  return tools && tools.length > 0 ? unreadableToolFence(text, buildSpecMap(tools), whole) : null;
}

/** Where the tool block that unreadableToolCall names starts in `text`, or -1. */
export function unreadableToolCallAt(text: string, tools?: ToolDef[], whole: string = text): number {
  return tools && tools.length > 0 ? unreadableToolFenceAt(text, buildSpecMap(tools), whole) : -1;
}

/** The text a reply carries after its first tool call (trimmed), or "" —
 *  used to tell the model its tail was written before the call ran.
 *
 *  `from` says where `text` came from when it is a reply without its ```reply
 *  blocks of the synthetic tool (withoutReplyBlocks): the reply as the model
 *  wrote it, the line of that reply for each line of `text`, and the blocks
 *  that were left out. The call is then the first one of `text`, which is the
 *  one that the handler passes on, and the result is what follows that call in
 *  the reply as written, with every ```reply block after it. The call is not
 *  looked for in the reply as written, where the fence scanner alone says
 *  which tool block is the first: an example in an answer's sample between
 *  bare fences, or no block at all when words follow `reply` on a block's
 *  opening line (hypotheses §69 F193). */
export function textAfterFirstToolCall(
  text: string,
  tools?: ToolDef[],
  from?: { written: string; lineOf: readonly number[]; leftOut: readonly LeftOutBlock[] },
  // For batches, skip the passed calls and exclude any dropped call blocks.
  passedCalls?: number,
): string {
  if (!tools || tools.length === 0) return "";
  return (textAfterFirstToolFence(text, buildSpecMap(tools), from?.leftOut, from?.written, from?.lineOf, passedCalls) ?? "").trim();
}

/** Where a reply's first tool call starts and ends, by the parser's own rule
 *  (findFirstToolFence), or null when it has none. */
export function firstToolCallSpan(text: string, tools?: ToolDef[]): { start: number; end: number } | null {
  if (!tools || tools.length === 0) return null;
  return findFirstToolFence(text, buildSpecMap(tools));
}

/** Where the first fenced call of a reply starts in the reply as the model
 *  wrote it, or -1 when it has none. `from` is as for textAfterFirstToolCall:
 *  `text` is then the reply without its ```reply blocks of the synthetic tool
 *  (withoutReplyBlocks), and the call that is looked for is the first one of
 *  that text. The handler compares this place for its own reading and for the
 *  reading without the tool: a tool block that the second one has ahead of the
 *  first one's call is a block that the count took for a part of a ```reply
 *  block's text (hypotheses §69 F194). */
export function firstToolCallStart(
  text: string,
  tools?: ToolDef[],
  from?: { written: string; lineOf: readonly number[]; leftOut: readonly LeftOutBlock[] },
): number {
  if (!tools || tools.length === 0) return -1;
  const first = findFirstToolFence(text, buildSpecMap(tools), from?.leftOut);
  if (!first) return -1;
  return from ? offsetInWritten(text, first.start, from.written, from.lineOf) : first.start;
}

/** The text of a reply ahead of its first fenced call, as the model wrote it,
 *  or null when the reply has no fenced call. `leftOut` holds the ```reply
 *  blocks that the caller left out of `text` (withoutReplyBlocks): each one
 *  ahead of the call is put back where it was. The samples that
 *  withoutReplyBlocks takes out of a block that never closed are in neither,
 *  and are not in the result. The handler reads what the model says beside its
 *  call from this text, with its ```reply blocks replaced by their text
 *  (proxy-lib parseReply). It doesn't look for the call in the whole reply read
 *  that way, where an example inside a block is a tool block too: the text
 *  beside the call would be the text ahead of that example, and for a reply
 *  read as without the reply tool it could be text that follows the call
 *  (hypotheses §69 F193). */
export function textAheadOfFirstToolCall(text: string, tools?: ToolDef[], leftOut: readonly LeftOutBlock[] = []): string | null {
  if (!tools || tools.length === 0) return null;
  return textAheadOfFirstToolFence(text, buildSpecMap(tools), leftOut);
}

/** `leftOut`: the ```reply blocks that the caller left out of `text`
 *  (withoutReplyBlocks), read only where one is between two copies of a call. */
export function parseToolCalls(text: string, tools?: ToolDef[], leftOut?: readonly LeftOutBlock[]): ParseResult {
  // Fenced is the format: parse ```toolname blocks first. Needs the tool schemas
  // to map header/body args. The JSON parse below is only a tolerance fallback for
  // when M365 ignores the contract and emits a `{"tool":...}` object anyway.
  const specMap = tools && tools.length > 0 ? buildSpecMap(tools) : null;
  if (specMap) {
    const { calls, leftover } = parseFencedToolCalls(text, specMap, leftOut);
    if (calls.length > 0) {
      return { hasToolCalls: true, toolCalls: calls, textContent: cleanLooseText(leftover) };
    }
  }

  // The spec map carries the shell aliases too, so a JSON call naming a leaked
  // runtime tool (`container.exec`) resolves to the harness shell tool here.
  const allowSyntheticReply = replyIsSynthetic(tools);
  const toolCalls: ParsedToolCall[] = [];
  const matchedSpans: Array<[number, number]> = [];
  let matchedRawJson = false;

  // Tolerance fallback: a stray JSON tool call {"tool": "...", "arguments": {...}}
  const jsonRegex = new RegExp(TOOL_CALL_REGEX.source, "g");
  let match: RegExpExecArray | null;

  while ((match = jsonRegex.exec(text)) !== null) {
    try {
      const parsed = JSON.parse(match[0]);
      const name = resolveJsonToolName(parsed.tool, specMap, allowSyntheticReply);
      if (name) {
        matchedRawJson = true;
        matchedSpans.push([match.index, match.index + match[0].length]);
        toolCalls.push({
          id: `call_${crypto.randomUUID().replace(/-/g, "").slice(0, 24)}`,
          type: "function",
          function: {
            name,
            arguments: typeof parsed.arguments === "string"
              ? parsed.arguments
              : JSON.stringify(parsed.arguments ?? {}),
          },
        });
      }
    } catch {
      log.error("Failed to parse tool call JSON:", match[0]);
    }
  }

  // Fallback: try legacy fenced format
  if (toolCalls.length === 0) {
    const fencedRegex = new RegExp(FENCED_TOOL_CALL_REGEX.source, "g");
    while ((match = fencedRegex.exec(text)) !== null) {
      try {
        const parsed = JSON.parse(match[1]);
        const name = resolveJsonToolName(parsed.tool || parsed.name, specMap, allowSyntheticReply);
        if (name) {
          matchedSpans.push([match.index, match.index + match[0].length]);
          toolCalls.push({
            id: `call_${crypto.randomUUID().replace(/-/g, "").slice(0, 24)}`,
            type: "function",
            function: {
              name,
              arguments: typeof parsed.arguments === "string"
                ? parsed.arguments
                : JSON.stringify(parsed.arguments ?? {}),
            },
          });
        }
      } catch {
        log.error("Failed to parse fenced tool call JSON:", match[1]);
      }
    }
  }

  if (toolCalls.length === 0) {
    return { hasToolCalls: false, toolCalls: [], textContent: cleanLooseText(text) };
  }

  // Strip only the matched tool call spans (and any enclosing ``` / ```json /
  // ```tool_call fence wrapper that becomes empty when raw JSON calls are
  // removed) so unaccepted JSON and fenced examples quoted in prose stay
  // intact. Also drop the invented confidence/final objects so a premature
  // "✅ SUCCESS" never reaches the client and a junk-only leftover isn't
  // flagged as mixed output.
  const spansToRemove = matchedRawJson ? expandEmptyJsonFences(text, matchedSpans) : matchedSpans;
  let withoutCalls = "";
  let cursor = 0;
  for (const [start, end] of spansToRemove) {
    withoutCalls += text.slice(cursor, start);
    cursor = end;
  }
  withoutCalls += text.slice(cursor);

  const remaining = withoutCalls
    .replace(CONFIDENCE_REGEX, "")
    .replace(FINAL_OBJECT_REGEX, "")
    .trim();

  return {
    hasToolCalls: true,
    toolCalls,
    textContent: remaining || null,
  };
}
