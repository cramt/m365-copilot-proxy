import {
  ModelSession,
  AetherSession,
  OfficeAgentSession,
  OFFICE_AGENT_LONG_TURN_CHARS,
  OFFICE_AGENT_MESSAGE_TOO_LARGE,
  OFFICE_AGENT_MODEL_NOT_SERVED,
  officeAgentWorkflowOf,
  OFFICE_AGENT_USER_THROTTLED,
  type ModelSessionOptions,
  type TurnSession,
  type CopilotStream,
  type Backend,
  type ModelRoute,
  resolveModelRoute,
  BACKENDS,
  isRuntimeBackend,
  enabledOfficeAgents,
  officeAgentFor,
  type OfficeAgentApp,
  noteOfficeAgentUsedUp,
  officeAgentRefuses,
  officeAgentUsedUp,
  refreshOfficeAgentAllowance,
  createLogger,
  trunc,
  envFlag,
  optionalEnvFlag,
  getToneForModel,
  getTurnRouting,
  INCLUDED_SCENARIO,
  requestUsesAgent,
  isPremiumOnlyModel,
  noteAgentRouteDead,
  noteAgentRouteAlive,
  isAgentRouteAlive,
  noteWebSearchOverflow,
  toneUsesWebSearch,
  PREMIUM_ONLY_AGENT_TONES,
  defaultFramingForModel,
  currentFramingVariant,
  transcriptStyleForVariant,
  priorityAccessExhaustionOf,
  notePriorityAccessExhausted,
  activePriorityAccessExhaustion,
  DAILY_TURN_LIMIT_KEY,
  meteredAllowance,
  METERED_BUDGETS,
  type MeteredBudget,
  meteredBudgetOf,
  priorityAccessFallbackModel,
  PRIORITY_ACCESS_FALLBACK_ENV,
  couldBePriorityAccessPrefix,
  secondsUntilReset,
  type PriorityAccessExhaustion,
  formatMessages,
  effectiveToolDefinitions,
  isSyntheticReply,
  replyToolAnswer,
  readWithoutReplyTool,
  unwrapReplyBlocks,
  withoutReplyBlocks,
  withReplyOpenersAlone,
  textAheadOfFirstToolCall,
  firstToolCallStart,
  unreadableToolCallAt,
  attachmentUrls,
  parseToolCalls,
  looksLikeConfabulation,
  looksLikeHallucinatedCompletion,
  looksLikeRemoteArtifactCompletion,
  truncateAtFabricatedToolResponse,
  fabricatedToolResponseAt,
  textAfterFirstToolCall,
  unreadableToolCall,
  longHeredocAsWrite,
  longCommandAsScript,
  harnessWorkingDirectory,
  strippedTypeMember,
  findRecognizedShellTool,
  toolsBlock,
  formatToolResponse,
  isProseDocument,
  getMessageContent,
  noteRequestOutcome,
  awaitDegradationBackoff,
  awaitTurnBudget,
  TurnBudgetHold,
  type ParseResult,
  type ParsedToolCall,
  type LeftOutBlock,
} from "@m365-copilot/core";
import { ChatCompletionRequest } from "./schemas.js";
import { toolTurnNarration } from "./narration.js";
import { chatImageDir, renderImagesMarkdown, withoutInlineImages } from "./chat-images.js";
import { maxTurnParts, planFullPrompt, planText, turnChunkBytes } from "./replay.js";
import { estimateTokens, reportsUsage } from "./usage.js";
import {
  cleanHarnessMessages,
  harnessPromptMode,
  leanHarnessTools,
  millisecondArgsFixed,
  streamErrorsAsText,
  streamErrorText,
  stripGatewayToolTipsFromMessages,
} from "./harness.js";
import type { z } from "zod/v4";

const log = createLogger("handler");

// Forcing follow-up sent (in the same conversation) when M365 confabulates an
// inability to act instead of calling a tool. See the confab-retry loop below.
const CONFAB_FORCE_PROMPT =
  "The working directory and the files named in the task ARE present on a real filesystem right now. Do NOT ask me to paste anything, and do NOT say commands return no output — you have not run any command yet. Emit ONE ```bash block this turn: run `ls -la` and `cat` the relevant files. Output only the ```bash block, nothing else.";

// The same give-up AFTER the model has already run tools. CONFAB_FORCE_PROMPT
// says "you have not run any command yet" — false at that point, and the model
// treats a prompt that contradicts its own transcript as untrustworthy: live
// (Windows / pi / gpt-5.6-think-deeper) it answered "so I can't run `ls -la` or
// `cat`", refusing the prompt's own instruction. The give-ups that reach here
// follow an obstacle — no PDF tool or Word library installed — so say what is
// true: the tools work, and a missing program is something to install.
const MIDTASK_FORCE_PROMPT =
  "Your tools are working: your previous command really ran on this machine, and its real output is in the last <tool_response>. Continue the task from there with ONE tool block for the next step. A missing program or library is not a missing tool — install it with the package manager (pip, npm, …) or do the job with what is already installed. Output only the tool block, nothing else.";

// Sent (in the same conversation) when the reply tried to call a tool but the
// call couldn't be read (unreadableToolCall): a fence never closed, an edit
// without its markers. Passed on as prose instead, it ends the harness's turn,
// and the model reads the silence as having no tools. Sent too when a tool
// block reads two ways beside a ```reply block of the synthetic tool, as a call
// or as part of the block's text (parseReply): `json` is such a call in the
// JSON form, which has no fence to name.
function unreadableCallPrompt(bad: { name: string; reason: string; json?: boolean }): string {
  const what = bad.json ? `a \`${bad.name}\` call written as JSON` : `a \`\`\`${bad.name} block`;
  const send = bad.json ? "send it as one block" : "send it again as one block";
  return `(Note: your last reply had ${what} that couldn't be read as a tool call — ${bad.reason} — so nothing ran. If you meant to run it, ${send}: \`\`\`${bad.name} on its own line, then its content, then \`\`\` on a line of its own. If you didn't mean to, reply without it.)`;
}

/** What the note says about a tool block that reads two ways (parseReply). */
const READS_TWO_WAYS = "it could be a call, or a part of the text in your ```reply block";

// Forcing follow-up when the model CLAIMS it did a file change but ran no tool.
const HALLUCINATION_FORCE_PROMPT =
  "You have NOT actually done that — no tool ran this turn, so nothing changed on disk. Do not claim a file was created, replaced, or updated until a <tool_response> confirms it. Emit ONE ```bash block now that performs the change for real (write the file with a `cat > path <<'EOF' … EOF` heredoc), and nothing else.";

// A Teams artifact belongs to M365's remote runtime and cannot be applied by a
// local agent using only its basename. Force the intended mutation through the
// harness tools instead of letting the remote patch leak into the conversation.
const REMOTE_ARTIFACT_FORCE_PROMPT =
  "The patch or download link you produced exists only in M365's remote environment and is NOT a file in the caller's working directory. Do NOT create, download, or apply a patch, and do NOT use a Teams artifact link. Use the provided local edit/write tool directly; if needed, emit ONE ```bash block that modifies the named local file in place. Output only that single local tool call, nothing else.";

/** The re-prompt for a PowerShell command that lost a `[Type]:` to M365's
 *  post-processing (strippedTypeMember): `member` is what arrived, e.g. `:Replace`. */
function strippedTypeMemberPrompt(member: string): string {
  return `(Note: I didn't run your last command, because it reached my terminal damaged. This chat deletes a one-word type name in square brackets when a colon follows it, even inside code, so [Type]::${member.slice(1)} arrived as \`${member}\`, which would have run as nothing. Please send the same command again with full dotted .NET type names, such as [System.Text.RegularExpressions.Regex]::Replace(...), [System.String]::IsNullOrWhiteSpace(...) or [System.Math]::Max(...), or with operators like -replace and -match.)`;
}

// M365 soft-caps output around ~3k tokens (~12k chars) and — critically —
// CONCLUDES EARLY rather than truncating mid-stream, so a too-long answer comes
// back clean-looking but incomplete with no error to detect (docs/hypotheses.md
// F9). We can't see token counts, so we heuristically flag responses at/over the
// observed ceiling with finish_reason:"length" — the standard signal a harness
// uses to ask for a continuation. Tune/disable via env (0 disables).
const OUTPUT_CHAR_CEILING = process.env.M365_OUTPUT_CHAR_CEILING !== undefined
  ? Number(process.env.M365_OUTPUT_CHAR_CEILING)
  : 12_000;

/** "length" when the answer is at/over the empirical output ceiling, else "stop".
 *  Chat's ceiling: the agent runtime's answers run longer. */
function outputFinishReason(text: string, chat = true): "stop" | "length" {
  const written = withoutInlineImages(text).length;
  if (chat && OUTPUT_CHAR_CEILING > 0 && written >= OUTPUT_CHAR_CEILING) {
    log.info(`Output at ceiling (${written} ≥ ${OUTPUT_CHAR_CEILING} chars) — finish_reason=length (likely truncated; harness should continue)`);
    return "length";
  }
  return "stop";
}

/** How many chars of a model-written <tool_response> tail a tool turn may run
 *  before the proxy stops it (runBuffered). 0 stops at the tag itself. With the
 *  default, pi takes as many turns as when the turn runs to its end (+2%,
 *  p = 0.74), and no runaway gets far; stopping at the tag cost 10% more turns
 *  (hypotheses §35 F89). */
const DEFAULT_EARLY_STOP_AFTER = 2_000;
function earlyStopAfter(): number {
  const v = Number(process.env.M365_EARLY_STOP_AFTER);
  return process.env.M365_EARLY_STOP_AFTER !== undefined && Number.isFinite(v) && v >= 0 ? v : DEFAULT_EARLY_STOP_AFTER;
}

/** The longest M365_AVOID_THROTTLING holds a request that isn't streamed: it
 *  sends nothing until the answer, and its clients give up on headers after
 *  5 min (pi's SDK, the bench), of which a turn itself can take ~3. A streamed
 *  request has its keepalive chunks and waits up to M365_BUDGET_MAX_WAIT_MIN. */
const UNSTREAMED_BUDGET_WAIT_LIMIT_MS = 2 * 60_000;

type ChatBody = z.infer<typeof ChatCompletionRequest>;
type ParsedMessage = ChatBody["messages"][number];

/** A request's own tool list, and the list that its prompt shows the model: the
 *  same tools, plus the synthetic `reply` tool when that option is on (core
 *  effectiveToolDefinitions). The second is built once per request, for the
 *  prompt and for reading the reply: a ```reply block is the model's text only
 *  when the prompt showed the tool. Calls are read with the first, and so is
 *  everything else that concerns the client's tools, the document guard too. */
interface RequestTools {
  own: Parameters<typeof parseToolCalls>[1];
  shown: Parameters<typeof parseToolCalls>[1];
}

/** Adapt only existing recovery triggers, never infer a trigger from a tool name. */
function recoveryPrompt(body: ChatBody, reason: "confab" | "remote" | "halluc", everActed: boolean): string {
  const choice = body.tool_choice;
  const tools = typeof choice === "object"
    ? (body.tools ?? []).filter(t => t.function.name === choice.function.name)
    : (body.tools ?? []);
  // Preserve the measured shell prompts byte-for-byte when shell routing is permitted.
  if (findRecognizedShellTool(tools)) {
    return reason === "remote" ? REMOTE_ARTIFACT_FORCE_PROMPT
      : reason === "confab" ? (everActed ? MIDTASK_FORCE_PROMPT : CONFAB_FORCE_PROMPT)
      : HALLUCINATION_FORCE_PROMPT;
  }
  if (!tools.length) return "The requested tool is not provided. Explain that limitation without claiming the action completed.";
  const correction = reason === "remote"
    ? "A remote artifact or download link is not evidence that the requested change was applied. Do not offer a remote patch or artifact as a completed change; use only a provided tool whose definition supports the requested action."
    : reason === "confab"
      ? "Continue using only the capabilities declared by the provided tools; do not assume filesystem or shell access beyond their definitions."
      : "No tool ran this turn. Do not claim the requested action completed without a confirming <tool_response>.";
  // Reuse the canonical fenced templates, not a second argument-format renderer.
  // Only the definitions are needed: framing variants can assert shell/file access.
  const definitions = toolsBlock(tools);
  return `${correction}\n\nUse ONE fenced tool call with an exact tool name and the argument format below, then wait for its <tool_response>. Output only that single tool block, nothing else.\n\n${definitions}`;
}


// --- Per-conversation state ---

interface ConversationState {
  session: TurnSession;
  sentMessageCount: number;
  lastAccessedAt: number;
  /** Sent ahead of the next tool result when the proxy executed less than the
   *  model wrote last turn (see executedOnlyFirstNote). */
  pendingNote: string | null;
  /** The model that last answered in this conversation. A different one (the
   *  Opus fallback, #18) can't continue the M365 conversation — it may need
   *  another scenario — so it starts a fresh one with the full history. */
  servedModel?: string;
  /** The second half of a long command (longCommandAsScript): sent, without a
   *  turn on M365, when the result of the write call `writeId` comes back. */
  chain: { writeId: string; run: ParsedToolCall } | null;
  /** replyKey of the last reply this conversation gave the client. */
  lastReply: string | null;
  /** Characters in the turn that last sent this M365 conversation the whole
   *  history (its opening, or a replay into it; the first part, when the
   *  history went in parts). */
  openingChars: number;
  /** That prompt was answered. Only an answered one can show that M365 didn't
   *  keep a history that long; one it never processed shows nothing. */
  openingAnswered: boolean;
  /** M365 lost this conversation's history after a reply had already streamed:
   *  the next request replays the whole history in a fresh conversation. */
  replayNext: boolean;
  /** Since this conversation's last turn began, another backend has had a request with its fingerprint and more messages
   *  than it was sent: its client's, or one of another session that opened with the same message. */
  askedElsewhere: boolean;
  /** Every reply this conversation has given (the hash of its replyKey), also before it started anew. */
  given: Set<string>;
  /** On the agent runtime (Cowork or Code), whose conversations show in the user's sidebar. */
  runtime: boolean;
  /** Requests running in it now: the pool doesn't drop it for idleness meanwhile. */
  activeRequests: number;
}

/** What a client echoes back of a reply in its next request: the tool-call ids
 *  (they pair the results, so they come back verbatim), else the text. */
function replyKey(m: ParsedMessage | undefined): string | null {
  if (m?.role !== "assistant") return null;
  return m.tool_calls?.length ? m.tool_calls.map((c) => c.id).join(" ") : getMessageContent(m).trim();
}

/**
 * The note that corrects the model's view of what actually ran.
 *
 * When the proxy executes only part of a reply — the head before a self-written
 * `<tool_response>` (the stop sequence), the first of several batched calls, or
 * the call at the head of a reply that kept going (#33) — M365's
 * server-side history still holds the WHOLE reply. The model then believes its
 * invented results happened, often including an invented "done", and reads the
 * real result as stale: "It looks like this tool response came in out of
 * context" (Sonnet 4.6: 9 of 56 bench runs ended that way without this note,
 * 0 of 70 with it; #31).
 *
 * `afterQuestion` is for one more case, which only the synthetic `reply` tool
 * has: the proxy asked about a tool block that read two ways (parseReply), the
 * model answered without a call, and the call that the reply itself had beside
 * that block is passed on. The question said that nothing had run, and the
 * model's last reply is its answer, which has no call. So the note says which
 * block was not run and that the call of the reply before the question was,
 * also when the whole of that reply ran (hypotheses §69 F194).
 */
const TRAILING_NOTE_CHARS = 120;
export function executedOnlyFirstNote(fabricated: boolean, droppedCalls: number, trailingChars = 0, afterQuestion = false, passedCalls = 1): string | null {
  const reply = afterQuestion ? "your reply before that note" : "your previous reply";
  // Each note starts with "only": after a question it follows the sentence about the block that was asked about.
  const only = (rest: string): string =>
    afterQuestion ? `(Note: the tool block that the last note asked about was not run. Only ${rest}` : `(Note: only ${rest}`;
  if (fabricated) {
    if (passedCalls > 1) {
      return only(`the tool calls in ${reply} were actually run. Disregard the <tool_response> you wrote yourself. Here are the real outputs:)`);
    }
    return only(`the first tool call in ${reply} was actually run. Everything you wrote after it, including the <tool_response> you wrote yourself, did not happen. Here is the real output of that first call:)`);
  }
  const speculated = trailingChars >= TRAILING_NOTE_CHARS;
  if (droppedCalls > 0) {
    const rest = droppedCalls === 1 ? "the other one was not" : `the other ${droppedCalls} were not`;
    const tail = speculated ? " Anything you wrote after it was written before its result existed." : "";
    return only(`the first of the ${droppedCalls + 1} tool calls in ${reply} was run; ${rest}.${tail} Here is the real output of the first one:)`);
  }
  if (passedCalls > 1) {
    if (speculated) {
      return only(`the tool calls in ${reply} were acted on. Anything you wrote after the last call was written before the results existed. Here are the real outputs:)`);
    }
    return afterQuestion ? `(Note: the tool block that the last note asked about was not run. The tool calls in ${reply} were run. Here are their real outputs:)` : null;
  }
  if (speculated) {
    return only(`the tool call in ${reply} was acted on; anything you wrote after it was written before its result existed. Here is the real output of that call:)`);
  }
  return afterQuestion ? `(Note: the tool block that the last note asked about was not run. The tool call in ${reply} was run. Here is the real output of that call:)` : null;
}

// --- Session pool: maps conversation fingerprint → M365 session ---

/** How long an idle conversation stays in the pool, in hours
 *  (M365_CONVERSATION_TTL_HOURS). M365 keeps a conversation much longer: one
 *  idle for 21 h still recalled its earlier turns (docs/hypotheses.md §46 F126).
 *  An evicted conversation's next request replays the whole history into a
 *  fresh M365 conversation, and a long history can be too big for M365 to keep
 *  (F125). It was 30 minutes. */
const DEFAULT_CONVERSATION_TTL_HOURS = 24;
export function conversationTtlMs(): number {
  const hours = Number(process.env.M365_CONVERSATION_TTL_HOURS);
  return (Number.isFinite(hours) && hours > 0 ? hours : DEFAULT_CONVERSATION_TTL_HOURS) * 3_600_000;
}
/** How long an idle Cowork or Code conversation stays, in minutes
 *  (M365_RUNTIME_CONVERSATION_TTL_MINUTES). Chat's are temporary chats, out of
 *  the user's sight; the runtime has no such mode, and lists each conversation
 *  in the user's Copilot sidebar until it's deleted (§48 F140). So these go
 *  half an hour after their last request, without waiting for another one, and
 *  the session deletes them (AetherSession.discard). A later request replays the
 *  whole history into a fresh one. Under M365_SAVE_HISTORY=1, which keeps them,
 *  Chat's TTL applies. */
const DEFAULT_RUNTIME_CONVERSATION_TTL_MINUTES = 30;
export function runtimeConversationTtlMs(): number {
  const minutes = Number(process.env.M365_RUNTIME_CONVERSATION_TTL_MINUTES);
  if (Number.isFinite(minutes) && minutes > 0) return minutes * 60_000;
  return envFlag("M365_SAVE_HISTORY") ? conversationTtlMs() : DEFAULT_RUNTIME_CONVERSATION_TTL_MINUTES * 60_000;
}
/** How often the pool looks for idle runtime conversations while it holds any. */
const RUNTIME_SWEEP_MS = 60_000;
/** Most conversations the pool keeps; past it the least recently used go first. */
const MAX_CONVERSATIONS = 1000;
/** Openings at least this long that M365 turned out not to keep teach the pool
 *  a size limit; a shorter one that went missing is treated as a one-off.
 *  M365 kept a 420k-character opening and dropped a 540k one (§46 F125). */
const UNKEPT_OPENING_MIN_CHARS = 200_000;

export class SessionPool {
  /** Keyed by fingerprint (first user message + tool names, scoped to
   *  sessionKey when given). Several can share one: two pi sessions opened with
   *  "merhaba", parallel subagents given one prompt, a session resumed after
   *  another started the same way. */
  private conversations = new Map<string, ConversationState[]>();
  private sessionOptions: ModelSessionOptions;
  /** Runs evictStale while the pool holds runtime conversations (RUNTIME_SWEEP_MS). */
  private runtimeSweep: ReturnType<typeof setInterval> | null = null;
  /** Per model: the shortest answered opening (chars, at least
   *  UNKEPT_OPENING_MIN_CHARS) whose history M365 was later found not to have
   *  kept, and when that was last seen. */
  private unkeptOpenings = new Map<string, { chars: number; at: number }>();

  constructor(sessionOptions: ModelSessionOptions = {}) {
    this.sessionOptions = sessionOptions;
  }

  /** The longest turn M365 has been seen not to keep for `model` (§46 F125).
   *  Turns are then cut under it (turnLimit, replay.ts), and a conversation that
   *  opened with a turn this long is replayed (in parts) instead of continued: a
   *  delta would land in an empty conversation. Whole replays on every request
   *  are left only under M365_TURN_CHUNK_BYTES=0. The lesson lasts as long as an
   *  idle conversation does (conversationTtlMs), so one loss can't shape every
   *  long conversation for the life of the process. */
  unkeptOpeningChars(model: string): number {
    const lesson = this.unkeptOpenings.get(model);
    if (!lesson) return Infinity;
    if (Date.now() - lesson.at > conversationTtlMs()) {
      this.unkeptOpenings.delete(model);
      return Infinity;
    }
    return lesson.chars;
  }

  /** M365 lost the history of a conversation with `model` that an answered
   *  `chars`-long prompt had opened. A shorter one than UNKEPT_OPENING_MIN_CHARS
   *  is treated as a one-off. */
  noteUnkeptOpening(model: string, chars: number): void {
    if (chars < UNKEPT_OPENING_MIN_CHARS) return;
    this.unkeptOpenings.set(model, { chars: Math.min(chars, this.unkeptOpeningChars(model)), at: Date.now() });
  }

  /**
   * Resolve the conversation state for an incoming request.
   * Fingerprint is the hash of the first user message and the request's tool
   * names — same opener and same tool set = same conversation family — scoped
   * to the client's session key when it sends one (prompt_cache_key / user),
   * and to the backend: a conversation on Chat can't continue on the agent
   * runtime.
   *
   * A harness re-sends the whole history and only ever appends, so a
   * continuation carries more messages than its conversation has sent, and at
   * that position it echoes the conversation's last reply (replyKey). The echo
   * tells apart conversations that share a fingerprint. Without a match it
   * falls back only when the fingerprint has a single conversation, so a client
   * that rewrites old replies still continues; with several, guessing would put
   * one session's turn into another's thread.
   *
   * A client that names a model of another backend goes on with the same history
   * in a conversation of that backend's. The conversations that the other
   * backends have under its fingerprint are marked (askedElsewhere), since a
   * delta would leave out what this backend replies. A history whose last reply
   * another backend gave comes from there, and a conversation here that it
   * doesn't match can be another session's: it falls back only to one with
   * nothing in it, as a failed request leaves it. That is known only while the
   * pool has the conversation that gave the reply.
   */
  resolve(messages: ParsedMessage[], tools?: ChatBody["tools"], sessionKey?: string, backend: Backend = "chat"): ConversationState {
    this.evictStale();

    const lastReply = replyKey(messages.filter((m) => m.role === "assistant").at(-1));
    let fromElsewhere = false;
    for (const other of BACKENDS) {
      if (other === backend) continue;
      for (const s of this.conversations.get(this.fingerprint(messages, tools, sessionKey, other)) ?? []) {
        if (messages.length > s.sentMessageCount) s.askedElsewhere = true;
        if (lastReply !== null && s.given.has(simpleHash(lastReply))) fromElsewhere = true;
      }
    }
    const fingerprint = this.fingerprint(messages, tools, sessionKey, backend);
    const bucket = this.conversations.get(fingerprint) ?? [];
    const candidates = bucket.filter((s) => s.activeRequests === 0 && messages.length > s.sentMessageCount);
    const own = candidates.find((s) => s.lastReply !== null && s.lastReply === replyKey(messages[s.sentMessageCount]))
      ?? (fromElsewhere ? candidates.find((s) => s.sentMessageCount === 0) : bucket.length === 1 ? candidates[0] : undefined);
    if (own) {
      own.lastAccessedAt = Date.now();
      return own;
    }

    // Not a continuation of any of them: a new session that shares the first
    // user message — two pi sessions opened with the same prompt, even in
    // different directories — or a re-sent request. Either way it needs a FRESH
    // M365 conversation, and the others stay as they are, because their sessions
    // may still be running. Measured (Windows / pi, 30 runs of 2 prompts): joined
    // to an earlier session's thread, later sessions answered from it —
    // "notlar.docx was already created and verified" in an empty directory — and
    // the pass rate fell 7/10 → 4/10 → 3/10 over the sweep. Resetting that thread
    // instead (F84) broke the earlier session when it was still alive: two
    // measurement jobs that ran at once threw each other's conversations away
    // every turn (§52 F153). The full prompt re-sends the whole history, so nothing
    // the harness holds is lost.
    this.evictOverflow();
    const current = this.conversations.get(fingerprint) ?? [];
    if (current.length) log.info(`Conversation ${fingerprint}: not a continuation of the ${current.length} on this first message, starting a fresh M365 conversation`);
    else log.info(`New conversation ${fingerprint}, ${this.size} active`);
    const app = officeAgentFor(backend);
    const runtime = isRuntimeBackend(backend);
    const state: ConversationState = {
      session: app ? new OfficeAgentSession(app) : runtime ? new AetherSession({ mode: backend }) : new ModelSession(this.sessionOptions),
      sentMessageCount: 0,
      pendingNote: null,
      chain: null,
      lastReply: null,
      lastAccessedAt: Date.now(),
      openingChars: 0,
      openingAnswered: false,
      replayNext: false,
      askedElsewhere: false,
      given: new Set(),
      runtime,
      activeRequests: 0,
    };
    current.push(state);
    this.conversations.set(fingerprint, current);
    this.scheduleRuntimeSweep();
    return state;
  }

  // The tool names are in the key because a harness's side requests can share
  // the session's first user message. opencode sends a title request ("You are
  // a title generator…", no tools) 4 ms before the task (12 tools): keyed on the
  // opener alone both went into one M365 conversation, as turns 0 and 1 run at
  // the same time (#83). pi's and opencode's tool sets don't change within a
  // session; one that does starts a fresh conversation with the full history,
  // which costs a thread, not the answer. Names, not definitions: descriptions
  // can carry per-turn text. The system prompt would separate the title request
  // too, but it is the likelier place for a date, a time or a git status.
  //
  // The client's session key, when it sends one, scopes all of that: Codex starts
  // every session in a repo with the same environment message (and the same
  // tools), and two Claude Code sessions can open with the same prompt, so
  // without it they'd share one M365 conversation. Subagents share the parent's
  // session key, so the first message and the tool names still have to be part
  // of the key.
  private fingerprint(messages: ParsedMessage[], tools?: ChatBody["tools"], sessionKey?: string, backend: Backend = "chat"): string {
    const firstUser = messages.find(m => m.role === "user");
    const text = firstUser ? getMessageContent(firstUser) : "";
    const toolNames = [...new Set((tools ?? []).map(t => t.function.name))].sort().join(",");
    const key = `${toolNames}\n${text}`;
    const scoped = sessionKey ? `${sessionKey}\u0000${key}` : key;
    return simpleHash(backend === "chat" ? scoped : `${backend}\u0001${scoped}`);
  }

  private evictStale() {
    const now = Date.now();
    const ttl = conversationTtlMs();
    const runtimeTtl = runtimeConversationTtlMs();
    for (const [key, bucket] of this.conversations) {
      const live: ConversationState[] = [];
      for (const s of bucket) {
        if (s.activeRequests > 0 || now - s.lastAccessedAt <= (s.runtime ? runtimeTtl : ttl)) {
          live.push(s);
        } else {
          s.session.close?.();
        }
      }
      if (live.length < bucket.length) log.info(`Evicting ${bucket.length - live.length} idle conversation(s) ${key}`);
      if (live.length) this.conversations.set(key, live);
      else this.conversations.delete(key);
    }
    this.scheduleRuntimeSweep();
  }

  /** Sweeps for idle runtime conversations while there are any, so they're
   *  deleted on time even when no request comes (runtimeConversationTtlMs). */
  private scheduleRuntimeSweep() {
    const any = [...this.conversations.values()].some((bucket) => bucket.some((s) => s.runtime));
    if (any && !this.runtimeSweep) {
      this.runtimeSweep = setInterval(() => this.evictStale(), RUNTIME_SWEEP_MS);
      this.runtimeSweep.unref?.();
    } else if (!any && this.runtimeSweep) {
      clearInterval(this.runtimeSweep);
      this.runtimeSweep = null;
    }
  }

  /** Makes room for a new conversation; a request for a pooled one never evicts. */
  private evictOverflow() {
    const total = this.size;
    if (total < MAX_CONVERSATIONS) return;
    const all: Array<{ key: string; state: ConversationState }> = [];
    for (const [key, bucket] of this.conversations) {
      for (const state of bucket) {
        if (state.activeRequests === 0) all.push({ key, state });
      }
    }
    all.sort((a, b) => a.state.lastAccessedAt - b.state.lastAccessedAt);
    for (const { key, state } of all.slice(0, total - MAX_CONVERSATIONS + 1)) {
      log.info(`Evicting conversation ${key} (pool full)`);
      const bucket = this.conversations.get(key);
      if (!bucket) continue;
      const next = bucket.filter((s) => s !== state);
      if (next.length) this.conversations.set(key, next);
      else this.conversations.delete(key);
      state.session.close?.();
    }
  }

  get size(): number {
    let n = 0;
    for (const bucket of this.conversations.values()) n += bucket.length;
    return n;
  }
}

function simpleHash(str: string): string {
  let hash = 0;
  for (let i = 0; i < str.length; i++) {
    hash = ((hash << 5) - hash + str.charCodeAt(i)) | 0;
  }
  return String(hash);
}

/** M365 counts this turn's message as its conversation's first
 *  (`numUserMessagesInConversation` 1). On a follow-up turn that means the
 *  history the proxy sent before is gone (§46 F125). An Office app's agent would
 *  say the same by answering in another conversation than the one the turn was
 *  sent into, which hasn't been seen (§78 F232). Where the agent keeps a
 *  conversation in the AugLoop session it began in (PowerPoint's agent, §85
 *  F262), the OfficeAgentSession says so for a turn that could only go on another
 *  AugLoop session. */
function conversationLost(stream: { throttle: { current: number; max: number } | null; conversationLost?: boolean }): boolean {
  return stream.throttle?.current === 1 || stream.conversationLost === true;
}

/** The longest turn sent whole (replay.ts): M365_TURN_CHUNK_BYTES, or less once
 *  M365 has failed to keep a shorter opening of this model's (`unkeptOpeningChars`).
 *  The agent runtime takes a turn whole (it read 2M characters in one, §48), and so
 *  does an Office app's agent (§78 F234). */
function turnLimit(pool: SessionPool, model: string, chat = true): number {
  if (!chat) return 0;
  const configured = turnChunkBytes();
  const unkept = pool.unkeptOpeningChars(model);
  if (configured <= 0 || !Number.isFinite(unkept)) return configured;
  return Math.min(configured, Math.floor(unkept * 0.75));
}

/** M365 failed the turn: `result: InternalError` and the message's `turnState:
 *  Failed`. Such a turn still carries M365's canned "Sorry, I wasn't able to
 *  respond to that…" as its content, which is no answer: GPT-6.2 Sol answers a
 *  prompt over its ~270k-token input limit so on StreamHub (docs/hypotheses.md
 *  §47 F128; Chathub untested). */
function turnFailed(stream: { result?: { value: string } | null; turnState?: string | null }): boolean {
  return stream.result?.value === "InternalError" && stream.turnState === "Failed";
}

/** M365 ended the turn `Success` without answering: no text, no error code, and
 *  no bot message after its early progress line ("Sorting it out…"). It is all a
 *  non-premium account gets, on either transport, for a model without a licence
 *  gate of its own under a scenario the account isn't licensed for: `officeweb`
 *  (StreamHub's default) or the paid scenario. Sent again it comes back the same
 *  (11 of 11 turns over StreamHub, 5 of 5 over Chathub, Nov 23 2026; hypotheses
 *  §61 F170, F171, issue #150). */
function progressOnlyTurn(stream: TurnStream): boolean {
  return stream.result?.value === "Success" && !stream.result.errorCode &&
    !stream.hasContent && !stream.fullText && (stream.images?.length ?? 0) === 0 &&
    !stream.reasoning && stream.contentOrigin === "EarlyProgress";
}

/** Could the head of a live stream still be that canned text? Like
 *  couldBePriorityAccessPrefix: hold it back until it can't. */
const FAILED_TURN_TEXT = "sorry, i wasn't able to respond to that";
function couldBeFailedTurnText(text: string): boolean {
  const t = text.replace(/[\u2018\u2019]/g, "'").trimStart().toLowerCase().slice(0, FAILED_TURN_TEXT.length);
  return !t || FAILED_TURN_TEXT.startsWith(t) || t.startsWith(FAILED_TURN_TEXT);
}

/** What a session's run() streams for one turn. */
type TurnStream = CopilotStream;
/** How sending a long turn's parts went (sendParts in handleChatCompletion). */
type PartsOutcome = null | "lost" | { refused: TurnStream; label: string } | { error: Response };

/** Requests sent in parts can re-send them: the plan, then one re-send. */
const MAX_PARTS_SENDS = 2;

/** What the handler asks the model about: a tool block that couldn't be read
 *  as a call, with the reason for the note (unreadableCallPrompt). */
interface Asked {
  name: string;
  reason: string;
  /** A call in the JSON form, which has no fence. */
  json?: boolean;
  /** For a tool block that reads two ways (parseReply): what the model wrote to
   *  the user ahead of that block, which is the text beside the call when the
   *  model sends the block again. */
  ahead?: string | null;
  /** For a tool block that reads two ways: the calls of the reply ahead of it,
   *  which both readings have. With M365_ALLOW_MULTI_TOOL they are passed on
   *  with the calls of the model's answer to the question. */
  agreed?: ParsedToolCall[];
  /** For a tool block that reads two ways: the block is a call of the reading
   *  without the reply tool only when the words on a ```reply block's opening
   *  line stand on a line of their own (readsTwoWays). */
  alone?: boolean;
  /** For a tool block that reads two ways: whether the call that the reply has
   *  beside the block is passed on when the model answers without a call. It is
   *  when the reading without the reply tool passes on a call of this reply and
   *  has the reply's call as its first tool block, the block in question not
   *  counted. Where that reading has another tool block ahead of it, the count
   *  took more than the block in question into a ```reply block, and the reply
   *  goes out as text: after an example in an answer's sample, `echo first`, a
   *  sample of its output and `echo second`, the second command would otherwise
   *  run without the first. Where that reading passes on no call (a document,
   *  or a reply that it returns as text), the reply goes out as text too: a
   *  request without the option runs nothing of it, and after "I did not mean
   *  to run anything" a guide's last example, `rm -rf dist`, is not run. */
  keeps?: boolean;
}

/** A reply as parseReply returns it. */
interface ReadReply {
  parsed: ParseResult;
  judged: string | null;
  text: string;
  /** The reply as the model wrote it, which is what the output ceiling measures
   *  (outputFinishReason): `text` is shorter than it by the fence lines of each
   *  ```reply block. For an answer in the JSON form it is `text`. */
  measured: string;
  outside: string;
  acted: string;
  /** How `acted` came from `text`, for a reply that passes on a call (core
   *  withoutReplyBlocks): the ```reply blocks that closed, which `acted` is
   *  without, and for each line of `acted` the line of `text` that it is. Both
   *  are empty when `acted` is `text`. */
  leftOut: readonly LeftOutBlock[];
  lineOf: readonly number[];
  /** What the model wrote to the user ahead of the reply's first call, for a
   *  reply that holds a ```reply block: the reply up to that call, each block in
   *  it replaced by its text. Null for a reply without such a block, and for one
   *  that passes on no fenced call. */
  ahead: string | null;
  /** The reply is an answer in the JSON form of the synthetic tool: `outside` is
   *  then the answer's text, and the text ahead of a block of it that couldn't be
   *  read is what the model wrote ahead of that block. */
  jsonAnswer: boolean;
  /** A tool block that reads two ways, to ask about. Only when the caller can ask. */
  twoWays: Asked | null;
  /** Set when the reply was read as without the synthetic tool, because a tool
   *  block read two ways and couldn't be asked about: whether that reading cut
   *  the reply at a <tool_response> that the model wrote. Null otherwise. */
  plainCut: boolean | null;
  /** The two readings pass on the same call first, and the one without the
   *  synthetic tool cut the reply at a <tool_response> after it. The handler's
   *  own reading makes no cut when that tag stands in a ```reply block after the
   *  call, and the next request's note still says that the model wrote a result
   *  itself, as it does without the option (executedOnlyFirstNote). */
  tagAfterCall: boolean;
}

/** Parse a tool-mode reply, with the document guard applied.
 *
 *  The shell-routing parser turns every ```bash block into a tool call, so a
 *  model that ANSWERS with a markdown document full of code fences ("here's a
 *  simplified README") would get its own answer executed as shell. That shape
 *  (multiple fences + prose) comes back as plain text instead — unless the reply
 *  OPENS with a tool call, which makes it an action with a speculative tail (#33).
 *  A single call is never reclassified, unless M365_LONG_ANSWER_GUARD=1 (off by
 *  default): then a long structured answer that ENDS in one example call is text.
 *
 *  This runs BEFORE the give-up checks, because a document runs nothing. It used
 *  to run after them, so a refusal that came with "run these yourself" fences —
 *  measured: "Dosya oluşturma özelliği bu oturumda devre dışı olduğu için
 *  notlar.pdf dosyasını oluşturamıyorum" + two ```bash blocks — counted as tool
 *  calls for the confabulation check (skipped), then as text for the user.
 *
 *  `judged` is the text the give-up checks read. For a document it's only the
 *  opening paragraph: a give-up announces itself there, and everything after
 *  is document content ("if you can't access the API…") that must not trip a
 *  forcing retry.
 *
 *  `text` is the reply as the handler reads it after this call. It is the reply
 *  itself, except where the model used the synthetic `reply` tool
 *  (M365_INJECT_REPLY_TOOL). A ```reply block is the model's text and not a
 *  call, so the calls are read with the request's own list, as without the
 *  option (core replyToolAnswer says what goes wrong otherwise), and in
 *  `acted`: the reply without its ```reply blocks that closed. A tool block
 *  inside such a block is an example in the model's answer. Read with the
 *  block in place, the scanner ends the block at the bare fence that opens a
 *  sample inside it and the example in that sample is run: 9 of the live
 *  answers to a request that says "Don't run anything" (hypotheses §69 F195).
 *
 *  The parser also gets the blocks that are left out of `acted` (`leftOut`),
 *  and reads one for a single comparison: whether a call restates the call
 *  before it. The model writes "Oops… here is the same command" to the user, so
 *  with the option on that sentence is in a ```reply block between the two
 *  copies. Not read, the first copy is passed on, the one that the model
 *  called wrong, or the two copies after a long lead-in are a document for the
 *  guard, which returns the reply as text.
 *
 *  A reply that then has no call is the model's answer: it comes back as that
 *  text, each ```reply block replaced by what it holds. Every check on a reply
 *  without a call then reads it: the re-ask for an unreadable call, #172's rule
 *  for the answer to that re-ask, the forcing retry, the remote-artifact check,
 *  plainFileNames. Converted after those checks, such an answer would skip all
 *  of them (§69 F192).
 *
 *  `outside` is the text that one more check reads: the one that looks for a
 *  call the model meant and the parser couldn't read (unreadableToolCall). For
 *  an answer it is `acted` with the text of a block that never closed in place
 *  of that block.
 *
 *  `ahead` is what the model wrote to the user ahead of the reply's first call:
 *  the reply up to that call, as it was written, with each ```reply block in it
 *  replaced by its text. The text that goes out beside the call is read from it
 *  (toolTurnNarration), and not from the whole reply with its blocks replaced
 *  by their text. The first tool block of that text is an example when a
 *  ```reply block ahead of the call holds one, and the sentence between the
 *  block and the call would be left out. In a reply read as without the reply
 *  tool it can be a block after the call, and a <tool_response> that the model
 *  wrote after its call would go out as the text beside it (§69 F193).
 *
 *  The document guard counts the calls in `acted`, with the request's own
 *  list, and measures the reply's text with the text of each left-out block in
 *  the block's place: what it measures for the same reply written as prose. So
 *  a sentence in a ```reply block and then calls is an action, as the sentence
 *  and the calls are without the option, and a heading or a long text in a
 *  block and then two calls is a document. Measured in `acted` alone, the
 *  first of those two calls would be passed on: for a README written in two
 *  blocks, its `npm install` example (§69 F193). A document goes out with its
 *  ```reply blocks replaced by their text.
 *
 *  A reply that holds a ```reply block is read a second way too: as without
 *  the synthetic tool (core readWithoutReplyTool), as with the option off.
 *  There the fence scanner alone says where a block ends. The count of the
 *  first reading takes a tool block for part of a ```reply block in forms
 *  where the scanner has it at the top level: a block that never closed and
 *  then a tool block, a block, a call and a bare fence after the call, and an
 *  answer's sample between bare fences. An example in an answer and a call
 *  beside a block have the same fence lines in those forms, so neither reading
 *  is right for all of them: the first returns a call as text, and the second
 *  runs an answer's example (§69 F194). So where the two readings differ in
 *  what the handler does next (readsTwoWays), the reply comes back as the
 *  first reading has it, and `twoWays` names the tool block to ask the model
 *  about, with the re-ask for a call that couldn't be read (`canAsk`). Where
 *  the caller can't ask, because that re-ask is off or was already sent for
 *  this request, the reply is read the second way, as it is for a request
 *  without the option. One difference gets no question: a call that the first
 *  reading passes on, where the second passes on none and no reading of the
 *  fence scanner has that call as its first tool block. Only the count has
 *  such a call, from a ```reply block that it ended at another fence than the
 *  scanner does, and the reply is read the second way without a question
 *  (readsTwoWays names the readings of the scanner that can have the call). A
 *  reply is a document only when it is one in both readings, and the guard
 *  counts the second reading's tool blocks where that reading is a document
 *  with more of them than the count has (`counted` below). `upstream` is the
 *  reply before the cut at a <tool_response> that the model wrote: the second
 *  reading makes that cut for itself. */
function parseReply(text: string, tools: RequestTools, canAsk = false, upstream = text): ReadReply {
  const leftOut: LeftOutBlock[] = [];
  const lineOf: number[] = [];
  const opened: number[] = [];
  const acted = withoutReplyBlocks(text, tools.own, tools.shown, leftOut, lineOf, opened);
  const read = parseToolCalls(acted, tools.own, leftOut);
  const answer = replyToolAnswer(text, read, tools.own, tools.shown);
  const longAnswers = envFlag("M365_LONG_ANSWER_GUARD");
  const whole = unwrapReplyBlocks(text, tools.own, tools.shown);
  // The other reading, for a reply that holds a ```reply block of the synthetic tool, or
  // that is an answer in the tool's JSON form. It has its own cut at a <tool_response>
  // that the model wrote: without the tool, an example in a block ahead of the tag is a
  // call, and the reply ends at the tag.
  const twice = whole !== text || answer !== null;
  const plainText = twice ? truncateAtFabricatedToolResponse(upstream, tools.own, tools.own) : text;
  const plain = twice ? readWithoutReplyTool(plainText, tools.own, { longAnswers }) : null;
  // The text ahead of a reading's first call, as the model wrote it to the user.
  const aheadOf = (reading: string, blocks: readonly LeftOutBlock[]): string | null => {
    const written = textAheadOfFirstToolCall(reading, tools.own, blocks);
    return written === null ? null : unwrapReplyBlocks(written, tools.own, tools.shown);
  };
  // What the document guard counts. The count of a block's end takes a tool block into a block when bare fences
  // follow it, so the handler's reading can have fewer tool blocks than the reading without the reply tool: a
  // README in two blocks, an example after each and a sample of output at the end has one, and is an action for
  // the guard, which never takes one call for a document. Where that reading is a document whose first tool
  // block is the handler's first call, the guard counts that reading's tool blocks, with the text measured as
  // for the handler's own: the same reply written as prose is a document then, and its first example is no call.
  const firstCall = read.toolCalls.find((c) => !isSyntheticReply(c, tools.own));
  const sameFirst = !!plain?.document && !!firstCall && plain.found.length > 0
    && firstCall.function.name === plain.found[0].function.name && firstCall.function.arguments === plain.found[0].function.arguments;
  const counted = sameFirst && plain!.found.length > read.toolCalls.length ? { ...read, toolCalls: plain!.found } : read;
  let mine: Omit<ReadReply, "twoWays" | "plainCut" | "tagAfterCall">;
  if (answer !== null) {
    log.info("Reply tool detected, converting to text response");
    mine = {
      parsed: { hasToolCalls: false, toolCalls: [], textContent: answer },
      // An answer in a ```reply block whose samples hold two or more tool blocks is a
      // document for the reading without the reply tool: the give-up checks read its
      // opening paragraph alone there, and the rest is document content ("if you can't
      // access the registry, use a mirror"). Read whole, such an answer would get a
      // forcing retry, and the client the forced call in its place (§69 F194).
      judged: whole !== text && plain?.document ? answer.split("```")[0].trim().split(/\n\s*\n/)[0] : answer,
      text: answer,
      measured: whole === text ? answer : text,
      // The JSON form has no block: the check reads the answer, as it reads any reply without a call.
      outside: whole === text ? answer : unwrapReplyBlocks(acted, tools.own, tools.shown),
      acted,
      leftOut,
      lineOf,
      ahead: null,
      jsonAnswer: whole === text,
    };
  } else if (isProseDocument(counted, acted, tools.own, { longAnswers, leftOut }) && !(plain && plain.calls.length > 0)) {
    log.info(`Response is a prose document (${counted.toolCalls.length} embedded fences), returning as text instead of executing`);
    const opening = text.split("```")[0].trim().split(/\n\s*\n/)[0];
    mine = { parsed: { hasToolCalls: false, toolCalls: [], textContent: whole }, judged: opening, text: whole, measured: text, outside: acted, acted, leftOut, lineOf, ahead: null, jsonAnswer: false };
  } else {
    // Beside a real call, the JSON form of the synthetic call isn't a call for the client.
    const calls = read.toolCalls.filter((c) => !isSyntheticReply(c, tools.own));
    const parsed = calls.length === read.toolCalls.length ? read : { ...read, toolCalls: calls };
    // Without a ```reply block the text ahead of the call is found in the reply itself (toolTurnNarration).
    mine = { parsed, judged: read.textContent, text, measured: text, outside: text, acted, leftOut, lineOf, ahead: whole === text ? null : aheadOf(acted, leftOut), jsonAnswer: false };
  }
  // Whether the other reading's first tool block stands ahead of the handler's first call in the reply, for a
  // document of that reading (readsTwoWays). Only fenced calls have a place: -1 for a call in the JSON form.
  const firstAhead = (): boolean | null => {
    if (!plain?.document || mine.parsed.toolCalls.length === 0) return null;
    const own = firstToolCallStart(mine.acted, tools.own, { written: mine.text, lineOf: mine.lineOf, leftOut: mine.leftOut });
    const theirs = firstToolCallStart(plainText, tools.own);
    return own < 0 || theirs < 0 ? null : theirs < own;
  };
  // Whether two readings pass on the same calls: the first one, or every one with M365_ALLOW_MULTI_TOOL.
  const passSame = (a: ParsedToolCall[], b: ParsedToolCall[]): boolean => {
    const same = (x: ParsedToolCall, y: ParsedToolCall): boolean => x.function.name === y.function.name && x.function.arguments === y.function.arguments;
    if (!envFlag("M365_ALLOW_MULTI_TOOL")) return a.length === 0 ? b.length === 0 : b.length > 0 && same(a[0], b[0]);
    return a.length === b.length && a.every((call, i) => same(call, b[i]));
  };
  // Whether the handler passes on a call from the lines of a block that never closed, or from the lines after
  // it: one that it doesn't read in the text ahead of the first such block. That block stays in `acted` as it
  // was written, and the scanner reads a tool block inside it as nested. It can still end the block at a place
  // that the count did not take for the block's end: a closer glued to a line, a fence inside a <tool_response>
  // element, or the bare fence after a longer opener that never closed. The tool block after that place is then
  // a call of the handler's reading.
  let after: boolean | null = null;
  const afterOpen = (): boolean => {
    if (after !== null) return after;
    if (opened.length === 0 || mine.parsed.toolCalls.length === 0) return (after = false);
    const head = acted.split("\n").slice(0, opened[0]).join("\n");
    const ahead = parseToolCalls(head, tools.own, leftOut.filter((block) => block.at <= head.length));
    return (after = !passSame(mine.parsed.toolCalls, ahead.toolCalls.filter((c) => !isSyntheticReply(c, tools.own))));
  };
  // The reading without the reply tool once more, for a reply in which a ```reply opening line holds words: with
  // those words on a line of their own, so that the scanner reads the line as an opener (core
  // withReplyOpenersAlone). Null when no opening line holds words: that reading is then `plain` itself. Null too
  // for a call from a block that never closed (`afterOpen`): this reading has the same lines for that block as
  // the handler's own, so it is no second reading for such a call.
  const split: { text: string | null } = { text: null };
  const alone = (): ReturnType<typeof readWithoutReplyTool> | null => {
    if (afterOpen()) return null;
    const moved = withReplyOpenersAlone(upstream, tools.own, tools.shown);
    if (moved === upstream) return null;
    split.text = truncateAtFabricatedToolResponse(moved, tools.own, tools.own);
    return readWithoutReplyTool(split.text, tools.own, { longAnswers });
  };
  // Such a call goes out unasked only where the reading without the reply tool passes on the same calls, as it
  // does for a closer glued to a line. Otherwise the reply is read that way, as it is for a request without the
  // option: a tool block that follows "Don't run it yet" in a block that never closed is not run (§69 F194).
  const differ = plain ? readsTwoWays(mine.parsed.toolCalls, plain, firstAhead(), alone) : null;
  const twoWays = plain && differ === null && afterOpen() && !passSame(mine.parsed.toolCalls, plain.calls) ? "plain" : differ;
  if (!plain || twoWays === null) {
    const tagAfterCall = !!plain && plain.calls.length > 0 && mine.parsed.toolCalls.length > 0 && plainText !== upstream;
    // What the model wrote after its own result is not passed on, as without the option:
    // with M365_ALLOW_MULTI_TOOL that leaves out the calls after a tag in a ```reply block.
    const parsed = tagAfterCall && mine.parsed.toolCalls.length > plain.calls.length
      ? { ...mine.parsed, toolCalls: mine.parsed.toolCalls.slice(0, plain.calls.length) }
      : mine.parsed;
    return { ...mine, parsed, twoWays: null, plainCut: null, tagAfterCall };
  }
  // The reply as the reading without the reply tool has it, which is how a request without the option reads it.
  const asPlain = (): ReadReply => {
    if (plain.calls.length === 0) {
      // That reading passes on no call, and the reply goes out as it was written. For a document the give-up
      // checks read its opening paragraph alone, and for any other reply all of its text.
      const document = plain.document || plain.parsed.hasToolCalls;
      return {
        parsed: document ? { hasToolCalls: false, toolCalls: [], textContent: plainText } : plain.parsed,
        judged: plain.document ? plainText.split("```")[0].trim().split(/\n\s*\n/)[0] : document ? plainText : plain.parsed.textContent,
        text: plainText,
        measured: plainText,
        outside: plainText,
        acted: plainText,
        leftOut: [],
        lineOf: [],
        ahead: null,
        jsonAnswer: false,
        twoWays: null,
        plainCut: plainText !== upstream,
        tagAfterCall: false,
      };
    }
    return {
      parsed: { ...plain.parsed, toolCalls: plain.calls },
      judged: plain.parsed.textContent,
      text: plainText,
      measured: plainText,
      outside: plainText,
      acted: plainText,
      leftOut: [],
      lineOf: [],
      ahead: aheadOf(plainText, []),
      jsonAnswer: false,
      twoWays: null,
      plainCut: plainText !== upstream,
      tagAfterCall: false,
    };
  };
  if (twoWays === "plain") {
    log.info("The call beside a ```reply block is no tool block of the fence scanner's reading: reading the reply as without the reply tool");
    return asPlain();
  }
  // The question is about a tool block that the other reading has, as a call or in a document (readsTwoWays): the
  // text ahead of it is that reading's. Any other question is that reading's own, about a block that it can't
  // read: the text ahead of that block is the reply's up to it, each ```reply block in it replaced by its text.
  // Looked for in the whole reply read that way, the first tool block can be an example in a later ```reply
  // block, and the text beside the call that the model then sends would be text that follows the block in
  // question (§69 F193).
  const theirs = twoWays.reason === READS_TWO_WAYS;
  if (canAsk) {
    const ahead = theirs
      ? aheadOf(twoWays.alone && split.text !== null ? split.text : plainText, [])
      : whole !== text && plain.asksAt >= 0
        ? unwrapReplyBlocks(plainText.slice(0, plain.asksAt), tools.own, tools.shown)
        : undefined;
    return { ...mine, twoWays: ahead === undefined ? twoWays : { ...twoWays, ahead }, plainCut: null, tagAfterCall: false };
  }
  if (!theirs) return { ...mine, twoWays: null, plainCut: null, tagAfterCall: false };
  log.info("A tool block reads two ways beside a ```reply block, and it can't be asked about: reading the reply as without the reply tool");
  return asPlain();
}

/** Whether the two readings of a reply differ in what the handler does next
 *  (parseReply): `mine` are the calls that the handler's reading passes on,
 *  `plain` is the reading without the synthetic tool. They differ when that
 *  reading passes on a call that the handler's doesn't pass on in its place
 *  (the first call; every call with M365_ALLOW_MULTI_TOOL), or when it asks
 *  about a tool block and the handler's has no call. The result is then what
 *  to ask the model about.
 *
 *  They differ in one more case, where the handler's reading passes on a call
 *  and that reading passes on none. The call goes out unasked, with a null
 *  result, only when a reading of the fence scanner has it as its first tool
 *  block. A call that only the count of a ```reply block's end has is not
 *  passed on: the count ends a block at another fence than the model meant in
 *  forms that have the fence lines of an answer with samples. Two readings of
 *  the scanner can have the call.
 *
 *  That reading can have it as the first tool block of a document: the guard
 *  counts the fence lines of a ```reply block as code there, and the same
 *  reply written as prose is an action without the option too. Where its
 *  document has another tool block ahead of the handler's call, the count has
 *  taken the reply's first tool block for a part of the block's text, when a
 *  bare fence follows it (a sample, or a fenced block in the body of the
 *  call), and has left a later tool block as the reply's call. Passed on
 *  unasked, the later call would run and the one that the model wrote ahead of
 *  it would not. An answer whose sample holds an example ahead of the reply's
 *  call has the same fence lines, so the model is asked about that tool block.
 *  `firstAhead` says whether that reading's first tool block starts ahead of
 *  the handler's first call in the reply, or is null when one of the two is a
 *  call in the JSON form.
 *
 *  Or that reading has the call once the words on a ```reply block's opening
 *  line stand on a line of their own (`alone`, core withReplyOpenersAlone).
 *  As written, the scanner reads such an opening line as prose and the block's
 *  closing fence as the opening of a block that holds the call. Where the
 *  reading from that text has another call first, the count has left out a
 *  tool block ahead of the handler's call here too, and the model is asked
 *  about it: after a sentence, `cat > app.conf <<'EOF' …` on the line after
 *  the block, a sample and `cat app.conf`, the second command would otherwise
 *  run without the first.
 *
 *  Where no reading of the scanner has the call, the result is "plain": the
 *  reply is read as without the reply tool, which returns it as text or asks
 *  about a tool block that it can't read (hypotheses §69 F194).
 *
 *  With M365_ALLOW_MULTI_TOOL every call of the handler's reading goes out, so
 *  a reading of the scanner has to pass on each of them. Where the handler has
 *  calls after those that the reading without the reply tool passes on, they go
 *  out when the reading with the words of an opening line on their own line
 *  passes on the same calls. Otherwise the result is "plain" here too, and the
 *  calls that both readings have go out: a tool block after an example whose
 *  opener follows prose on its line ("Line 1:  ```bash") stands after the
 *  counted end of the block, and for the scanner inside a block that the
 *  example's closing fence opened. */
function readsTwoWays(
  mine: ParsedToolCall[],
  plain: ReturnType<typeof readWithoutReplyTool>,
  firstAhead: boolean | null = null,
  alone: () => ReturnType<typeof readWithoutReplyTool> | null = () => null,
): Asked | "plain" | null {
  const multi = envFlag("M365_ALLOW_MULTI_TOOL");
  const same = (a: ParsedToolCall, b: ParsedToolCall): boolean => a.function.name === b.function.name && a.function.arguments === b.function.arguments;
  // Whether the handler's first call is the first of a reading's tool blocks, the block `asked` not counted.
  const firstWithout = (blocks: ParsedToolCall[], asked: ParsedToolCall): boolean => {
    const next = blocks.find((call) => call !== asked && !same(call, asked));
    return mine.length > 0 && next !== undefined && same(next, mine[0]);
  };
  // The tool block `theirs[i]`, to ask about: it has the fence word `written[i]`, or none in the JSON form.
  const about = (theirs: ParsedToolCall[], written: Array<string | null>, i: number): Asked => {
    const agreed = mine.slice(0, i);
    const word = written[i];
    // The handler's first call is kept when a reading of the scanner has it first, this block not counted:
    // the reading that has the block, or the one with the words of an opening line on their own line. Otherwise
    // the count took another tool block into a ```reply block too. It is kept only where the reading without
    // the reply tool passes on a call itself. Where that reading has none (a document, or a reply that it
    // returns as text), a request without the option runs nothing: after an answer that declines the block in
    // question, the reply goes out as text, and no other tool block of it is run.
    let keeps = plain.calls.length > 0 && firstWithout(theirs, theirs[i]);
    if (!keeps && plain.calls.length > 0 && mine.length > 0) {
      const moved = alone();
      if (moved) keeps = firstWithout(moved.calls.length > 0 ? moved.calls : moved.found, theirs[i]);
    }
    return word === null ? { name: theirs[i].function.name, reason: READS_TWO_WAYS, json: true, agreed, keeps } : { name: word, reason: READS_TWO_WAYS, agreed, keeps };
  };
  // Whether a reading passes on each call of the handler's, in the handler's order, and no other.
  const sameList = (calls: ParsedToolCall[]): boolean => calls.length === mine.length && mine.every((call, i) => same(call, calls[i]));
  if (plain.calls.length > 0) {
    const passed = multi ? plain.calls.length : 1;
    for (let i = 0; i < passed; i++) {
      if (!(i < mine.length && same(mine[i], plain.calls[i]))) return about(plain.calls, plain.written, i);
    }
    // With M365_ALLOW_MULTI_TOOL the handler's reading can have calls after those. They go out when the reading
    // with the words of an opening line on their own line passes on the same calls, and otherwise the reply is
    // read as without the reply tool, which passes on the calls that both readings have.
    if (multi && mine.length > plain.calls.length && !sameList(alone()?.calls ?? [])) return "plain";
    return null;
  }
  if (mine.length === 0) return plain.asks;
  if (plain.document && plain.found.length > 0) {
    if (same(mine[0], plain.found[0])) {
      // The later calls, which go out with M365_ALLOW_MULTI_TOOL. That reading has another tool block ahead of
      // one of them when its own order has the handler's call after the block.
      const passed = Math.min(multi ? mine.length : 1, plain.found.length);
      for (let i = 1; i < passed; i++) {
        if (same(mine[i], plain.found[i])) continue;
        return plain.found.some((call, k) => k > i && same(call, mine[i])) ? about(plain.found, plain.foundWritten, i) : null;
      }
      return null;
    }
    // That reading has another tool block ahead of the handler's first call: the one that the count left out.
    // The two places in the reply say so (`firstAhead`), or for a call in the JSON form that reading's own order.
    if (firstAhead !== null ? firstAhead : plain.found.some((call, k) => k > 0 && same(call, mine[0]))) return about(plain.found, plain.foundWritten, 0);
  }
  const moved = alone();
  if (moved && moved.calls.length > 0) {
    if (!same(mine[0], moved.calls[0])) return { ...about(moved.calls, moved.written, 0), alone: true };
    // With M365_ALLOW_MULTI_TOOL every call of the handler's goes out, so that reading has to pass on each.
    return !multi || sameList(moved.calls) ? null : "plain";
  }
  if (moved && moved.found.length > 0 && same(mine[0], moved.found[0])) {
    return !multi || (mine.length <= moved.found.length && mine.every((call, i) => same(call, moved.found[i]))) ? null : "plain";
  }
  return "plain";
}

/** M365's web client renders `<File>notlar.docx</File>` as a file chip, and its
 *  models write that markup into answers: 58 times in the 245 distinct final
 *  answers of the pi transcripts (Oct 2–5), plus `<document>`, `<Files>`,
 *  `<file>`, `<FILE>` and "< File>". An API client shows the raw tags, so a prose
 *  answer gets the bare name. Code is left as it is: closed and unclosed
 *  backtick/tilde fenced blocks, and inline code (`<file>a.txt</file>` written
 *  as an example of the markup). */
export function plainFileNames(text: string): string {
  const parts = text.split(/(\r?\n)/);
  let fence: { ch: "`" | "~"; len: number } | null = null;
  for (let i = 0; i < parts.length; i += 2) {
    const line = parts[i];
    if (fence) {
      const close = line.match(/^ {0,3}(`{3,}|~{3,})[ \t]*$/);
      if (close && close[1][0] === fence.ch && close[1].length >= fence.len) fence = null;
      continue;
    }
    const open = line.match(/^ {0,3}(`{3,}|~{3,})(.*)$/);
    if (open && (open[1][0] === "~" || !open[2].includes("`"))) {
      fence = { ch: open[1][0] as "`" | "~", len: open[1].length };
      continue;
    }
    parts[i] = line.replace(
      /(`+)[^\n]*?\1|<\s*(file|files|document)\s*>([^<>\n]{1,200}?)<\/\s*\2\s*>/gi,
      (m, code, _tag, name) => (code ? m : name),
    );
  }
  return parts.join("");
}

// --- Delta message formatting ---

/** Format the messages new since the last turn. `history` is the whole request:
 *  a tool message names its call only by `tool_call_id` (pi sends no `name`),
 *  so formatToolResponse takes the tool's name and command from the assistant
 *  `tool_calls` that issued it — every result used to be labelled
 *  `name="unknown"` (#50). */
export function formatDeltaMessages(messages: ParsedMessage[], history: ParsedMessage[] = messages): string {
  const parts: string[] = [];
  for (const m of messages) {
    if (m.role === "assistant") {
      // Skip assistant messages — M365 already has them server-side.
      // Echoing them back as a user message confuses M365.
      continue;
    } else if (m.role === "tool") {
      // Same rendering as the first turn: named for the call that produced it.
      parts.push(formatToolResponse(m, history));
    } else if (m.role === "system") {
      // Skip system messages on follow-up turns
    } else {
      parts.push(`<${m.role}>\n${getMessageContent(m)}\n</${m.role}>`);
    }
  }
  return parts.join("\n\n");
}

// --- Office apps' agents ---

/** The failure of an Office app's agent that names no reason: on the OfficeAgent workflow `Disengaged` with the
 *  status `AgentDisengaged` ("Something went wrong…"), and on PowerPoint's agent the status
 *  `error_container_session_execution_error`, which ended the GPT-6.2 Sol entry's turns of 2.4M and 2.6M
 *  characters. That status isn't one of long turns alone: on a non-premium account it also ended 3 turns of
 *  244 to 6,637 characters, and the GPT-6.2 Sol entry answered turns of up to 2.2M characters
 *  (docs/hypotheses.md §85 F267). A turn of a million characters or more that ends with it is answered as too
 *  long (runBuffered), also when a fault of the session ended it. */
function isOfficeAgentFailure(result: { value: string; errorCode?: string } | null | undefined): boolean {
  return result?.value === "InternalError" && (result.errorCode === "AgentDisengaged" || result.errorCode === "error_container_session_execution_error");
}

/** An Office app's agent ended a turn because its model's window can't hold the prompt, or the app's session refused the turn's message as too large. */
function isOfficeAgentPromptTooLong(result: { value: string; errorCode?: string } | null | undefined): boolean {
  return result?.value === "InternalError" && (result.errorCode === "error_llm_prompt_too_long" || result.errorCode === OFFICE_AGENT_MESSAGE_TOO_LARGE);
}

/** Whether a message is one of the user that has text. A user message that held a harness's reminder alone
 *  has no text once the proxy has removed the reminder (harness.ts), and such a message asks for nothing. */
function hasUserText(m: ParsedMessage): boolean {
  return m.role === "user" && getMessageContent(m).trim().length > 0;
}

/** Whether a request's history ends with a tool's output: its last message is one, apart from the system
 *  messages and the user messages without text that follow it. */
function endsWithToolOutput(messages: ParsedMessage[]): boolean {
  for (let i = messages.length - 1; i >= 0; i--) {
    const m = messages[i];
    if (m.role === "system" || (m.role === "user" && !hasUserText(m))) continue;
    return m.role === "tool";
  }
  return false;
}

/**
 * The framing a model's turns take when M365_FRAMING_VARIANT names none. On the
 * `chat` backend and the agent runtime the model's own default (core fenced.ts),
 * and relay_batch on the runtime for a model without one.
 *
 * On an Office app's agent it is relay_answer. In the app's chat mode the model
 * is told that it can only read the open document: on Word's `Auto`, 10 bench
 * tasks each, relay_batch solved 10 in 21 turns, relay 10 in 33, honest 9, and
 * the `<system>`-tagged baseline 3, the other 7 answered "I can't run shell
 * commands or change files here. Chat mode is read-only" (docs/hypotheses.md
 * §78 F236). Under relay_batch, though, some replies of Word's GPT-5.6, GPT-6.2
 * Sol and, on a non-premium account, `Auto` came without text, the block in their
 * reasoning, and 8 of 11 replies to a request for a command to read were a call
 * that runs it. relay_answer asks for the block as the answer itself, and for
 * words where the user only asks for words (§78 F240).
 */
function defaultFramingOf(backend: Backend, model: string): string | undefined {
  if (officeAgentFor(backend)) return "relay_answer";
  return defaultFramingForModel(model) ?? (backend === "chat" ? undefined : "relay_batch");
}

/** A backend as an error message names it. */
function backendName(backend: Backend): string {
  const app = officeAgentFor(backend);
  return app ? `${app.name}'s Copilot agent` : backend === "chat" ? "M365 Copilot" : `M365 Copilot's agent runtime (${backend})`;
}

// --- Main handler ---

/**
 * Handle a chat completion request, returning an OpenAI-compatible Response.
 * The SessionPool routes each conversation to its own ModelSession.
 */
export async function handleChatCompletion(
  request: ChatBody,
  pool: SessionPool,
  opts: {
    signal?: AbortSignal;
    userAgent?: string | null;
    /** How a stream that fails after its 200 ends: an error chunk, or assistant text for a client
     *  behind a gateway that can't read one. Default: M365_STREAM_ERROR_MODE, then the user-agent.
     *  The native /v1/responses and /v1/messages endpoints read the chunk themselves. */
    streamErrors?: "chunk" | "text";
  } = {},
): Promise<Response> {
  // copilot-api's Codex tool tips contradict the shell routing; Claude Code's and
  // Codex's identity lines and reminders read as injections (M365_HARNESS_PROMPT,
  // see harness.ts).
  const promptMode = harnessPromptMode(opts.userAgent);
  const tipless = stripGatewayToolTipsFromMessages(request.messages);
  const body: ChatBody = {
    ...request,
    messages: promptMode === "off" ? tipless : cleanHarnessMessages(tipless),
    tools: promptMode === "lean" ? leanHarnessTools(request.tools) : request.tools,
  };
  if (promptMode !== "off") log.debug(`Harness prompt: ${promptMode}`);
  const tools: RequestTools = { own: body.tools, shown: effectiveToolDefinitions(body.tools) };
  // The model ID names a backend: Chat, the agent runtime's Cowork / Code, or an Office app's agent (core backends.ts).
  const route = resolveModelRoute(request.model);
  if (route.error) {
    log.info(`Model ${request.model}: ${route.error}`);
    return jsonResponse(400, { error: { message: route.error, type: "invalid_request_error", code: "model_backend_not_enabled", param: "model" } });
  }
  // Chat's priority-access budgets, tool agent and Bing plugin don't apply to the agent runtime or an Office app's agent.
  const chat = route.backend === "chat";
  const officeApp = officeAgentFor(route.backend);
  /** The workflow that the app's pane runs on: it says what the handler does for the turns of the app's agent. */
  const officeWorkflow = officeApp ? officeAgentWorkflowOf(officeApp) : undefined;
  // What the degradation backoff counts (core auth-recovery.ts). An empty reply is the sign of the `chat`
  // backend's thread-rate throttle only. A turn refused by the account's throttle counts from that backend
  // and from an Office app's agent alike: the `chat` backend and Word's agent are under one (§78 F238), and a
  // throttle on the turns of Excel's agent or of PowerPoint's agent has not been seen (§82, §85). An answer on
  // either ends the count. The agent's other throttles are those of a scenario or of a model.
  const noteOutcome = (throttled: boolean, cid: string) => { if (chat) noteRequestOutcome(throttled, cid); };
  const noteThrottled = (result: { errorCode?: string }, cid: string) => { if (chat || (officeApp && result.errorCode === OFFICE_AGENT_USER_THROTTLED)) noteRequestOutcome(true, cid); };
  const noteAnswered = (cid: string) => { if (chat || officeApp) noteRequestOutcome(false, cid); };
  const conv = pool.resolve(body.messages, body.tools, body.prompt_cache_key ?? body.user, route.backend);
  const { session } = conv;
  // The harness saved a long command to a script (longCommandAsScript); run it.
  const last = body.messages[body.messages.length - 1];
  const run = conv.chain && last?.role === "tool" && last.tool_call_id === conv.chain.writeId ? conv.chain.run : null;
  if (conv.chain && !run) conv.pendingNote = null; // its note says the script ran
  conv.chain = null;
  const hasTools = body.tools && body.tools.length > 0 && body.tool_choice !== "none";
  const requestedModel = route.model;
  const turnOptions = { reasoningEffort: body.reasoning_effort };

  // An Office app's agent counts turns on allowances of its own (§78), and what is
  // left of the model's is read apart from its turns (core metering.ts). This
  // request acts on what is known of it now, and has it read again for a later one.
  // One that is used up is answered here without a turn, unless the request takes
  // none (`run`). No other model serves in its place: the fallback variables below
  // apply to the `chat` backend only.
  if (officeApp) refreshOfficeAgentAllowance(officeApp, route.model);
  const officeUsedUp = officeApp && !run ? officeAgentUsedUp(officeApp, route.model) : null;
  if (officeApp && officeUsedUp) {
    log.info(`${officeApp.name}'s allowance for ${route.model} is used up (${officeUsedUp.window}) until ${officeUsedUp.resetsAt.toISOString()} — 429 without a turn`);
    return officeAllowanceResponse(officeApp, officeUsedUp, route.model);
  }

  // Priority access (§15, §24 F55, §26, issue #18). Once a budget is used up
  // every turn on it is refused until the reset, so don't start one: serve the
  // opt-in fallback model (M365_OPUS_FALLBACK_MODEL, e.g. the unmetered
  // claude-opus-4.8; M365_SONNET_FALLBACK_MODEL for Sonnet 5.5), or answer the
  // 429 here. A refused turn costs no allowance, but it does cost an M365 turn
  // and often a fresh conversation — what the account's thread-rate throttle
  // counts.
  const requestedBudget = chat ? meteredBudgetOf(requestedModel) : null;
  const knownExhaustion = chat
    ? activePriorityAccessExhaustion(DAILY_TURN_LIMIT_KEY) ?? activePriorityAccessExhaustion(requestedBudget ?? requestedModel)
    : null;
  const fallbackModel = knownExhaustion && requestedBudget && knownExhaustion.scope !== "account" ? priorityAccessFallbackModel(requestedBudget) : null;
  if (knownExhaustion && !fallbackModel) {
    log.info(`Priority access exhausted (${knownExhaustion.window}) until ${knownExhaustion.resetsAt.toISOString()} — 429 without contacting M365`);
    return priorityAccessResponse(knownExhaustion, requestedModel);
  }
  let model = fallbackModel ?? requestedModel;
  if (fallbackModel) log.info(`Priority access exhausted until ${knownExhaustion!.resetsAt.toISOString()} — serving ${requestedModel} with ${fallbackModel} (${PRIORITY_ACCESS_FALLBACK_ENV[requestedBudget!]})`);
  if (!run && conv.servedModel && conv.servedModel !== model) {
    // The conversation was being served by another model (e.g. Opus 5.5 before
    // the fallback): continue in a fresh M365 conversation with the full history.
    log.info(`Conversation switches model ${conv.servedModel} → ${model}: fresh conversation, full history`);
    session.newConversation();
    conv.sentMessageCount = 0;
    conv.lastReply = null;
  }

  // A follow-up that M365 can't have context for: the reply to the last request
  // streamed before the proxy saw M365 had lost the history (replayNext), or the
  // conversation opened with a history at least as long as one M365 has already
  // failed to keep (§46 F125). A delta would land in an empty conversation, so
  // replay the whole history in a fresh one. So too when another backend has
  // answered meanwhile: a delta leaves replies out (formatDeltaMessages), and of
  // those after what was sent, only the first is this conversation's.
  const unkeptOpeningChars = chat ? pool.unkeptOpeningChars(model) : Infinity;
  const answeredElsewhere = conv.askedElsewhere && body.messages.some((m, i) => i > conv.sentMessageCount && m.role === "assistant");
  if (!run) conv.askedElsewhere = false;
  if (!run && conv.sentMessageCount > 0 && (conv.replayNext || answeredElsewhere || conv.openingChars >= unkeptOpeningChars)) {
    log.info(conv.replayNext
      ? "M365 lost this conversation's history last turn: replaying the whole history in a fresh conversation"
      : answeredElsewhere
      ? "Another backend has answered in this conversation meanwhile: replaying the whole history in a fresh one"
      : `This conversation opened with ${conv.openingChars} chars, too long for M365 to keep (${unkeptOpeningChars} wasn't kept): replaying the whole history in a fresh conversation`);
    session.newConversation();
    conv.sentMessageCount = 0;
    conv.replayNext = false;
    conv.lastReply = null;
  }

  // Which requests carry the declarative tool agent. GPT-the-chat-model won't
  // tool-call agent-less (0/4), so it needs the agent. Claude tool-calls reliably
  // AGENT-LESS via shell-routing (F23), and on a non-premium account the agent
  // path doesn't serve Claude at all (§22 F44) — except Claude Opus, which takes
  // it: agent-less, Opus 4.8 works in its own code interpreter unless the
  // framing steers it out (§36). In October `Gpt_6_Reasoning` didn't serve
  // with the agent on any account (§22 F45, #41), and `Gpt_6_Sol_Reasoning` /
  // `Gpt_61_Sol_Reasoning` did only on a premium one (learned at runtime, see the
  // dead-route fallback in runBuffered). M365 now refuses a non-premium account all
  // of these tones by licence, Claude's included, with the agent or without it (§49
  // F146, §72 F209, #237). The rule lives in core (`requestUsesAgent`);
  // M365_FORCE_AGENT=1 / =0 forces the agent on / off for tool requests.
  // Derive it from the RESOLVED tone, not the raw model string: getToneForModel
  // routes any unmapped `claude-*` (e.g. the `claude-opus-5[1m]` a Claude Code
  // client sends) to a Claude tone, so this keeps that request on the working
  // agent-less path. The old `/claude/i.test(model)` + `magic` fallback split a
  // claude-* string into GPT-tone + agent-suppressed — the confab quadrant we
  // observed. One resolved tone drives both.
  let tone = getToneForModel(model);
  // Framing default follows the MODEL (defaultFramingForModel): the Claude,
  // GPT-6 and GPT-6 Sol tones get a user-voice relay (Sonnet reads the
  // `<system>`-tagged baseline as an injected prompt; on Opus it trips the
  // jailbreak classifier). Opus, Sonnet 4.6, GPT-6, GPT-6 Sol, GPT-6.1 Sol and
  // GPT-5.6 Think Deeper get the turn-saving `relay_batch` (§24 F60, §25, §27, §28, §58 F159);
  // Sonnet 5 and Sonnet 5.5 plain `relay`. The rest keep the bench-tuned `baseline`.
  // Keyed on the model, not the tone, because one tone can serve two models.
  // M365_FRAMING_* still wins. Every agent-runtime turn is agent-less, so a model
  // with no default of its own there gets relay_batch, the user-voice framing
  // agent-less GPT models need (not the `<system>`-tagged baseline). An Office
  // app's agent gets relay_answer (defaultFramingOf).
  let framingVariant = currentFramingVariant(defaultFramingOf(route.backend, model));
  let useToolAgent = chat && requestUsesAgent(model, !!hasTools);

  // A turn too long for M365 to keep goes up in parts (replay.ts): these are
  // sent ahead of `text`, which carries the request.
  let pendingParts: string[] = [];
  // The parts carry the whole history (formatWhole), not a long delta.
  let partsCarryHistory = false;
  const partsNote = () => (pendingParts.length > 0 ? `, parts=${pendingParts.length + 1}` : "");

  // Format message: full prompt on first turn, delta on follow-ups.
  // M365 is stateful — it remembers everything from prior turns,
  // so we only need to send new messages after the first turn.
  const isFirstTurn = session.turnCount === 0;
  const convId = session.conversationId;
  // Every prompt that carries the whole history in one turn (the opening, and
  // each re-send of it). A turn that sends one needs nothing from M365's memory;
  // any other turn, the last of a history sent in parts included, continues the
  // conversation and relies on M365 still holding it.
  const wholePrompts = new Set<string>();
  // The whole history for a fresh conversation, planned in parts when it's too
  // long for one turn (cut shorter once M365 has failed to keep a long opening
  // of this model's), with `then` after it.
  const formatWhole = (variant = framingVariant, then?: string | null): string => {
    const plan = planFullPrompt(body.messages, tools.shown, body.tool_choice, session.conversationId, variant, turnLimit(pool, model, chat));
    pendingParts = plan.parts;
    partsCarryHistory = plan.parts.length > 0;
    // A history that ends with a tool's output gets the question that a turn with only outputs gets (below).
    const after = then || (officeWorkflow?.afterOutputs && endsWithToolOutput(body.messages) ? officeWorkflow.afterOutputs : null);
    const prompt = after ? `${plan.final}\n\n${after}` : plan.final;
    if (plan.parts.length === 0) wholePrompts.add(prompt);
    return prompt;
  };
  let text: string;
  // Images and files ride on the message that carries their text (core image-input.ts, file-upload.ts).
  let inputAttachments: string[] = [];
  if (run) {
    text = "";
    log.info(`Running the saved long command: ${trunc(run.function.arguments, 200)} (no M365 turn), cid=${convId}`);
  } else if (isFirstTurn || conv.sentMessageCount === 0) {
    text = formatWhole();
    inputAttachments = attachmentUrls(body.messages);
    const chars = pendingParts.reduce((n, p) => n + p.length, text.length);
    log.info(`Chat completion: model=${model}${chat ? "" : ` (${route.backend})`}, stream=${body.stream}, messages=${body.messages.length}, turn=${session.turnCount}, mode=full, chars=${chars}${partsNote()}, cid=${convId}`);
  } else {
    const newMessages = body.messages.slice(conv.sentMessageCount);
    inputAttachments = attachmentUrls(newMessages);
    const delta = newMessages.length > 0 ? formatDeltaMessages(newMessages, body.messages) : "";
    if (delta.length > 0) {
      text = delta;
      // An Office app's agent whose model takes a message with nothing but tools' outputs for one without a
      // request gets a line after them that asks for the next step (OfficeAgentWorkflow.afterOutputs). What the
      // turn carries decides: a system message isn't sent in such a turn (formatDeltaMessages), and a user
      // message without text asks for nothing.
      if (officeWorkflow?.afterOutputs && newMessages.some((m) => m.role === "tool") && !newMessages.some(hasUserText)) text = `${delta}\n\n${officeWorkflow.afterOutputs}`;
      // Only a tool result is the thing the note corrects the model about.
      if (conv.pendingNote && newMessages.some((m) => m.role === "tool")) {
        text = `${conv.pendingNote}\n\n${text}`;
        log.info("Prepended the only-the-first-call-ran note (last reply was partly executed)");
      }
      const plan = planText(text, turnLimit(pool, model, chat));
      pendingParts = plan.parts;
      text = plan.final;
      log.info(`Chat completion: model=${model}${chat ? "" : ` (${route.backend})`}, stream=${body.stream}, messages=${body.messages.length}, new=${newMessages.length}, turn=${session.turnCount}, mode=delta${partsNote()}, cid=${convId}`);
    } else {
      // No meaningful new content to send — nudge M365 to continue.
      text = "Please continue.";
      log.info(`Chat completion: model=${model}${chat ? "" : ` (${route.backend})`}, stream=${body.stream}, messages=${body.messages.length}, turn=${session.turnCount}, mode=retry, cid=${convId}`);
    }
  }
  const noteBefore = conv.pendingNote;
  if (!run) conv.pendingNote = null; // one turn only: consumed above, or stale (kept past the script run)

  log.debug("Formatted prompt:", trunc(text, 1000));

  const completionId = `chatcmpl-${crypto.randomUUID()}`;
  const created = Math.floor(Date.now() / 1000);

  // Buffer the full response, with a couple of quick retries on an empty reply.
  const MAX_RETRIES = 2;
  const SHORT_RETRY_DELAY_MS = 2_000;

  // Captured from the final attempt — surfaced through the OpenAI `usage` block
  // so clients can see M365's conversation-quota % (the closest proxy we have
  // to "context window remaining"). Token counts aren't exposed by M365.
  let lastThrottle: { current: number; max: number } | null = null;
  let lastContentOrigin: string | null | undefined;
  let lastMessageType: string | null | undefined;
  let lastScores: Record<string, number> | null | undefined;
  let lastTurnCount: number | null | undefined;
  let lastMetering: Record<string, number> | null | undefined;
  // What the agent runtime charged for this request's turns, in Copilot credits.
  let requestCredits: number | null = null;
  // The lost-history re-send in runBuffered, at most once per request: produce()'s
  // forcing and repair turns run it again, into the same conversation.
  let historyResent = false;
  /** An Office app's agent has been asked once in this request for a reply that came without text. */
  let replyAskedAgain = false;
  // Parts went up in this request that the conversation keeps but the request
  // won't record as sent: a history's, or a refused part (see failedRequest in produce()).
  let partsWentUp = false;
  // How often this request has sent a long turn's parts: each time is n turns.
  let partsSends = 0;
  // The live stream's gate (set by the streaming render): whether any text has
  // reached the client, and a way to drop what it still holds back.
  let liveGate: { released: () => boolean; discard: () => void } | null = null;
  // The model's chain of thought, returned as `reasoning_content`: every turn's
  // in this request, in order, a retry's and a forcing turn's included (a long
  // turn's parts are only acknowledged, so not theirs). The streaming render
  // sets `liveReasoning` to send each piece as it arrives, tool turns included,
  // whose text is held back. M365_NO_REASONING=1 leaves it out.
  // The re-ask of an unreadable call (produce) is the exception: its turns'
  // chains of thought aren't sent as they arrive. While `heldReasoning` is set,
  // each turn's goes there as one entry, a retry's included, and
  // `releaseReasoning` passes them on with a call from the answer, or drops
  // them with an answer that isn't passed on (§68 F190).
  let reasoning = "";
  let liveReasoning: ((delta: string) => void) | null = null;
  let heldReasoning: string[] | null = null;
  const passOnReasoning = (delta: string) => {
    reasoning += delta;
    liveReasoning?.(delta);
  };
  const reasoningSink = (): ((delta: string) => void) | undefined => {
    if (envFlag("M365_NO_REASONING")) return undefined;
    const held = heldReasoning;
    if (held) {
      const turn = held.push("") - 1;
      return (delta: string) => { held[turn] += delta; };
    }
    let first = true;
    return (delta: string) => {
      if (!delta) return;
      passOnReasoning(first && reasoning ? `\n\n${delta}` : delta);
      first = false;
    };
  };
  const releaseReasoning = (passOn: boolean) => {
    const held = heldReasoning ?? [];
    heldReasoning = null;
    if (!passOn) return;
    for (const turn of held) if (turn) passOnReasoning(reasoning ? `\n\n${turn}` : turn);
  };
  // M365_AVOID_THROTTLING=1: wait until the account's turn bucket can afford a
  // turn (turn-budget.ts, hypotheses §37). A pi session is one long thread, but
  // every turn in it draws on the same bucket as a bench sweep (F58), so a busy
  // enough session runs it dry and then sits out a throttle of about an hour.
  // The turns of Word's agent take from it too (§78 F238), and the proxy counts
  // the turns of Excel's agent and of PowerPoint's agent on it.
  // Every upstream turn passes here, the forcing retries and a long turn's parts
  // included; run() calls the same wait before its reconnect. An unstreamed
  // request gets one allowance for all of them: its client gives up on headers
  // after 5 minutes.
  let budgetWaitedMs = 0;
  const waitForBudget = async (): Promise<{ waitedMs: number }> => {
    if (!chat && !officeApp) return { waitedMs: 0 }; // the agent runtime isn't under that throttle
    const maxWaitMs = body.stream ? undefined : Math.max(0, UNSTREAMED_BUDGET_WAIT_LIMIT_MS - budgetWaitedMs);
    const waited = await awaitTurnBudget({ signal: opts.signal, maxWaitMs });
    budgetWaitedMs += waited?.waitedMs ?? 0;
    return waited;
  };

  /**
   * Send the parts of a turn too long for M365 to keep (replay.ts), each a turn
   * of its own that the model only acknowledges; nothing of them reaches the
   * client. Null once every part is acknowledged. Otherwise:
   * - "lost": a part found the conversation's history gone (with `checkLost`);
   * - `refused`: M365 didn't acknowledge a part (a failed or refused turn,
   *   Disengaged, an apology, a priority-access refusal), for runBuffered to
   *   judge like any turn: its fallbacks and retries apply to parts too;
   * - `error`: the request ends. The conversation is dropped for a fresh one
   *   when it may hold part of the turn: always for a history's parts, and for a
   *   long delta's once one of them went up.
   */
  async function sendParts(parts: string[], carriesHistory: boolean, checkLost: boolean): Promise<PartsOutcome> {
    for (let i = 0; i < parts.length; i++) {
      const label = `part ${i + 1} of ${parts.length + 1}`;
      // A delta's conversation still holds the whole history until one of its parts goes up.
      const drop = () => { if (carriesHistory || i > 0) session.newConversation(); };
      log.info(`Sending ${label} of a long turn (${parts[i].length} chars), cid=${session.conversationId}`);
      try {
        await waitForBudget();
      } catch (err: any) {
        drop();
        if (err instanceof TurnBudgetHold) return { error: turnBudgetHoldResponse(err) };
        return { error: jsonResponse(502, { error: { message: err.message, type: "upstream_error" } }) };
      }
      let stream: TurnStream;
      try {
        // The final turn's agent-ness: a change of it would open another M365 session (ModelSession.run).
        // No reasoning effort: the model only acknowledges a part, and a higher thinking level would
        // make that slower and cost more credits for a reply nobody reads (§73).
        stream = await session.run(parts[i], model, opts.signal, useToolAgent, [], waitForBudget, {});
        for await (const _ack of stream) { /* acknowledged, not forwarded */ }
      } catch (err: any) {
        session.newConversation();
        if (err instanceof TurnBudgetHold) return { error: turnBudgetHoldResponse(err) };
        return { error: jsonResponse(502, { error: { message: err.message, type: "upstream_error" } }) };
      }
      if (opts.signal?.aborted) {
        session.newConversation();
        return { error: jsonResponse(499, { error: { message: "client closed the request", type: "client_closed" } }) };
      }
      log.info(`Reply to ${label}: ${JSON.stringify(trunc(stream.fullText ?? "", 120))}`);
      if (stream.result?.value === "Throttled") {
        noteThrottled(stream.result, session.conversationId);
        drop(); // a throttled turn processed nothing
        log.info(`Upstream Throttled on ${label} (${stream.result.errorCode ?? "no errorCode"}) — 429, no retry`);
        return { error: throttledResponse(stream.result, route.backend) };
      }
      if (
        (stream.result && stream.result.value !== "Success") || turnFailed(stream) ||
        stream.messageType === "Disengaged" || stream.apology || stream.contentOrigin === "Apology" ||
        priorityAccessExhaustionOf(stream.result, stream.fullText)
      ) {
        log.info(`M365 didn't acknowledge ${label} of a long turn (${stream.result?.value ?? "no result"}${stream.messageType ? `, ${stream.messageType}` : ""})`);
        return { refused: stream, label };
      }
      // Each part adds a message: a count of 1 on a long delta's first part, or
      // on any later part, means M365 no longer holds what came before (§46 F125).
      if (checkLost && conversationLost(stream) && (i > 0 || !carriesHistory)) return "lost";
    }
    return null;
  }

  // `onDelta` (when provided) forwards each text delta to the caller AS IT ARRIVES,
  // for live incremental streaming. It's safe to forward without ever retracting:
  // runBuffered only retries on an EMPTY attempt (Disengaged, dead-agent, throttle)
  // or one stopped before any of it was forwarded (a lost conversation), so a
  // forwarded delta always belongs to the one attempt that produced the answer and
  // is never re-sent by a subsequent retry.
  // `forcing` marks produce()'s forcing and repair turns: if M365 turns out to have
  // lost the conversation, their instruction follows the whole history re-sent.
  async function runBuffered(
    onDelta?: (delta: string) => void,
    { forcing = false }: { forcing?: boolean } = {},
  ): Promise<{ fullText: string } | { error: Response }> {
    let agentRefreshed = false;
    let disengageRetried = false;
    let agentFallbackDone = false;
    let webSearchFallbackDone = false;
    let priorityFallbackDone = false;
    let internalErrorFreshRetried = false;
    let originalText = text;
    const forcingPrompt = forcing ? text : null;
    // Self-imposed pacing while the account is degraded (thread-rate throttle). A
    // no-op when healthy; during backoff it sleeps a jittered delay so we stop
    // starting fresh turns into the throttle, which ends by itself (§24 F58). This
    // replaced the old auto-reauth (H-R1), which didn't clear the throttle and raised our
    // detection profile. A single long pi thread never trips the trigger.
    if (chat || officeApp) await awaitDegradationBackoff();
    for (let attempt = 0; attempt <= MAX_RETRIES; attempt++) {
      // A <tool_response> the model writes after a real call is a stop sequence
      // (truncateAtFabricatedToolResponse), but the cut in produce() only runs
      // once M365 has finished the turn, and Sonnet 4.6 sometimes writes the rest
      // of the session after its call: minutes of invented output (45-69k chars),
      // long enough for pi's request timeout to fail the run (hypotheses §34). So
      // stop the turn once the invented tail runs past M365_EARLY_STOP_AFTER
      // chars (2,000 by default), the way a client's Stop does; the cut then keeps the head as
      // before. Not at the tag itself: M365 keeps the whole message in the
      // conversation, the model seems to follow a short tail as its plan, and
      // stopping at the tag cost Sonnet 4.6 (`claude-sonnet`, agent-less) 10%
      // more turns (§35 F89).
      // M365_NO_EARLY_STOP=1 waits for the turn to end instead.
      const earlyStop = hasTools && !envFlag("M365_NO_EARLY_STOP") ? new AbortController() : null;
      const stopAfter = earlyStopAfter();
      // An attempt that sends the whole history, in this one turn or in parts
      // ahead of it, opens the M365 conversation (or re-opens it). Not
      // `session.turnCount === 0`: a request that failed after its turn leaves a
      // count with nothing recorded as sent, so the next one sends the whole
      // history into that conversation, and refreshAgent() zeroes the count of a
      // conversation that goes on.
      const opening = wholePrompts.has(text) || (pendingParts.length > 0 && partsCarryHistory);
      if (opening) {
        // The longest turn that carries the history: M365 keeps a turn up to a size (§46 F125).
        conv.openingChars = pendingParts.reduce((n, p) => Math.max(n, p.length), text.length);
        conv.openingAnswered = false;
      }
      // A turn too long for M365 to keep: its parts go first, each a turn of its own.
      let refused: { refused: TurnStream; label: string } | null = null;
      if (pendingParts.length > 0) {
        const parts = pendingParts;
        const carriesHistory = partsCarryHistory;
        pendingParts = [];
        partsCarryHistory = false;
        const maxTurns = maxTurnParts();
        if (parts.length + 1 > maxTurns) {
          log.info(`A long turn needs ${parts.length + 1} M365 turns, over M365_MAX_TURN_PARTS (${maxTurns}) — 400`);
          return { error: tooManyPartsResponse(parts.length + 1, maxTurns) };
        }
        if (++partsSends > MAX_PARTS_SENDS) {
          log.info(`Not sending this long turn's ${parts.length} parts a third time — 502`);
          return { error: jsonResponse(502, { error: { message: "M365 Copilot failed this long conversation twice; its parts weren't sent a third time.", type: "upstream_error" } }) };
        }
        const sent = await sendParts(parts, carriesHistory, !historyResent);
        if (carriesHistory && sent !== "lost" && !(sent && "error" in sent)) partsWentUp = true;
        if (sent === "lost") {
          historyResent = true;
          if (opening || conv.openingAnswered) pool.noteUnkeptOpening(model, conv.openingChars);
          log.info(`M365 has lost this conversation's history (its longest turn was ${conv.openingChars} chars): re-sending the whole request in a fresh conversation`);
          session.newConversation();
          text = formatWhole(framingVariant, forcingPrompt);
          inputAttachments = attachmentUrls(body.messages);
          originalText = text;
          attempt--;
          continue;
        }
        if (sent && "error" in sent) return { error: sent.error };
        if (sent) refused = sent;
        else if (opening) conv.openingAnswered = true; // M365 took the history's parts
      }
      // Only a turn that carries the whole history itself needs nothing from
      // M365's memory. Any other turn, the last of a history sent in parts
      // included, relies on M365 still holding the conversation.
      const needsMemory = !refused && !wholePrompts.has(text);
      // Stops such a turn if M365 turns out to have lost the conversation
      // (below). Once the request has re-sent the history, a later turn runs as is.
      // On an agent that keeps a conversation in its session it doesn't: on
      // another session such a turn would open a conversation that has its text
      // alone (a note about the last reply, say), so it is stopped at a second
      // loss too, and the request ends there (below).
      const sessionBound = officeWorkflow?.conversationInSession === true;
      const lostStop = needsMemory && (!historyResent || sessionBound) ? new AbortController() : null;
      const signals = [opts.signal, earlyStop?.signal, lostStop?.signal].filter((s): s is AbortSignal => s !== undefined);
      const signal = signals.length <= 1 ? signals[0] : AbortSignal.any(signals);
      let forwarded = false; // some of this attempt's text has reached the client
      // An Office app's agent names the lost conversation with the turn's first
      // annotation, and its Claude entries send their reply in one piece at the end:
      // stopped here, the turn isn't answered without its history (and counted).
      const onConversationLost = lostStop ? () => { if (!forwarded) lostStop.abort(); } : undefined;
      // A part M365 didn't acknowledge stands for this attempt's turn: the final
      // turn isn't sent, and the checks below judge the part instead.
      let copilotStream: TurnStream;
      if (refused) {
        copilotStream = refused.refused;
      } else {
        try {
          // A turn on a model that an Office app's model contract refuses isn't sent, so it takes
          // nothing from the turn budget.
          if (!officeApp || !officeAgentRefuses(officeApp, model)) await waitForBudget();
          // Only attach the tool-calling agent when the request actually has tools.
          // The agent overrides `tone` (forces GPT-5), so tool-less requests must
          // skip it to reach the model the tone selects (e.g. Claude). See
          // ModelSession.run / docs H8.6.
          copilotStream = await session.run(text, model, signal, useToolAgent, inputAttachments, waitForBudget, { ...turnOptions, onReasoning: reasoningSink(), onConversationLost });
        } catch (err: any) {
          if (err instanceof TurnBudgetHold) return { error: turnBudgetHoldResponse(err) };
          return { error: jsonResponse(502, { error: { message: err.message, type: "upstream_error" } }) };
        }
      }

      let fullText = "";
      let tagAt = -1; // where the invented <tool_response> starts, once seen
      // Whether the prompt showed the synthetic `reply` tool: only then can a reply hold a tool block that
      // reads two ways (parseReply).
      const showsReplyTool = tools.shown !== tools.own;
      // Where the stop sequence starts in the reply so far, or -1.
      // A tool block that the count takes for a ```reply block's text is a call in
      // the reading without the reply tool (parseReply), and the tag after that call
      // is a stop sequence there. So the stop reads the reply that way too, and takes
      // the earlier of the two places. Read with the count alone, such a turn would
      // run to its end, where a request without the option is stopped at the tag: an
      // invented session of minutes, longer than a client's timeout (#65). The later
      // place can be the tag of a ```reply block that is still open. Once that block
      // closes, the place is the tag of the next one, so a session whose invented
      // results stand in such blocks would never be 2,000 characters past it. The
      // stopped reply is still read both ways: asked about where the handler can
      // ask, and read as without the tool elsewhere (hypotheses §69 F194).
      const stopSequenceAt = (sofar: string): number => {
        const at = fabricatedToolResponseAt(sofar, tools.own, tools.shown);
        if (!showsReplyTool) return at;
        const plain = fabricatedToolResponseAt(sofar, tools.own, tools.own);
        return at < 0 ? plain : plain < 0 ? at : Math.min(at, plain);
      };
      if (!refused) try {
        for await (const delta of copilotStream) {
          if (lostStop?.signal.aborted) continue;
          // M365 has lost this conversation (see below). On StreamHub its message
          // count arrives ahead of the reply, so the turn stops before any of a
          // reply written without context reaches the client.
          if (lostStop && !forwarded && conversationLost(copilotStream)) {
            lostStop.abort();
            continue;
          }
          fullText += delta;
          if (onDelta) {
            onDelta(delta);
            forwarded = true;
          }
          if (!earlyStop || earlyStop.signal.aborted) continue;
          // Measured on the stream's composed text, which has the heads that
          // arrive only as snapshots (#29) — a fence's opening line among them.
          const sofar = (copilotStream.fullText?.length ?? 0) > fullText.length ? copilotStream.fullText! : fullText;
          // Look for the tag only when this delta (or its seam with the last one) can hold it.
          if (tagAt < 0 && /<tool_/i.test(fullText.slice(Math.max(0, fullText.length - delta.length - 16)))) {
            tagAt = stopSequenceAt(sofar);
          }
          // With the reply tool, the tag is looked for once more in what has arrived
          // since. Where a ```reply block ends is counted over its bare fences, and
          // at the tag an answer that quotes a call and its result in a sample has
          // one of them: read then, the block has ended and the example is a call
          // ahead of the tag. Once the sample's closing fence is there, the tag is
          // inside the block for the handler's reading, and the turn continues when
          // the reading without the reply tool has no call ahead of the tag either
          // (hypotheses §69 F194).
          if (tagAt >= 0 && sofar.length - tagAt >= stopAfter && showsReplyTool) tagAt = stopSequenceAt(sofar);
          if (tagAt >= 0 && sofar.length - tagAt >= stopAfter) {
            log.info(`Model is writing its own <tool_response> after its call — stopping the turn ${sofar.length} chars in (tag at ${tagAt})`);
            earlyStop.abort();
          }
        }
        if (copilotStream.fullText && copilotStream.fullText.length > fullText.length) {
          fullText = copilotStream.fullText;
        }
      } catch (err: any) {
        // An Office app's agent that sent nothing for the turn has it sent again, and that waits for the budget too.
        if (err instanceof TurnBudgetHold) return { error: turnBudgetHoldResponse(err) };
        return { error: jsonResponse(502, { error: { message: err.message, type: "upstream_error" } }) };
      }

      // Image gen (§14): the picture arrives on a GraphicArt frame, usually with NO
      // chat text — so an image turn looks empty to the checks below and would burn
      // a retry. Render the image(s) into the response instead, and (for streaming)
      // emit the markdown as a trailing delta so the client isn't left with nothing.
      // A part's images are no answer.
      const images = refused ? [] : copilotStream.images ?? [];
      if (images.length > 0) {
        const imageMd = await renderImagesMarkdown(images, hasTools ? { kind: "file", dir: chatImageDir() } : { kind: "inline" });
        if (imageMd) {
          const addition = fullText.length > 0 ? `\n\n${imageMd}` : imageMd;
          fullText += addition;
          onDelta?.(addition);   // stream the appended markdown (text deltas already sent)
        }
      }

      lastThrottle = copilotStream.throttle;
      lastContentOrigin = copilotStream.contentOrigin;
      lastMessageType = copilotStream.messageType;
      lastScores = copilotStream.scores;
      lastTurnCount = copilotStream.turnCount;
      lastMetering = copilotStream.metering;
      if (!refused && typeof copilotStream.credits === "number") {
        requestCredits = Math.round(((requestCredits ?? 0) + copilotStream.credits) * 1e6) / 1e6;
      }
      // The classifier scores reach clients only as `usage` extension fields,
      // which a gateway drops; experiments read them from the debug log instead.
      if (lastScores && Object.keys(lastScores).length > 0) {
        log.info(`Turn scores: ${Object.entries(lastScores).map(([k, v]) => `${k}=${v}`).join(" ")}${lastMessageType ? ` (${lastMessageType})` : ""}, cid=${session.conversationId}`);
      }
      // The chain of thought says why a model refused a framing (API doc §6).
      if (!refused && copilotStream.reasoning) {
        log.info(`Chain of thought (${copilotStream.reasoning.length} chars): ${JSON.stringify(trunc(copilotStream.reasoning, 400))}`);
      }

      // No text at all: the dead agent route's signature (below), unlike a failed
      // turn, which carries M365's canned apology.
      const empty = !copilotStream.hasContent && fullText.length === 0;
      // A failed turn's canned apology is no answer: below it counts as an empty
      // `InternalError`, which is re-sent in a fresh conversation, and isn't
      // returned as the model's reply.
      // Nor is what an Office app's agent had sent of a reply that a policy then ended:
      // the session removes that text (core office-agent.ts), and so does this.
      const withdrawn = !!officeApp && copilotStream.result?.value === "Disengaged" && !empty;
      const failed = turnFailed(copilotStream) || withdrawn;
      if (failed) {
        const how = officeApp ? [copilotStream.result?.value, copilotStream.result?.errorCode].filter(Boolean).join(", ") : "InternalError, turnState Failed";
        log.info(`Turn failed (${how}): ${JSON.stringify(trunc(fullText, 120))} is not an answer`);
        // What already reached the client can't be taken back, and a retry would add to it.
        if (liveGate?.released()) {
          return { error: jsonResponse(502, { error: { message: `${officeApp ? backendName(route.backend) : "M365 Copilot"} failed this turn after part of its reply had streamed (${how}).`, type: withdrawn ? "disengaged" : "upstream_error" } }) };
        }
        liveGate?.discard(); // so the retry's answer streams live
        fullText = "";
      }
      // A part's reply is never the answer.
      const answered = !refused && !failed && !empty;

      // M365 SAYS when it throttles: the final item's result is `Throttled` /
      // `PerUserThrottled` (#35). Checked BEFORE the content check so
      // an apology that ever arrives as content can't pass for an answer. This
      // used to fall through to the empty-reply path below — two "quick retries"
      // straight back into the throttle, then a 502 blaming a content filter.
      // Fail fast with a 429 instead, and count it toward the degradation backoff.
      if (copilotStream.result?.value === "Throttled") {
        noteThrottled(copilotStream.result, convId);
        log.info(`Upstream Throttled (${copilotStream.result.errorCode ?? "no errorCode"}) — 429, no retry`);
        return { error: throttledResponse(copilotStream.result, route.backend) };
      }

      // An Office app's agent refused the turn, which M365 bills by Copilot credits
      // that the account can't pay with or has used up (core office-agent.ts). Sent
      // again, the turn is refused again: a 403.
      if (officeApp && copilotStream.result?.value === "Forbidden") {
        log.info(`${route.requested} refused (${copilotStream.result.errorCode ?? "Forbidden"}) — 403, no retry`);
        return { error: forbiddenResponse(copilotStream.result, route) };
      }

      // An agent-less turn carries the Bing plugin, and on some accounts that
      // alone pushes a tone over its input limit: GPT-6 and GPT-5.5 Think Deeper
      // refuse a one-line prompt with it and serve without it (§40). Remember
      // that for the process, and re-send the WHOLE request without the plugin
      // in a fresh conversation. At most once per request: a prompt that's
      // really too long then fails fast below.
      if (
        chat && !webSearchFallbackDone && !useToolAgent && toneUsesWebSearch(tone) &&
        copilotStream.result?.value === "InvalidRequest" &&
        copilotStream.result.errorCode === "InputTokenLimitExceeded"
      ) {
        webSearchFallbackDone = true;
        noteWebSearchOverflow(tone);
        session.newConversation();
        text = formatWhole();
        inputAttachments = attachmentUrls(body.messages);
        originalText = text;
        log.info(`${tone} refused the prompt with the Bing plugin attached (InputTokenLimitExceeded) — re-sending without it in a fresh conversation`);
        attempt--;
        continue;
      }

      // M365 rejects a prompt over the model's input limit outright: no content,
      // `result: InvalidRequest (InputTokenLimitExceeded)`. GPT-6.1 Sol did on every
      // Codex first turn, whose ~40k-character instructions Sonnet takes (§39).
      // Any retry re-sends the same prompt, so fail fast and say what to cut.
      if (copilotStream.result?.value === "InvalidRequest") {
        noteOutcome(false, convId);
        // The agent runtime keeps a refused message in the conversation, where it
        // would refuse the client's compacted retry too: start afresh.
        if (!chat) {
          session.newConversation();
          conv.sentMessageCount = 0;
          conv.lastReply = null;
        }
        log.info(`Upstream InvalidRequest (${copilotStream.result.errorCode ?? "no errorCode"}), prompt ${text.length} chars — 400, no retry`);
        return { error: invalidRequestResponse(copilotStream.result, model, text.length) };
      }

      // M365 has lost this conversation's history: on a turn that relies on it
      // (a follow-up, or the last of a history sent in parts) it counts the
      // message as the conversation's first. It does that after answering an
      // opening turn too long to keep: it kept a 420k-character opening and
      // dropped a 540k one, and the turn after a dropped opening had no context
      // (§46 F125). This reply was written without context, so re-send the WHOLE
      // request in a fresh conversation, once per request, with a forcing turn's
      // instruction after it. A long answered opening that was lost also teaches
      // the pool a size limit for this model: histories are then sent in parts
      // cut under it (turnLimit), and one that opened past it is replayed.
      // If the reply has already streamed (plain text, the count arriving after
      // it), the next request replays instead.
      if (needsMemory && !historyResent && conversationLost(copilotStream)) {
        historyResent = true;
        // Chathub keeps a turn up to a size; an Office app's agent hasn't been seen to lose a turn for its size.
        if (chat && conv.openingAnswered) pool.noteUnkeptOpening(model, conv.openingChars);
        if (forwarded) {
          conv.replayNext = true;
          log.info(`M365 has lost this conversation's history (it opened with ${conv.openingChars} chars); the reply has already streamed, so the next request replays the whole history`);
        } else {
          log.info(`M365 has lost this conversation's history (it opened with ${conv.openingChars} chars): re-sending the whole request in a fresh conversation`);
          session.newConversation();
          text = formatWhole(framingVariant, forcingPrompt);
          inputAttachments = attachmentUrls(body.messages);
          originalText = text;
          attempt--;
          continue;
        }
      } else if (needsMemory && sessionBound && conversationLost(copilotStream)) {
        // A second loss in one request, on an agent that keeps a conversation in its session: the history has
        // gone again once already. The request ends, with the reply that has streamed or else with a 502, and
        // the next one sends the history in a new conversation.
        if (forwarded) {
          conv.replayNext = true;
          log.info(`${officeApp!.name}'s agent has lost this conversation a second time in one request; the reply has already streamed, so the next request replays the whole history`);
        } else {
          log.info(`${officeApp!.name}'s agent has lost this conversation a second time in one request — 502; the next request sends the history again`);
          session.newConversation();
          conv.sentMessageCount = 0;
          conv.lastReply = null;
          return { error: conversationLostResponse(officeApp!) };
        }
      }

      // A tone whose agent route serves only on a premium account came back as
      // the dead route (`InternalError`, no content): assume the account isn't
      // premium. Remember that for the process, and re-send the WHOLE request
      // agent-less in a fresh conversation — the dead turn processed nothing, and
      // a delta would have no context. Free retry, at most once per request; the
      // next request on this tone goes agent-less from the start. Never under
      // M365_FORCE_AGENT=1, which asked for the agent regardless.
      // A non-premium account got the dead route in October; M365 now refuses it
      // these tones by licence (§49 F146, #237), which isn't read here (#155).
      // A premium account produces the identical wire state as a one-off
      // transient (§23), so once the agent has answered for this tone the
      // InternalError falls through to the ordinary empty-reply handling below
      // instead (isAgentRouteAlive).
      if (
        useToolAgent && !agentFallbackDone &&
        PREMIUM_ONLY_AGENT_TONES.has(tone) &&
        !isAgentRouteAlive(tone) &&
        optionalEnvFlag("M365_FORCE_AGENT") !== true &&
        copilotStream.result?.value === "InternalError" &&
        empty
      ) {
        agentFallbackDone = true;
        noteAgentRouteDead(tone);
        useToolAgent = false;
        session.newConversation();
        text = formatWhole();
        inputAttachments = attachmentUrls(body.messages);
        originalText = text;
        log.info(`Agent route dead for ${tone} (InternalError) — re-sending agent-less with '${framingVariant}' framing in a fresh conversation`);
        attempt--;
        continue;
      }

      // An Office app's agent says that an allowance is used up in the turn's
      // result alone (a model selection it adjusted, or its model contract: core
      // office-agent.ts), so the reply's text isn't read for it. A 429, and
      // remembered, so the next requests are answered without a turn until the reset.
      const officeExhausted = officeApp ? priorityAccessExhaustionOf(copilotStream.result, null) : null;
      if (officeApp && officeExhausted) {
        noteOfficeAgentUsedUp(officeApp, model, officeExhausted);
        log.info(`${officeApp.name}'s allowance for ${model} is used up (${officeExhausted.window}) — resets ${officeExhausted.resetsAt.toISOString()}`);
        return { error: officeAllowanceResponse(officeApp, officeExhausted, model) };
      }

      // A priority-access cap (Opus 5.5, Sonnet 5.5) arrives as a turn whose
      // text is a refusal ("You've used your available priority access…") and
      // whose final result is `OutOfCredits` (§24 F55). Left alone, the client
      // would receive a refusal dressed as an answer — the same hazard class as
      // the image-quota text (§14 H14.4). Surface it as a 429 with the reset
      // time instead, or, when the budget's fallback model is set
      // (M365_OPUS_FALLBACK_MODEL / M365_SONNET_FALLBACK_MODEL), re-send the
      // whole request to that model in a fresh conversation (issue #18). Either
      // way remember it, so the next requests don't spend M365 turns on
      // refusals until the reset.
      // A part M365 refused carries its refusal text on the part's own stream.
      const exhausted = chat && priorityAccessExhaustionOf(copilotStream.result, refused ? copilotStream.fullText : fullText);
      if (exhausted) {
        const budget = meteredBudgetOf(model);
        if (exhausted.scope === "account") notePriorityAccessExhausted(DAILY_TURN_LIMIT_KEY, exhausted);
        else if (budget || copilotStream.result?.value === "OutOfCredits") notePriorityAccessExhausted(budget ?? model, exhausted);
        const fallback = budget && !priorityFallbackDone && exhausted.scope !== "account" ? priorityAccessFallbackModel(budget) : null;
        if (fallback) {
          priorityFallbackDone = true;
          log.info(`Priority access exhausted (${exhausted.window}) — re-sending to ${fallback} (${PRIORITY_ACCESS_FALLBACK_ENV[budget!]}) in a fresh conversation`);
          model = fallback;
          tone = getToneForModel(model);
          framingVariant = currentFramingVariant(defaultFramingForModel(model));
          useToolAgent = requestUsesAgent(model, !!hasTools);
          session.newConversation();
          text = formatWhole();
          inputAttachments = attachmentUrls(body.messages);
          originalText = text;
          attempt--;
          continue;
        }
        noteOutcome(false, convId); // an answer, not a throttle
        log.info(`Priority access exhausted (${exhausted.window}) — resets ${exhausted.resetsAt.toISOString()}`);
        return { error: priorityAccessResponse(exhausted, model) };
      }

      // M365's prompt filter can answer with a canned apology instead of a
      // Disengaged message: contentOrigin "Apology", "Sorry, it looks like I can't
      // chat about this. Let's try a different topic." GPT-5.6 Think Deeper did on
      // a benign Codex edit task (§39). It is F22's refusal with text, and it
      // reached the client as the model's answer. The final item restates that
      // message under another origin, so read the turn's sticky `apology` flag.
      // Retry it like a Disengage, once, in a fresh conversation; a second apology
      // goes through as before. Tool requests only: they're buffered, so nothing
      // has been streamed yet.
      if (
        (copilotStream.apology || copilotStream.contentOrigin === "Apology") &&
        hasTools && !disengageRetried && !envFlag("M365_NO_DISENGAGE_RETRY")
      ) {
        disengageRetried = true;
        session.newConversation();
        const retryVariant = transcriptStyleForVariant(framingVariant).framingTag === "system" ? "softened" : framingVariant;
        text = formatWhole(retryVariant);
        inputAttachments = attachmentUrls(body.messages);
        log.info(`Upstream Apology (prompt filter) — retrying once with '${retryVariant}' framing in a fresh conversation (F22)`);
        attempt--; // free retry; bounded — disengageRetried flips once
        continue;
      }

      if (answered) {
        noteAnswered(convId); // clean response → degradation has lifted
        if (useToolAgent) noteAgentRouteAlive(tone); // the agent route answered on this account
        if (opening) conv.openingAnswered = true;
        conv.servedModel = model;
        inputAttachments = []; // on the server now: a forcing retry in this conversation needn't resend them
        return { fullText };
      }

      // Disengaged is a deliberate safety refusal, NOT a transient empty. Retrying
      // it with "Please continue." just disengages again and burns the 600-msg
      // quota (observed: 5 wasted messages in one turn). Fail fast with a clear
      // signal instead. Commonly fires when a heavy tool prompt is paired with a
      // non-default model/agent (e.g. a Claude tone + the declarative agent).
      if (copilotStream.messageType === "Disengaged") {
        // F22: the default framing's override-shape language occasionally trips Azure
        // Prompt Shields (jailbreak classifier) on benign requests (e.g. "replace X
        // with Y, leave everything else unchanged"). Retry ONCE with the low-override
        // `softened` framing in a FRESH conversation (a Disengaged conversation stays
        // Disengaged). Drops the worst-case disengage ~100%→~4%. Off via
        // M365_NO_DISENGAGE_RETRY.
        if (hasTools && !disengageRetried && !envFlag("M365_NO_DISENGAGE_RETRY")) {
          disengageRetried = true;
          session.newConversation();
          // `softened` is the low-override twin of the `<system>`-tagged framings.
          // A variant that deliberately avoids `<system>` tags (Claude Sonnet's
          // `relay`) keeps itself: swapping to `softened` would reintroduce
          // exactly the tag that model reads as a forged system prompt.
          const retryVariant = transcriptStyleForVariant(framingVariant).framingTag === "system" ? "softened" : framingVariant;
          text = formatWhole(retryVariant);
          inputAttachments = attachmentUrls(body.messages);
          log.info(`Upstream Disengaged — retrying once with '${retryVariant}' framing in a fresh conversation (F22)`);
          attempt--; // free retry; bounded — disengageRetried flips once
          continue;
        }
        log.info("Upstream Disengaged — failing fast (no retry) to preserve quota");
        if (officeApp) return { error: officeAgentRefusedResponse(route.backend, copilotStream.result) };
        return {
          error: jsonResponse(502, {
            error: {
              message: "M365 Copilot disengaged from this request (its safety filter declined to answer). Common causes: too many tools, jailbreak-shaped instructions, or pairing a non-default model with the tool agent. Reduce the toolset or use the default model.",
              type: "disengaged",
            },
          }),
        };
      }

      // An Office app's agent ends a turn longer than its model reads with its
      // one generic failure, and a turn sent again fails again: as the proxy sends
      // them, Word's `Auto` answered 1.6M characters and failed 1.7M, and `GPT6-sol`,
      // `GPT56` and `GPT55` answered 2.2M and failed 2.3M (docs/hypotheses.md §78 F234).
      // For a turn long enough for its length to be the reason, a 400 that a
      // client compacts on, in place of two failed turns and a 502 it sends again.
      // PowerPoint's agent names the reason itself (`error_llm_prompt_too_long`, which ended turns of 1.8M characters
      // on `Sonnet55`, `Sonnet56`, `Opus55Med` and `Auto`, §85 F267): that one is a 400 at any length, since the
      // conversation before the turn can count too. So is the session's refusal of a signal that is too large for it
      // (3.0M characters).
      if (officeApp && !answered && (isOfficeAgentPromptTooLong(copilotStream.result) || (isOfficeAgentFailure(copilotStream.result) && text.length >= OFFICE_AGENT_LONG_TURN_CHARS))) {
        log.info(`${backendName(route.backend)} failed a turn of ${text.length} chars (${copilotStream.result?.errorCode}) — 400 context_length_exceeded, no retry`);
        return { error: officeAgentTooLongResponse(route, text.length, copilotStream.result) };
      }

      // A content-less `InternalError` is a turn M365 dropped, and the
      // conversation it happened in tends to stay dropped: "Please continue."
      // into it came back `InternalError` again in 9 of 18 retries, against
      // 28 of 89 turns overall (Gpt_6_Sol_Reasoning on a non-premium account,
      // T3 Code driving Claude Code, 2026-10-14). The turn processed nothing,
      // so a "continue" has nothing to continue from either: re-send the
      // WHOLE request once in a fresh conversation instead. Not a free retry: it
      // spends an attempt, so a tone that fails every time still ends at the
      // premium-only / empty-response handling below. A premium-only model's
      // InternalError is deterministic (§24), so it skips straight there.
      if (
        !internalErrorFreshRetried &&
        copilotStream.result?.value === "InternalError" &&
        !answered &&
        !(chat && isPremiumOnlyModel(model)) &&
        attempt < MAX_RETRIES
      ) {
        internalErrorFreshRetried = true;
        session.newConversation();
        text = formatWhole();
        inputAttachments = attachmentUrls(body.messages);
        originalText = text;
        log.info(`Upstream InternalError — re-sending the whole request in a fresh conversation (attempt ${attempt + 1}/${MAX_RETRIES})`);
        await new Promise(r => setTimeout(r, SHORT_RETRY_DELAY_MS));
        continue;
      }

      // A turn that failed again after its fresh re-send: for GPT-6.x usually a
      // prompt over its input limit (§47 F128), which no "continue" fixes. Not a
      // throttle, so it doesn't feed the degradation backoff.
      if (failed && internalErrorFreshRetried) {
        noteOutcome(false, convId);
        log.info("Turn failed again after a fresh re-send — 502, no more retries");
        const failure = chat
          ? "M365 Copilot failed this turn twice (InternalError, turnState Failed). For GPT-6.x that is usually a prompt over its input limit (about 272k tokens): compact the conversation."
          : `${backendName(route.backend)} failed this turn twice (${copilotStream.result?.errorCode ?? "no error code"}${copilotStream.result?.message ? `: ${copilotStream.result.message}` : ""}).`;
        return { error: jsonResponse(502, { error: { message: failure, type: "upstream_error" } }) };
      }

      // A scenario the account isn't licensed for: M365 ends the turn `Success`
      // with nothing but a progress line, and does the same to every retry.
      // Before #150 this went down the empty-reply path below: the prompt sent
      // again and a "Please continue.", a 502 that blamed a content filter, and
      // the empties counted as the thread-rate throttle (degradation backoff).
      // Agent-less turns only: an agent's empty reply keeps the deleted-agent
      // recovery below. Not counted toward the backoff: it isn't a throttle.
      const routing = chat ? getTurnRouting(model) : null;
      // Claude and GPT-6.x have their own licence refusals. Retry their empty turns (#215).
      if (routing && !useToolAgent && routing.scenario !== INCLUDED_SCENARIO &&
          !/^(?:Claude_|Gpt_6\d*_)/i.test(tone) && progressOnlyTurn(copilotStream)) {
        log.info(`${model} got no answer under ${routing.scenario} (${routing.transport}): a progress message and nothing else — 502, no retry (#150)`);
        return { error: scenarioNotServedResponse(model, routing) };
      }

      // A part M365 didn't acknowledge, and none of the above recovers it. It
      // can't be continued: the conversation holds part of a turn (failedRequest).
      if (refused) {
        partsWentUp = true;
        const why = `${copilotStream.result?.value ?? "no result"}${copilotStream.messageType ? `, ${copilotStream.messageType}` : ""}`;
        log.info(`M365 didn't acknowledge ${refused.label} of a long turn (${why}) — 502`);
        return { error: jsonResponse(502, { error: { message: `M365 Copilot didn't acknowledge ${refused.label} of this long conversation (${why}).`, type: "upstream_error" } }) };
      }

      // Empty response. Only an at-limit throttle warrants treating this as rate
      // limiting; otherwise it's a different failure (content filter, an invalid
      // agent/session, a transient upstream error) where a long escalating
      // backoff is futile and reads as a silent hang. Fail fast after a couple of
      // quick retries instead.
      const t = copilotStream.throttle;
      if (t && t.current >= t.max) {
        return { error: rateLimitResponse(t) };
      }
      // An Office app's agent can end a turn `Success` without reply text, when the
      // model wrote its reply into its reasoning: Word's GPT-5.6 and GPT-6.2 Sol did so
      // with the tool block that a request asks for, and so did `Auto` on a non-premium
      // account (docs/hypotheses.md §78 F240). The reasoning isn't used as the reply: the
      // server replaces each run of spaces in it by one space, and a path by "internal
      // artifact", so a script there isn't the one that the model wrote. The conversation
      // has the turn, so the model is asked there to send its reply again, once a
      // request. After a 502 the client's own retry would send the whole history in a
      // new conversation.
      if (officeApp) {
        if (!replyAskedAgain && copilotStream.result?.value === "Success") {
          replyAskedAgain = true;
          log.info(`${backendName(route.backend)} ended the turn without reply text (${copilotStream.reasoning ? `${copilotStream.reasoning.length} chars of reasoning` : "no reasoning"}) — asking once for the reply`);
          text = NO_REPLY_NOTE;
          inputAttachments = []; // the turn before had them
          attempt--;
          continue;
        }
        log.info(`${backendName(route.backend)} ended the turn without reply text${replyAskedAgain ? " again" : ""} (${copilotStream.result?.value ?? "no result"}) — 502`);
        return { error: officeAgentEmptyResponse(route.backend, copilotStream.result, replyAskedAgain) };
      }
      // On the agent runtime an empty reply isn't Chat's transient: its own agent
      // worked in its cloud workspace instead of answering (Code's does, Nov 19),
      // and each "Please continue." re-ran a minutes-long, credit-charged turn
      // that came back empty again. Say so instead.
      if (!chat) {
        log.info(`Agent runtime (${route.backend}) turn had no reply text (${copilotStream.agentToolCalls ?? 0} tool calls of its own) — 502, no retry`);
        return { error: runtimeEmptyResponse(route.backend, copilotStream.agentToolCalls ?? 0) };
      }
      if (attempt < MAX_RETRIES) {
        // A dead/deleted agent returns an instant empty reply (throttle: null).
        // Re-resolve the agent once before retrying so a long-lived host
        // self-heals from the deleted-agent trap instead of looping on empties.
        // Only when this turn carried the agent: for an agent-less one the
        // re-check cost a Power Platform round trip, and the agent ID it
        // returned counted as a change, so the whole prompt went again (#150).
        if (!agentRefreshed && useToolAgent) {
          agentRefreshed = true;
          const agentChanged = await session.refreshAgent();
          if (agentChanged) {
            // The cached agent was stale/deleted and has been re-resolved.
            // Resend the original prompt to the fresh agent — a bare "continue"
            // would have no context since the dead agent processed nothing.
            log.info("Agent re-resolved after empty reply, resending original prompt");
            text = originalText;
            await new Promise(r => setTimeout(r, SHORT_RETRY_DELAY_MS));
            continue;
          }
        }
        log.info(`Empty upstream response, quick retry in ${SHORT_RETRY_DELAY_MS / 1000}s (attempt ${attempt + 1}/${MAX_RETRIES})`);
        await new Promise(r => setTimeout(r, SHORT_RETRY_DELAY_MS));
        text = "Please continue."; // M365 already has context
      } else {
        // A model served only on a premium account, on a non-premium one (Opus
        // 4.8: BotConnection, `InternalError`, every time, with the agent and
        // without — §24, §36; M365 now sends a licence refusal instead, §72 F209,
        // which isn't read here, #155). Not a throttle, so it doesn't feed the
        // degradation backoff; say what it is instead of "empty response".
        if (chat && isPremiumOnlyModel(model) && copilotStream.result?.value === "InternalError") {
          log.info(`${model}: InternalError on every attempt — premium-only model on a non-premium account?`);
          return { error: premiumOnlyModelResponse(model) };
        }
        // Final empty after retries, and not an at-limit (per-conversation) cap:
        // this is the thread-rate throttle signature (F13). Feed the degradation-
        // backoff policy — once empties span enough distinct conversations it paces
        // subsequent turns (H-R1). Never blocks this request.
        noteOutcome(true, convId);
        return { error: emptyResponseResponse(t) };
      }
    }
    noteOutcome(true, convId);
    return { error: emptyResponseResponse(null) };
  }

  // Produce the final turn result as DATA (not a Response), so the same logic
  // renders as either JSON (non-stream) or an early-flushed SSE stream (stream).
  // For streaming we return the SSE stream FIRST and run produce() INSIDE it, so the
  // client gets HTTP 200 + a role chunk + heartbeats immediately instead of waiting
  // out the whole (up to ~160s) M365 turn and risking a read-timeout.
  type Produced =
    | { kind: "error"; resp: Response }
    | { kind: "text"; text: string; measured?: string }
    | { kind: "tools"; toolCalls: ReturnType<typeof parseToolCalls>["toolCalls"]; narration?: string | null };

  // `onDelta` streams text to the client live (non-tool path only — see produce's
  // caller). Tool mode ignores it: the raw text is parsed for tool-call fences and
  // can't be shown verbatim, so it stays fully buffered.
  async function produce(onDelta?: (delta: string) => void): Promise<Produced> {
  if (run) {
    // M365 never saw the write; the next delta starts at the run's result.
    conv.sentMessageCount = body.messages.length;
    return { kind: "tools", toolCalls: [run] };
  }
  // A request that fails after a history's parts went up leaves M365 holding a
  // history it never recorded as sent; the client's retry would put a second
  // copy into the same conversation. Start the next request afresh instead.
  const failedRequest = (resp: Response): Produced => {
    if (partsWentUp) {
      session.newConversation();
      conv.sentMessageCount = 0;
      conv.lastReply = null;
    }
    return { kind: "error", resp };
  };
  // When tools are present, buffer full response to detect tool calls
  if (hasTools) {
    // A <tool_response> the model wrote itself is a stop sequence: everything
    // after it is an invented result (see truncateAtFabricatedToolResponse).
    // `cutFabricated` reflects the attempt whose text is finally used.
    let cutFabricated = false;
    const stopAtFabricatedResult = (raw: string): string => {
      const cut = truncateAtFabricatedToolResponse(raw, tools.own, tools.shown);
      cutFabricated = cut !== raw;
      if (cutFabricated) log.info(`Model wrote its own <tool_response> — cut ${raw.length - cut.length} fabricated chars (stop sequence)`);
      return cut;
    };
    const result = await runBuffered();
    if ("error" in result) return failedRequest(result.error);
    conv.sentMessageCount = body.messages.length;
    // An upstream reply after the cut, as parseReply reads it. When parseReply read it as
    // without the synthetic tool, the cut is that reading's.
    const readReply = (upstream: string, canAsk = false): ReadReply & { raw: string } => {
      const raw = stopAtFabricatedResult(upstream);
      const reply = parseReply(raw, tools, canAsk, upstream);
      if (reply.plainCut !== null) cutFabricated = reply.plainCut;
      else if (reply.tagAfterCall) cutFabricated = true;
      return { ...reply, raw };
    };
    const first = readReply(result.fullText, !envFlag("M365_NO_FENCE_RETRY"));
    const raw = first.raw;
    log.debug("Raw response (tool mode):", trunc(raw, 1000));
    let { parsed, judged, text: fullText, measured, outside, acted, leftOut, lineOf, twoWays } = first;
    // The reply that answered the client, as the model wrote it, for what the
    // model says beside its call (toolTurnNarration): a re-ask's answer talks to
    // the proxy, not the user. `saidAhead` is that reply's text ahead of its own
    // first call, when it holds a ```reply block and a call that was read (parseReply).
    let saidIn = raw;
    let saidAhead = first.ahead;
    // Set when a call of the first reply is passed on after the model answered the
    // proxy's question about another tool block without a call (executedOnlyFirstNote).
    let afterQuestion = false;
    log.info(`Parse result: hasToolCalls=${parsed.hasToolCalls}, count=${parsed.toolCalls.length}`);

    // The reply tried to call a tool, but the call couldn't be read: ask for it
    // once more, saying what was wrong, before any give-up handling (§51 F152).
    // Transport/filter retries (Bing overflow, Apology, Disengaged) already ran
    // inside runBuffered above; the forcing retry below is skipped after this
    // re-ask, while strippedTypeMember still guards any PowerShell call it
    // returns. Off with M365_NO_FENCE_RETRY=1. The check reads the reply without
    // its ```reply blocks that closed (`outside`), and gets the reply as written
    // too: a one-line fence is asked about only when the reply holds nothing
    // else, and beside a block it is inline code, as beside prose (§69 F194).
    // For an answer in the JSON form of the synthetic tool the check reads the answer's text, and
    // the text ahead of the block that it names is what the model wrote ahead of that block. The
    // reply as written is one JSON object, which would go out whole as the text beside the call.
    const unread = twoWays || parsed.hasToolCalls || envFlag("M365_NO_FENCE_RETRY") ? null : unreadableToolCall(outside, body.tools, raw);
    // Use the damaged block's position, since an earlier fence may just be
    // an example. Only slice where the offsets refer to the user's text:
    // removing synthetic reply blocks can leave the visible prose elsewhere.
    const unreadable: Asked | null = twoWays ?? (unread && (first.jsonAnswer || outside === raw)
      ? { ...unread, ahead: outside.slice(0, Math.max(0, unreadableToolCallAt(outside, body.tools, raw))) }
      : unread);
    if (unreadable) {
      log.info(`A \`\`\`${unreadable.name} call couldn't be read (${unreadable.reason}) — asking for it again`);
      text = unreadableCallPrompt(unreadable);
      // The answer's chain of thought is held until the answer has been read (below).
      heldReasoning = [];
      const askedIn = session.conversationId;
      const retry = await runBuffered(undefined, { forcing: true });
      if ("error" in retry) {
        releaseReasoning(false);
        return failedRequest(retry.error);
      }
      conv.sentMessageCount = body.messages.length;
      const firstCut = cutFabricated;
      const reread = readReply(retry.fullText);
      const answer = reread.raw;
      log.info(`After asking again: hasToolCalls=${reread.parsed.hasToolCalls}, count=${reread.parsed.toolCalls.length}`);
      log.debug("Answer to the re-ask:", trunc(answer, 1000));
      // The question's turn can end in another conversation than the one that holds
      // the first reply: runBuffered re-sends the whole request in a fresh one after
      // a Disengaged turn, an apology, a failed turn or a lost history. A call that
      // the first reply had beside the block in question is then not passed on: its
      // result would go to a conversation that never made that call. The fresh
      // conversation's reply is the model's reply to the request (§69 F194).
      // Even if the first reply had no readable call, its text belongs to
      // the old conversation and must not replace or introduce the new reply.
      const moved = session.conversationId !== askedIn;
      releaseReasoning(reread.parsed.hasToolCalls || moved);
      if (reread.parsed.hasToolCalls && !moved) {
        // The call is the answer's. For a block that read two ways, the text
        // ahead of that block in the first reply is known (parseReply). Otherwise
        // toolTurnNarration uses the known prefix or looks for the block itself.
        // When the answer sends the call that the first reply itself had beside
        // the block in question, the text ahead of that call stays.
        const sameCall = (a: ParsedToolCall, b: ParsedToolCall): boolean => a.function.name === b.function.name && a.function.arguments === b.function.arguments;
        // With M365_ALLOW_MULTI_TOOL the question can be about a later call of the
        // reply. The calls ahead of it read one way, and they go out ahead of the
        // answer's calls, in the first reply's order and each once: the question
        // said that nothing had run, so the model may send them again, some of them,
        // or the block in question alone. With the answer's calls alone, a call that
        // both readings pass on would be left out, and with the answer's copy of an
        // earlier call after a later one, `cp a.txt build/` would run ahead of
        // `mkdir -p build`.
        const agreed = unreadable.agreed ?? [];
        const own = parsed.toolCalls[0];
        if (agreed.length === 0 && !(own && sameCall(own, reread.parsed.toolCalls[0]))) saidAhead = unreadable.ahead ?? null;
        ({ parsed, judged, text: fullText, measured, acted, leftOut, lineOf } = reread);
        if (agreed.length > 0) parsed = { ...parsed, toolCalls: [...agreed, ...parsed.toolCalls.filter((again) => !agreed.some((call) => sameCall(call, again)))] };
      } else if (moved) {
        log.info("The question's turn was re-sent in a fresh conversation — passing on that conversation's reply");
        saidIn = reread.raw;
        saidAhead = reread.ahead;
        ({ parsed, judged, text: fullText, measured, acted, leftOut, lineOf } = reread);
      } else {
        // An answer without a call replies to the note ("That `bash` block was part
        // of the README text…"), which the client never saw, and its chain of
        // thought is about the note too ("the harness note in the user turn says…"):
        // the client gets the first reply and neither of them, as it would have
        // without the re-ask (§68 F190).
        cutFabricated = firstCut;
        if (parsed.hasToolCalls && unreadable.keeps === false) {
          // The reading without the reply tool has another tool block ahead of the first
          // reply's call, beside the one that the model has now declined. The count took
          // that one into a ```reply block too, and the question was about one block: the
          // call is not passed on, and the reply goes out as text (§69 F194).
          log.info("The answer to the re-ask has no call, and the first reply's call follows another tool block that reads two ways — passing on the first reply as text");
          // The reply has calls, so the check for a remote artifact in place of a call is not for it.
          const said = unwrapReplyBlocks(raw, tools.own, tools.shown);
          parsed = { hasToolCalls: false, toolCalls: [], textContent: null };
          judged = said;
          fullText = said;
          measured = raw;
        } else {
          afterQuestion = parsed.hasToolCalls;
          log.info(`The answer to the re-ask has no call — passing on the first reply${afterQuestion ? ", with the call that it had beside the block in question" : ""}`);
        }
      }
    }

    // Salvage stochastic turn-1 confabulation: M365's chat model sometimes claims it
    // "can't access the files / commands return no output" and asks the user to paste
    // them, WITHOUT calling a tool — even though the environment is real (the bench +
    // pi both reproduce this). Re-prompt forcefully in the SAME conversation (one
    // thread, cheap). Disable with M365_NO_CONFAB_RETRY; tune count with M365_CONFAB_RETRIES.
    const maxConfabRetries = envFlag("M365_NO_CONFAB_RETRY")
      ? 0
      : Number(process.env.M365_CONFAB_RETRIES ?? 1);
    // The model never actually acted if no assistant turn in the history carried a
    // tool call. Used to gate the hallucinated-completion retry (a model that did
    // real work called at least one tool), keeping false positives near zero.
    const everActed = (body.messages ?? []).some(
      (m) => m.role === "assistant" && Array.isArray(m.tool_calls) && m.tool_calls.length > 0,
    );
    // Not after asking again: the model was just told it could reply without the
    // call, and a forcing retry would override the answer it gave to that.
    for (let attempt = 0; attempt < (unreadable ? 0 : maxConfabRetries) && !parsed.hasToolCalls; attempt++) {
      const confab = looksLikeConfabulation(judged);
      const remoteArtifact = looksLikeRemoteArtifactCompletion(parsed.textContent);
      const halluc = !everActed && looksLikeHallucinatedCompletion(judged);
      // An Office app's agent ended the turn with its remark that the message asked for no change to the app's
      // document, in place of the model's answer (OfficeAgentWorkflow.documentRemark). The remark is prose alone. A
      // reply whose text for the client (for a ```reply block, the text in the block) has a code fence, or a tool
      // call that parseToolCalls reads, isn't taken for it: the code block or the call is an answer.
      const forClient = parsed.textContent;
      const remark = !remoteArtifact && forClient !== null && officeWorkflow?.documentRemark?.(forClient) === true
        && !/`{3}|~{3}/.test(forClient) && parseToolCalls(forClient, tools.own).toolCalls.length === 0;
      if (!confab && !remoteArtifact && !halluc && !remark) break;
      const retryKind = remoteArtifact ? "Remote artifact completion" : remark ? "A remark about the app's document in place of an answer" : confab ? "Confabulation" : "Hallucinated completion";
      log.info(`${retryKind} detected (no tool call) — forcing retry ${attempt + 1}/${maxConfabRetries}`);
      text = remark ? DOCUMENT_REMARK_NOTE : recoveryPrompt(body, remoteArtifact ? "remote" : confab ? "confab" : "halluc", everActed);
      // The note about a remark is about the conversation's last message: when the conversation is lost,
      // the history goes again without it, as it does after the note about a reply without text.
      const retry = await runBuffered(undefined, { forcing: !remark });
      if ("error" in retry) return { kind: "error", resp: retry.error };
      conv.sentMessageCount = body.messages.length;
      // The first reply gave up, so what this one says is the model's to the user.
      const forced = readReply(retry.fullText);
      saidIn = forced.raw;
      saidAhead = forced.ahead;
      ({ parsed, judged, text: fullText, measured, acted, leftOut, lineOf } = forced);
      log.info(`After forcing retry: hasToolCalls=${parsed.hasToolCalls}, count=${parsed.toolCalls.length}`);
    }

    // Never pass a remote M365 artifact off as a successful local edit. A retry
    // may merely transform a Teams URL into `sandbox:/mnt/data/...`; once the
    // configured attempts are exhausted, fail explicitly so the harness/user can
    // switch models instead of applying a nonexistent local file.
    //
    // Judge the FINAL text, not a sticky flag from the first attempt: a retry that
    // replaces the bogus mutation claim with a genuine answer ("I need the file
    // path first") has fixed the problem, and 502-ing it would be a regression.
    if (!parsed.hasToolCalls && looksLikeRemoteArtifactCompletion(parsed.textContent)) {
      log.info("Remote-artifact mutation claim persisted without a local tool call after forcing retries — failing closed");
      return {
        kind: "error",
        resp: jsonResponse(502, {
          error: {
            message: "M365 returned a remote Teams or /mnt/data artifact instead of calling the local editing tools. No local file was changed. Retry with gpt-5.5-think-deeper, the recommended model for tool calling.",
            type: "file_mutation_without_local_tool",
          },
        }),
      };
    }

    // M365's post-processing can strip a `[Type]:` out of a PowerShell command
    // that the deltas couldn't restore (a short reply arrives only as its final
    // snapshot): `$new = :Replace($old, …)` sets `$new` to nothing and the
    // `Set-Content` after it empties the file — Codex's in-place edits lost the
    // file 4 times in 4 that way (§40 F111). Don't run such a command: ask once,
    // in the same conversation, for it with full type names. If it comes back
    // damaged again, fail closed.
    const damaged = parsed.hasToolCalls ? strippedTypeMember(parsed.toolCalls[0], body.tools) : null;
    if (damaged) {
      log.info(`PowerShell command lost a [Type]: before ${damaged} to M365's post-processing — not running it, asking for it again`);
      text = strippedTypeMemberPrompt(damaged);
      const retry = await runBuffered(undefined, { forcing: true });
      if ("error" in retry) return { kind: "error", resp: retry.error };
      conv.sentMessageCount = body.messages.length;
      ({ parsed, judged, text: fullText, measured, acted, leftOut, lineOf } = readReply(retry.fullText));
      afterQuestion = false; // the call is now the one of the model's last reply
      const still = parsed.hasToolCalls ? strippedTypeMember(parsed.toolCalls[0], body.tools) : null;
      log.info(`After the damaged-command retry: hasToolCalls=${parsed.hasToolCalls}, damaged=${still ?? "no"}`);
      if (still) {
        return {
          kind: "error",
          resp: jsonResponse(502, {
            error: {
              message: `M365 Copilot stripped a .NET type name from the PowerShell command twice (it arrived as \`${still}\`), so it was not run: run as written it would have done nothing, or emptied a file. Retry; asking for full type names such as [System.Text.RegularExpressions.Regex]::Replace usually avoids it.`,
              type: "damaged_tool_call",
            },
          }),
        };
      }
    }

    // Fail-closed: if model mixed text with tool calls, strip text and re-prompt once.
    // This enforces the "output ONLY a tool call" contract.
    if (parsed.hasToolCalls && parsed.textContent) {
      const extraText = parsed.textContent.trim();
      if (extraText.length > 0) {
        log.info(`Mixed output detected (${extraText.length} chars of text alongside ${parsed.toolCalls.length} tool calls), stripping text`);
        // Strip the text — the tool calls are what the client needs.
        // Log the stripped text for debugging but don't send it downstream.
        log.debug("Stripped text:", trunc(extraText, 500));
        parsed = { ...parsed, textContent: null };
      }
    }

    // The calls here are the client's own: a ```reply block of the synthetic
    // tool is text (parseReply), and the text of one ahead of the call is sent
    // with it (below).
    const originalCalls = parsed.toolCalls.length;
    if (parsed.hasToolCalls) {
      // Enforce one tool call per turn unless explicitly opted out. M365 — the
      // reasoning tones especially — batches its whole plan into a single
      // response. Executing a batch runs later steps on guessed state and lets a
      // premature success claim ride along at the end. Keeping only the first
      // call forces a real step-by-step loop where each call reacts to the
      // previous tool_response. Set M365_ALLOW_MULTI_TOOL to restore batching.
      if (!envFlag("M365_ALLOW_MULTI_TOOL") && parsed.toolCalls.length > 1) {
        log.info(`One-call-per-turn: keeping ${parsed.toolCalls[0].function.name}, dropping ${parsed.toolCalls.length - 1} batched call(s)`);
        parsed.toolCalls = [parsed.toolCalls[0]];
      }
    }

    if (parsed.hasToolCalls && parsed.toolCalls.length > 0) {
      // A command past the Windows command-line cap would reach the shell cut
      // short. A lone heredoc file write goes through the harness's write tool;
      // anything else (other commands with it, `py - <<'EOF'`, `py -c`) is saved
      // to a script by the write tool and run whole on the next request.
      const heredoc = longHeredocAsWrite(parsed.toolCalls[0], body.tools);
      const asWrite = heredoc && !heredoc.skipped ? heredoc : null;
      const system = body.messages.filter((m) => m.role === "system").map(getMessageContent).join("\n");
      const asScript = asWrite ? null : longCommandAsScript(parsed.toolCalls[0], body.tools, undefined, harnessWorkingDirectory(system));
      let rewriteNote: string | null = null;
      if (asWrite) {
        log.info(`Heredoc write to ${asWrite.path} is over the Windows command-line cap — sent as ${asWrite.call.function.name} instead`);
        parsed.toolCalls = [asWrite.call];
        rewriteNote = `(Note: your heredoc to \`${asWrite.path}\` was longer than the ~8,000-character Windows command-line limit and would have been cut off, so it was written with the \`${asWrite.call.function.name}\` tool instead.)`;
      } else if (asScript) {
        log.info(`Command of ${asScript.length} chars is over the Windows command-line cap — saving it to ${asScript.path}, run on the next request`);
        parsed.toolCalls = [asScript.write];
        conv.chain = { writeId: asScript.write.id, run: millisecondArgsFixed(asScript.run, body.tools) };
        rewriteNote = `(Note: your command was ${asScript.length.toLocaleString("en-US")} characters, longer than the ~8,000 the Windows command line carries, so it would have been cut off. It was saved unchanged to \`${asScript.path}\` and run from there; this is its output:)`;
      }
      // The model's server-side history holds more than what runs; say so on
      // the turn that carries the real result (executedOnlyFirstNote). The text
      // after the call is what follows, in the reply as the model wrote it, the
      // last call passed on, excluding any dropped calls. Looked for in the reply as
      // written, the first tool block is the fence scanner's: an example in a
      // ```reply block's sample, after which the note would say that text followed
      // a call that had none, or no block at all when words follow `reply` on a
      // block's opening line, and the note would be left out (hypotheses §69 F193).
      // A Windows rewrite also keeps just the first call, even with batching on.
      const passedCalls = parsed.toolCalls.length;
      const droppedCalls = originalCalls - passedCalls;
      const after = textAfterFirstToolCall(acted, body.tools, { written: fullText, lineOf, leftOut }, originalCalls > 1 ? passedCalls : undefined);
      const notes = [rewriteNote, executedOnlyFirstNote(cutFabricated, droppedCalls, after.length, afterQuestion, passedCalls)].filter(Boolean);
      conv.pendingNote = notes.length ? notes.join("\n") : null;
      const fixed = parsed.toolCalls.map((c) => millisecondArgsFixed(c, body.tools));
      if (fixed.some((c, i) => c !== parsed.toolCalls[i])) log.info("A millisecond argument under 1000 read as seconds (e.g. Bash timeout: 30)");
      // What the model said it's doing goes beside the call, as Codex shows its own
      // models' commentary; the text after the call stays stripped (above).
      // With the synthetic `reply` tool the model writes that text in a ```reply
      // block before the call, so the reply is read with those blocks replaced
      // by their text, once: `saidIn` is the reply as the model wrote it. The
      // call is found in the text it was read from, and the text ahead of it is
      // `saidAhead` when that reply's own call was read: the first tool block of
      // the reply with its blocks replaced can be an example from a block, or a
      // block after the call (parseReply). The usual rules still leave out what
      // follows the call, the answer to a re-ask, and text that tells the user
      // to run the block.
      const narration = envFlag("M365_NO_NARRATION")
        ? null
        : toolTurnNarration(acted, body.tools, unwrapReplyBlocks(saidIn, tools.own, tools.shown), saidAhead);
      return { kind: "tools", toolCalls: fixed, narration };
    }
    // The output ceiling measures the reply as the model wrote it: the text of an
    // answer in a ```reply block is shorter by the block's two fence lines, and
    // measured on that text, an answer that reached the ceiling with them would end
    // as "stop", where the same reply to a request without the option, which goes
    // out with the fence lines, ends as "length" (hypotheses §69 F192).
    const passedOn = plainFileNames(fullText);
    return measured === fullText ? { kind: "text", text: passedOn } : { kind: "text", text: passedOn, measured: plainFileNames(measured) };
  } else {
    // No tools — stream deltas live (onDelta) while buffering for the retry logic.
    const result = await runBuffered(onDelta);
    if ("error" in result) return failedRequest(result.error);
    conv.sentMessageCount = body.messages.length;
    return { kind: "text", text: result.fullText };
  }
  } // end produce()

  // The turn holds its conversation until it ends, so a request from another
  // session that opened with the same message can't join it mid-turn (resolve).
  // Both renders below call this synchronously after resolve(): nothing slips in.
  //
  // On the agent runtime a message stays in its conversation once it's posted,
  // answered or not, so the client's retry of a failed request (the same history
  // again) went in on top of it: Codex re-sent one 537,804-character request into
  // one Code conversation seven times (§48 F140). Start the next request in a
  // fresh conversation; the old one is deleted (AetherSession.discard), which
  // also ends a run still going there. Meanwhile the pool keeps the conversation
  // however long the request runs, and its idle time counts from the end.
  //
  // An Office app's conversation goes on after a request that failed before any
  // turn of it was sent (the turn budget held it back, or the app's model contract
  // refused the model): it is as its last answer left it, unless the request named
  // another model, which starts a fresh one above. A fresh one gets the whole
  // history as one turn, and once the agent has summarized a conversation, its
  // history can be longer than a turn may be (§78 F234).
  async function produceTurn(onDelta?: (delta: string) => void): Promise<Produced> {
    conv.activeRequests++;
    const { conversationId, turnCount } = session;
    let failed = true;
    try {
      const p = await produce(onDelta);
      failed = p.kind === "error";
      if (p.kind !== "error") {
        conv.lastReply = p.kind === "tools" ? p.toolCalls.map((c) => c.id).join(" ") : p.text.trim();
        conv.given.add(simpleHash(conv.lastReply));
      }
      return p;
    } finally {
      conv.activeRequests--;
      conv.lastAccessedAt = Date.now();
      if (failed && officeApp && session.conversationId === conversationId && session.turnCount === turnCount) {
        conv.pendingNote = noteBefore; // its turn wasn't sent
      } else if (failed && !chat && session.turnCount > 0) {
        log.info(`${backendName(route.backend)}: the request failed, so the next one starts a fresh conversation`);
        session.newConversation();
        conv.sentMessageCount = 0;
        conv.lastReply = null;
      }
    }
  }

  // --- Render: JSON (non-stream) or an early-flushed SSE stream (stream) ---
  const includeUsage = !!body.stream_options?.include_usage;
  const errorsAsText = opts.streamErrors ? opts.streamErrors === "text" : streamErrorsAsText(opts.userAgent);
  // Estimated token counts (usage.ts): the whole request as the model reads it,
  // and the reply.
  let promptTokens: number | undefined;
  // The output limit the client asked for. An answer at the output ceiling ends as
  // "length" and reports this limit as reached: pi reads a "length" stop below the
  // model's `maxTokens` as a context overflow, drops the answer and compacts, and with
  // nothing to compact it ends with no answer at all (exit 0, empty output, under
  // `pi -p`). pi asks for less than `maxTokens` when its context is nearly full, and the
  // proxy doesn't know `maxTokens`: pi still drops the answer then, and also under
  // M365_REPORT_USAGE=0, which keeps its zeros.
  const requestedMax = body.max_completion_tokens ?? body.max_tokens;
  const usage = (reply: string, finish?: "stop" | "length") => {
    const tokens = reportsUsage()
      ? {
        prompt: (promptTokens ??= estimateTokens(formatMessages(body.messages, tools.shown, body.tool_choice, undefined, framingVariant))),
        completion: estimateTokens(reply),
      }
      : undefined;
    if (tokens && finish === "length" && requestedMax && requestedMax > 0) {
      tokens.completion = Math.max(tokens.completion, requestedMax);
    }
    return buildUsage(lastThrottle, lastContentOrigin, lastMessageType, lastScores, lastTurnCount, lastMetering, tokens, requestCredits, officeApp?.backend);
  };
  // The ID the client asked for (suffixes and all), unless a fallback model answered.
  const responseModel = () => (model === route.model ? request.model : model);
  const callsText = (calls: { function: { name: string; arguments: string } }[]) =>
    calls.map((c) => `${c.function.name} ${c.function.arguments}`).join("\n");

  if (!body.stream) {
    const p = await produceTurn();
    if (p.kind === "error") return p.resp;
    const thought = reasoning ? { reasoning_content: reasoning } : {};
    if (p.kind === "tools") {
      return jsonResponse(200, {
        id: completionId, object: "chat.completion", created, model: responseModel(),
        choices: [{ index: 0, message: { role: "assistant", content: p.narration ?? null, ...thought, tool_calls: p.toolCalls }, finish_reason: "tool_calls" }],
        usage: usage(callsText(p.toolCalls)),
      });
    }
    const finish = outputFinishReason(p.measured ?? p.text, chat);
    return jsonResponse(200, {
      id: completionId, object: "chat.completion", created, model: responseModel(),
      choices: [{ index: 0, message: { role: "assistant", content: p.text, ...thought }, finish_reason: finish }],
      usage: usage(p.text, finish),
    });
  }

  // Streaming: send HTTP 200 + a role chunk + keepalive comments from t=0, then run
  // produce() INSIDE the stream so the client never waits out the whole M365 turn
  // (up to ~160s) before the first byte — avoids client read-timeouts.
  //
  // On the non-tool path we forward each text delta AS IT ARRIVES (`liveDelta`), so
  // `stream:true` is genuinely incremental. Tool mode still buffers: the raw text is
  // parsed for tool-call fences and can't be shown verbatim, so its tool_calls (or a
  // prose fallback) are emitted once at the end.
  return sseResponse(new ReadableStream({
    async start(controller) {
      const enc = new TextEncoder();
      const send = (obj: unknown) => controller.enqueue(enc.encode(`data: ${JSON.stringify(obj)}\n\n`));
      // A priority-access fallback can switch models after the initial role chunk.
      const base = { id: completionId, object: "chat.completion.chunk", created, get model() { return responseModel(); } };
      send({ ...base, choices: [{ index: 0, delta: { role: "assistant" }, finish_reason: null }] });
      // Keepalive: a REAL empty-delta chunk, not an SSE comment. Agents that track
      // stream liveness by data chunks (e.g. Hermes: comments don't reset its
      // `last_chunk_time`, so a silent turn shows "N s without stream output" and can
      // trip its stale watchdog) see this as activity. No content is added — an empty
      // delta contributes nothing to the assembled message.
      const hb = setInterval(() => {
        try { send({ ...base, choices: [{ index: 0, delta: {}, finish_reason: null }] }); } catch {}
      }, 15000);
      // The chain of thought goes out as it arrives (pi and opencode read
      // `reasoning_content` as thinking), on tool turns too.
      liveReasoning = (delta: string) => {
        try { send({ ...base, choices: [{ index: 0, delta: { reasoning_content: delta }, finish_reason: null }] }); } catch {}
      };

      // Live token passthrough (non-tool only). Track exactly what we've sent so the
      // final render emits only the not-yet-streamed remainder. session.ts guarantees
      // every forwarded delta extends the answer, so `sent` is always a prefix of the
      // final text — the remainder is a clean tail, never a duplicate.
      let sent = "";
      // Hold the head of the stream until it can't be a priority-access refusal
      // (Opus quota, §15): those arrive as ordinary content, so forwarding them
      // live would put the refusal in front of the client before the 429 that
      // replaces it — delivering exactly the confusion the 429 prevents. The
      // gate releases within ~45 chars, i.e. one short delta on a normal turn.
      // A failed turn's canned apology (turnFailed) is held back the same way.
      let head = "";
      let gated = true;
      const liveDelta = hasTools ? undefined : (delta: string) => {
        if (!delta) return;
        if (gated) {
          head += delta;
          if (couldBePriorityAccessPrefix(head) || couldBeFailedTurnText(head)) return; // still undecided — keep buffering
          gated = false;
          delta = head; // release everything held so far, in order
        }
        sent += delta;
        try { send({ ...base, choices: [{ index: 0, delta: { content: delta }, finish_reason: null }] }); } catch {}
      };
      // A failed turn's text is dropped (runBuffered): the gate starts over for the retry.
      if (liveDelta) liveGate = { released: () => sent.length > 0, discard: () => { if (gated) head = ""; } };

      let p: Produced;
      try { p = await produceTurn(liveDelta); }
      catch (err: any) { p = { kind: "error", resp: jsonResponse(502, { error: { message: err?.message ?? "stream error", type: "upstream_error" } }) }; }
      clearInterval(hb);
      try {
        if (p.kind === "error") {
          let message = "upstream error";
          let type = "upstream_error";
          let code: string | undefined;
          // Carry the structured fields through, not just the prose: a streaming
          // client still has to tell a priority-access wall (back off until the
          // reset) from a transient upstream failure (retry now), and the status
          // code it would have read is gone once HTTP 200 is committed.
          try {
            const parsed = JSON.parse(await p.resp.text())?.error;
            if (parsed?.message) message = parsed.message;
            if (parsed?.type) type = parsed.type;
            if (parsed?.code) code = parsed.code;
          } catch {}
          const retryAfter = p.resp.headers.get("Retry-After");
          if (errorsAsText) {
            // An agent harness behind a gateway can't read an error chunk and
            // would retry into fresh conversations: end the turn with the reason.
            const reason = streamErrorText({ message, type, code, retryAfter: retryAfter ? Number(retryAfter) : undefined });
            send({ ...base, choices: [{ index: 0, delta: { content: (sent ? "\n\n" : "") + reason }, finish_reason: null }] });
            send({ ...base, choices: [{ index: 0, delta: {}, finish_reason: "stop" }], ...(includeUsage ? { usage: usage(sent + reason) } : {}) });
          } else {
            // HTTP 200 is already committed, so surface the failure as an in-stream error chunk.
            send({ ...base, error: { message, type, ...(code ? { code } : {}), ...(retryAfter ? { retry_after: Number(retryAfter) } : {}) } });
          }
        } else if (p.kind === "tools") {
          if (p.narration) send({ ...base, choices: [{ index: 0, delta: { content: p.narration }, finish_reason: null }] });
          p.toolCalls.forEach((tc, i) => {
            log.debug(`Tool call: ${tc.function.name} ${trunc(tc.function.arguments, 200)}`);
            send({ ...base, choices: [{ index: 0, delta: { tool_calls: [{ index: i, id: tc.id, type: "function", function: { name: tc.function.name, arguments: tc.function.arguments } }] }, finish_reason: null }] });
          });
          send({ ...base, choices: [{ index: 0, delta: {}, finish_reason: "tool_calls" }], ...(includeUsage ? { usage: usage(callsText(p.toolCalls)) } : {}) });
        } else {
          // Emit only what wasn't already streamed live: the whole text if nothing was
          // (tool-mode prose fallback, or a fully-buffered turn), or just the tail when
          // live deltas already covered a prefix. If `sent` somehow isn't a prefix of
          // the final text (a divergent snapshot upstream chose not to stream), fall
          // back to sending nothing more rather than duplicating already-sent bytes.
          const remainder = p.text.startsWith(sent) ? p.text.slice(sent.length) : "";
          if (!p.text.startsWith(sent)) log.info(`Streamed prefix diverged from final text (sent ${sent.length}, final ${p.text.length} chars) — not re-sending to avoid duplication`);
          if (remainder) send({ ...base, choices: [{ index: 0, delta: { content: remainder }, finish_reason: null }] });
          const finish = outputFinishReason(p.measured ?? p.text, chat);
          // A "length" answer carries its usage even unasked: pi with supportsUsageInStreaming:false
          // sends no include_usage, reads the missing usage as 0 output, and drops the answer.
          send({ ...base, choices: [{ index: 0, delta: {}, finish_reason: finish }], ...(includeUsage || finish === "length" ? { usage: usage(p.text, finish) } : {}) });
        }
      } catch {
        // client likely disconnected mid-emit — nothing more to do
      } finally {
        try { controller.enqueue(enc.encode("data: [DONE]\n\n")); controller.close(); } catch {}
      }
    },
  }));
}

/**
 * Build the OpenAI-style `usage` block from whatever diagnostic info M365 gave
 * us. Token counts are NOT exposed by M365's WebSocket API, so the counters
 * carry the proxy's estimates (`tokens`, usage.ts; zeros under
 * M365_REPORT_USAGE=0): without them a client never sees its context fill, and
 * Codex never compacts. What M365 does send is a **conversation quota**:
 * how many user messages out of the 600-per-conversation cap have been spent.
 *
 * That's a different axis from token-window utilisation, so we surface it as
 * extension fields (`x_m365_*`) alongside the standard counters. Real OpenAI
 * clients ignore unknown extension fields; curious users can read them.
 */
function buildUsage(
  throttle: { current: number; max: number } | null,
  contentOrigin?: string | null,
  messageType?: string | null,
  scores?: Record<string, number> | null,
  turnCount?: number | null,
  metering?: Record<string, number> | null,
  tokens?: { prompt: number; completion: number },
  credits?: number | null,
  app?: string,
): Record<string, unknown> {
  const base: Record<string, unknown> = {
    prompt_tokens: tokens?.prompt ?? 0,
    completion_tokens: tokens?.completion ?? 0,
    total_tokens: (tokens?.prompt ?? 0) + (tokens?.completion ?? 0),
  };
  if (throttle) {
    base.x_m365_conversation_messages = throttle.current;
    base.x_m365_conversation_max = throttle.max;
    base.x_m365_conversation_pct = Math.min(100, Math.round((throttle.current / throttle.max) * 100));
    base.x_m365_conversation_remaining = Math.max(0, throttle.max - throttle.current);
  }
  if (contentOrigin) base.x_m365_content_origin = contentOrigin;
  if (messageType) base.x_m365_message_type = messageType;
  if (typeof turnCount === "number") base.x_m365_turn_count = turnCount;
  // Disengaged-classifier scores. Empirically: clean tool calls sit at
  // ~1e-13 / ~1e-8, jailbreak-shaped prompts climb to ~1e-3 / ~1e-3. The
  // `dea_violation` component is the one that actually correlates with the
  // Disengaged filter firing — surface that explicitly so clients can monitor
  // their proximity to the threshold.
  if (scores) {
    base.x_m365_classifier_scores = scores;
    if (typeof scores.dea_violation === "number") base.x_m365_dea_score = scores.dea_violation;
    if (typeof scores.BotOffense === "number") base.x_m365_offense_score = scores.BotOffense;
  }
  // Priority access left after this turn (paid-scenario turns, §24 F55, §26;
  // GPT-6.2 Sol's keys come on a premium account's included-scenario turns too,
  // §66): one unit per turn, so a client can see how many turns it has left
  // before M365 refuses them (issue #18).
  // `x_m365_opus_*` for Opus 5.5, `x_m365_sonnet55_*` for Sonnet 5.5,
  // `x_m365_gpt61sol_*` for GPT-6.1 Sol, `x_m365_gpt62sol_*` for GPT-6.2 Sol,
  // `x_m365_gpt63astra_*` for GPT-6.3 Astra (a non-premium account's map, §70).
  // An Office app's agent (`app`, its backend): what is known to be left of that
  // app's allowances, `x_m365_word_opus55_*`, `x_m365_excel_opus55_*`,
  // `x_m365_powerpoint_opus55_*` and so on (§78, §82, §85). Word's allowances are
  // in Chathub's maps too, and a response of the `chat` backend names only that
  // backend's allowances.
  for (const [budget, { usageKey, app: ofApp }] of Object.entries(METERED_BUDGETS)) {
    if (ofApp !== app) continue;
    const left = meteredAllowance(metering, budget as MeteredBudget);
    if (left?.daily !== undefined) base[`x_m365_${usageKey}_daily_remaining`] = left.daily;
    if (left?.weekly !== undefined) base[`x_m365_${usageKey}_weekly_remaining`] = left.weekly;
  }
  // The account's daily turn limit (§7): turns left today, after this one.
  if (typeof metering?.TotalTurnUsageDaily === "number") base.x_m365_total_turns_daily_remaining = metering.TotalTurnUsageDaily;
  // The agent runtime (Cowork, Code) charges Copilot credits for every turn.
  if (typeof credits === "number") base.x_m365_credits = credits;
  return base;
}

// --- Helpers ---

function jsonResponse(status: number, body: unknown, headers: Record<string, string> = {}): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json", ...headers },
  });
}

/** A priority-access budget (Opus 5.5, Sonnet 5.5) ran out. A real 429 (with `Retry-After` and
 *  the UTC reset instant) so a client backs off to the refill instead of
 *  retrying into a wall — and so an agent loop doesn't treat the refusal text as
 *  the model's answer. Resets at midnight UTC; the weekly budget on Monday. */
function priorityAccessResponse(exhaustion: PriorityAccessExhaustion, model: string): Response {
  const retryAfter = secondsUntilReset(exhaustion);
  if (exhaustion.scope === "account") {
    // An Office app's agent still answers then, and its turns don't count on the limit (docs/hypotheses.md §78 F241, §82 F250, §85 F265).
    // It doesn't answer on every model: the limit was seen on a non-premium account, and PowerPoint's agent
    // served such an account under two of its entries alone (§85 F263).
    const agents = enabledOfficeAgents().map((app) => `${app.name}'s Copilot agent (the \`(${app.backend})\` models that it serves the account)`);
    const others = agents.length > 1 ? `, and so do ${agents.slice(0, -1).join(", ")} and ${agents.at(-1)}` : agents.length === 1 ? `, and so does ${agents[0]}` : "";
    return jsonResponse(
      429,
      {
        error: {
          message:
            `M365 Copilot's daily chat limit for this account is used up: every model of the \`chat\` backend is refused ` +
            `until ${exhaustion.resetsAt.toISOString()} (midnight UTC). Image generation still works${others}. ` +
            `Upstream said: ${exhaustion.message}`,
          type: "rate_limit_error",
          code: "daily_turn_quota_exhausted",
          param: "day",
        },
      },
      { "Retry-After": String(retryAfter) },
    );
  }
  const label = exhaustion.model ?? model;
  const when = exhaustion.window === "week" ? "this week" : "today";
  return jsonResponse(
    429,
    {
      error: {
        message:
          `M365 Copilot's priority access to ${label} is used up for ${when} ` +
          `(resets ${exhaustion.resetsAt.toISOString()}, i.e. midnight UTC` +
          `${exhaustion.window === "week" ? " on Monday" : ""}). ` +
          `Switch to another model (e.g. claude-sonnet or gpt-5.5-think-deeper) or wait. ` +
          `Upstream said: ${exhaustion.message}`,
        type: "rate_limit_error",
        code: "priority_access_exhausted",
        param: exhaustion.window,
      },
    },
    { "Retry-After": String(retryAfter) },
  );
}

/** The 429 for a used-up allowance of an Office app's agent. Neither the counts nor
 *  the agent's refusal say when it is reset. Word's daily counts were seen to start
 *  again at 00:00 UTC and its weekly ones on Monday, as the `chat` backend's for
 *  Opus do (docs/hypotheses.md §78 F229), and the proxy sends the model turns again
 *  from then. A model that counts on an allowance also gets them once the app's
 *  model contract, or a map that has its keys, shows that some are left. */
function officeAllowanceResponse(app: OfficeAgentApp, exhaustion: PriorityAccessExhaustion, model: string): Response {
  const when = exhaustion.window === "week" ? "this week" : "today";
  return jsonResponse(
    429,
    {
      error: {
        message:
          `The allowance of ${app.name}'s Copilot agent for ${model} is used up for ${when}. ` +
          `The proxy sends it no turn until ${exhaustion.resetsAt.toISOString()}, unless it learns before then that turns are left. ` +
          `Switch to another model (GET /v1/models lists them) or wait. ` +
          `Reason: ${exhaustion.message}`,
        type: "rate_limit_error",
        code: "priority_access_exhausted",
        param: exhaustion.window,
      },
    },
    { "Retry-After": String(secondsUntilReset(exhaustion)) },
  );
}

/** A `Forbidden` result from an Office app's agent: M365 bills the turn by
 *  Copilot credits, and the signed-in account can't pay with them or has used
 *  them up (core office-agent.ts), or the agent answers the account's turns on
 *  that model with another one (`model_not_served`, core powerpoint-agent.ts).
 *  A 403: the same request can't succeed. */
function forbiddenResponse(result: { errorCode?: string; message?: string }, route: ModelRoute): Response {
  return jsonResponse(403, {
    error: {
      message: result.message ?? `${backendName(route.backend)} doesn't serve ${route.model} to the signed-in account.`,
      type: "permission_error",
      code: result.errorCode === OFFICE_AGENT_MODEL_NOT_SERVED ? OFFICE_AGENT_MODEL_NOT_SERVED : "credits_unavailable",
      ...(result.errorCode ? { param: result.errorCode } : {}),
    },
  });
}

function sseResponse(stream: ReadableStream): Response {
  return new Response(stream, {
    headers: { "Content-Type": "text/event-stream", "Cache-Control": "no-cache" },
  });
}

function rateLimitMessage(throttle: { current: number; max: number } | null): string {
  return throttle
    ? `M365 Copilot rate limited (${throttle.current}/${throttle.max} messages used). Please wait and try again.`
    : "M365 Copilot returned an empty response. You may be rate limited. Please wait and try again.";
}

function rateLimitResponse(throttle: { current: number; max: number } | null): Response {
  return jsonResponse(429, { error: { message: rateLimitMessage(throttle), type: "rate_limit_error" } });
}

/** M365 explicitly throttled the turn (`result.value: "Throttled"`). It names
 *  the scope (`PerUserThrottled`, an Office app's agent `error_user_throttled`)
 *  but not the duration, so no Retry-After is invented. */
function throttledResponse(result: { errorCode?: string; message?: string }, backend: Backend = "chat"): Response {
  const scope = result.errorCode ? ` (${result.errorCode})` : "";
  const app = officeAgentFor(backend);
  // The `error_user_throttled` of Word's agent is the throttle that Chathub answers with `PerUserThrottled`
  // (§78 F238); that of Excel's agent or of PowerPoint's agent, which has not been seen (§82, §85), is taken
  // for it too. An agent's other throttles are those of a model or of a scenario.
  const ofAccount = !app || result.errorCode === OFFICE_AGENT_USER_THROTTLED;
  const advice = !app ? " Retrying immediately does not help; it is triggered by starting many new conversations in a short time."
    : ofAccount ? " Retrying immediately does not help: this is the account's throttle, which counts the turns of the `chat` backend and of Word's agent together. M365_AVOID_THROTTLING=1 has the proxy pace its turns."
    : "";
  return jsonResponse(429, {
    error: {
      message: `${app ? `${app.name}'s Copilot agent` : "M365 Copilot"} throttled ${ofAccount ? "this account" : "the turn"}${scope}: ${result.message ?? "too many requests"}${advice}`,
      type: "rate_limit_error",
      code: "m365_throttled",
      ...(result.errorCode ? { param: result.errorCode } : {}),
    },
  });
}

/** M365_AVOID_THROTTLING would have had to wait longer than this request may
 *  (a throttle hold, usually), so the turn was never sent: during a throttle M365
 *  would refuse it. Whatever retries the client makes are answered here
 *  the same way, without reaching M365. */
function turnBudgetHoldResponse(hold: TurnBudgetHold): Response {
  const retryAfter = Math.max(1, Math.ceil(hold.waitMs / 1000));
  return jsonResponse(
    429,
    {
      error: {
        message: `Not sent to M365 Copilot (M365_AVOID_THROTTLING): ${hold.message}.`,
        type: "rate_limit_error",
        code: hold.reason === "throttle hold" ? "m365_throttle_hold" : "m365_turn_budget",
      },
    },
    { "Retry-After": String(retryAfter) },
  );
}

/** M365 refused the turn as an invalid request; `InputTokenLimitExceeded` means
 *  the prompt is too big for this model. A 400: re-sending it can't succeed. */
function invalidRequestResponse(result: { errorCode?: string; message?: string }, model: string, promptChars: number): Response {
  const tooLong = result.errorCode === "InputTokenLimitExceeded";
  // The agent runtime refuses a model its catalog doesn't have now (it dropped every GPT model on Nov 19 2026).
  const notInCatalog = result.errorCode === "ModelNotInCatalog";
  const message = tooLong
    ? `M365 Copilot refused the prompt as too long for ${model} (InputTokenLimitExceeded; ${promptChars} characters sent). ` +
      `Shorten the system prompt or the tool definitions (for Codex: model_instructions_file), or use another model.`
    : notInCatalog
    ? `${model} isn't in the agent runtime's model catalog now${result.message ? ` (${result.message})` : ""}. GET /v1/models lists the models it serves.`
    : `M365 Copilot rejected the request (InvalidRequest${result.errorCode ? `: ${result.errorCode}` : ""})${result.message ? `: ${result.message}` : "."}`;
  return jsonResponse(400, {
    error: {
      message,
      type: "invalid_request_error",
      code: tooLong ? "context_length_exceeded" : notInCatalog ? "model_not_found" : "m365_invalid_request",
      ...(result.errorCode ? { param: result.errorCode } : {}),
    },
  });
}

/** A long turn would take more M365 turns than M365_MAX_TURN_PARTS allows. A 400
 *  with `context_length_exceeded`, so the client compacts instead of retrying. */
function tooManyPartsResponse(turns: number, limit: number): Response {
  return jsonResponse(400, {
    error: {
      message: `This conversation would take ${turns} M365 turns to send, more than M365_MAX_TURN_PARTS (${limit}) allows. Compact it, or raise M365_MAX_TURN_PARTS.`,
      type: "invalid_request_error",
      code: "context_length_exceeded",
    },
  });
}

/** The agent runtime answered a turn with no text. */
function runtimeEmptyResponse(backend: string, agentToolCalls: number): Response {
  const why = agentToolCalls > 0
    ? `its own agent made ${agentToolCalls} tool call${agentToolCalls === 1 ? "" : "s"} in its cloud workspace instead of answering`
    : "it returned no text";
  return jsonResponse(502, {
    error: {
      message: `M365 Copilot's agent runtime (${backend}) wrote no reply: ${why}. Code's agent tends to work in its own workspace; Cowork or Chat models answer in text, and a lower reasoning effort makes a turn shorter.`,
      type: "upstream_empty_response",
      code: "runtime_no_reply",
    },
  });
}

/** An Office app's agent ended a turn for its length: it named that reason itself, its session refused
 *  the turn's message as too large, or it failed a turn that is long enough for its length to be the
 *  reason. A 400 with `context_length_exceeded`, so the client compacts instead of sending the turn
 *  again. pi goes by the message, in which it looks for "prompt is too long". */
function officeAgentTooLongResponse(route: ModelRoute, promptChars: number, result: { errorCode?: string; message?: string } | null | undefined): Response {
  // The session's limit is one for a message, whichever model the turn names. The status
  // `error_llm_prompt_too_long` came for turns of 1.8M characters and more (§85 F267). A short turn could get
  // that status too, since the model reads the conversation before the turn; none was seen to get it.
  const why = result?.errorCode === OFFICE_AGENT_MESSAGE_TOO_LARGE
    ? "The prompt is too long for one message of the app's session, whichever model the turn names. Compact the conversation."
    : result?.errorCode === "error_llm_prompt_too_long"
    ? "It fails this way when the prompt is too long for the model, the conversation before the turn included. Compact the conversation, or use a model that reads more."
    : "It fails this way when the prompt is too long for the model. Compact the conversation, or use a model that reads more.";
  return jsonResponse(400, {
    error: {
      message:
        `${backendName(route.backend)} failed this turn (${result?.errorCode ?? "no error code"}${result?.message ? `: ${result.message}` : ""}), which carried ${promptChars} characters. ${why}`,
      type: "invalid_request_error",
      code: "context_length_exceeded",
      ...(result?.errorCode ? { param: result.errorCode } : {}),
    },
  });
}

/** A policy of the service's ended an Office app's turn: the result's error code says which. */
function officeAgentRefusedResponse(backend: Backend, result: { errorCode?: string; message?: string } | null | undefined): Response {
  return jsonResponse(502, {
    error: {
      message: `${backendName(backend)} refused this request (${result?.errorCode ?? "Disengaged"})${result?.message ? `: ${result.message}` : "."}`,
      type: "disengaged",
      ...(result?.errorCode ? { param: result.errorCode } : {}),
    },
  });
}

/** Sent to an Office app's agent whose turn ended without reply text. */
const NO_REPLY_NOTE =
  "Your last message reached me with no text in it. Only the message itself reaches me, and nothing that you write in your reasoning or as a note before it. " +
  "Please send that reply again, as the message, with its whole block if it had one.";

/** Sent to an Office app's agent whose reply was its remark that the message asked for no change to the app's document, and no answer (OfficeAgentWorkflow.documentRemark). */
const DOCUMENT_REMARK_NOTE =
  "Your last message reached me as a remark about the open document alone, without your answer to what I sent. Only the message itself reaches me, and nothing that you write in your reasoning or as a note before it. " +
  "Please send that answer again, as the message, with its whole block if it had one.";

/**
 * An Office app's agent that keeps a conversation in its session lost the conversation twice in one request:
 * the history went again once, and a turn after it could only go on another session too. A 502, since a
 * client that sends the request again is answered in a new conversation.
 */
function conversationLostResponse(app: OfficeAgentApp): Response {
  return jsonResponse(502, {
    error: {
      message:
        `${app.name}'s Copilot agent lost this conversation twice during the request, the second time after the proxy had sent ` +
        `the history again. Send the request again: its history goes in a new conversation.`,
      type: "upstream_error",
      code: "conversation_lost",
    },
  });
}

/** An Office app's agent ended a turn without any text, and `again` when it was asked for the reply. The code names the backend: `word_no_reply`. */
function officeAgentEmptyResponse(backend: Backend, result: { value: string; errorCode?: string; message?: string } | null | undefined, again: boolean): Response {
  const how = result ? `${result.value}${result.errorCode ? `, ${result.errorCode}` : ""}` : "no result";
  return jsonResponse(502, {
    error: {
      message: `${backendName(backend)} ended the turn without any reply text (${how})${again ? ", also after it was asked for one" : ""}${result?.message ? `: ${result.message}` : "."}`,
      type: "upstream_empty_response",
      code: `${backend}_no_reply`,
    },
  });
}

/** Empty upstream reply that is NOT an at-limit throttle — a distinct failure
 *  (content filter, invalid agent/session, transient error) we surface clearly
 *  instead of hanging on a long retry loop. */
function emptyResponseResponse(throttle: { current: number; max: number } | null): Response {
  const detail = throttle ? ` (throttle ${throttle.current}/${throttle.max})` : "";
  return jsonResponse(502, {
    error: {
      message: `M365 Copilot returned an empty response${detail} — likely a content filter, an invalid agent/session, or a transient upstream error.`,
      type: "upstream_empty_response",
    },
  });
}

/** A scenario the account isn't licensed for answered with nothing but a progress
 *  line (progressOnlyTurn). Retrying gets the same, so say what to change. */
function scenarioNotServedResponse(model: string, routing: { scenario: string; transport: string }): Response {
  const via = routing.transport === "streamhub" ? "StreamHub" : "Chathub";
  return jsonResponse(502, {
    error: {
      message:
        `M365 Copilot gave no answer to ${model} under the ${routing.scenario} scenario over ${via}: the turn ` +
        `ended as a success with only a progress message, no text and no error. A non-premium account gets ` +
        `this under a scenario it isn't licensed for. Set M365_SCENARIO=${INCLUDED_SCENARIO}, the scenario ` +
        `such an account is served under.`,
      type: "upstream_error",
      code: "scenario_not_served",
    },
  });
}

function premiumOnlyModelResponse(model: string): Response {
  return jsonResponse(502, {
    error: {
      message: `M365 Copilot didn't serve ${model}: it returned InternalError on every attempt. ${model} is served only on a premium (paid Microsoft 365 Copilot) account; on any other account use gpt-5.5-think-deeper, since M365 refuses such an account every Claude model on the chat backend.`,
      type: "upstream_error",
      code: "model_route_unavailable",
    },
  });
}

// (streaming is emitted inline by the early-flushed SSE renderer in
// handleChatCompletion; the old streamText/streamToolCalls helpers were removed.)
