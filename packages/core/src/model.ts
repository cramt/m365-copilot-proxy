import { getToken } from "./auth.js";
import { envFlag } from "./env-flags.js";
import { CachePersistenceError } from "./storage.js";
import { getOrCreateAgent } from "./agent.js";
import { CopilotSession } from "./session.js";
import { uploadImage, type ImageAnnotation } from "./image-input.js";
import { uploadFile, type FileAnnotation } from "./file-upload.js";
import { createLogger, trunc } from "./log.js";
import { awaitTurnBudget } from "./turn-budget.js";
import type { CopilotStream } from "./copilot.js";

const log = createLogger("model");

function reconnectDelay(signal?: AbortSignal): Promise<void> {
  const raw = process.env.M365_RECONNECT_DELAY_MS;
  const value = raw === undefined || raw.trim() === "" ? NaN : Number(raw);
  const ms = Number.isFinite(value) && value >= 0 && value <= 2_147_483_647 ? value : 5000;
  if (signal?.aborted) return Promise.reject(new DOMException("Aborted", "AbortError"));
  if (ms === 0) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const done = () => { signal?.removeEventListener("abort", abort); resolve(); };
    const timer = setTimeout(done, ms);
    const abort = () => { clearTimeout(timer); signal?.removeEventListener("abort", abort); reject(new DOMException("Aborted", "AbortError")); };
    signal?.addEventListener("abort", abort, { once: true });
  });
}

export interface ModelSessionOptions {
  /** Pre-resolved auth token. If not provided, getToken() is called. */
  getToken?: () => Promise<string>;
  /** Whether to attempt agent resolution. Default: true. */
  useAgent?: boolean;
  /**
   * Prevent proxy conversations appearing in the M365 Copilot history sidebar.
   * Defaults to true. Set false only when persistent Copilot history is wanted.
   */
  temporaryChat?: boolean;
}

/** Per-turn settings; a backend uses the ones it has. */
export interface TurnOptions {
  /** The request's `reasoning_effort`: the `reasoningEffort` of the agent runtime and of an Office
   *  app's agent, and on the `chat` backend the `thinkingLevel` of a tone that takes one
   *  (copilot.ts `thinkingLevelFor`). */
  reasoningEffort?: string;
  /** Called with each piece of the model's chain of thought as it arrives (the `chat` backend, an
   *  Office app's agent), and on the agent runtime (Cowork, Code) with a line for each tool call its
   *  agent starts. */
  onReasoning?: (delta: string) => void;
  /** Called once when the service turns out to have lost the conversation the turn was sent into,
   *  as soon as that is known: an Office app's agent that answers in another conversation names it
   *  in the turn's first annotation, before its model has answered, so a caller that aborts the
   *  turn here keeps it from being answered without the history. Where the agent keeps a
   *  conversation in its AugLoop session and that session is gone, a turn with this callback ends
   *  without a result, and one without it opens a new conversation that has its text alone. The
   *  caller of a turn that was called while an earlier turn of the same OfficeAgentSession was
   *  going isn't told of a conversation that turned out to be lost at the earlier turn: the later
   *  turn goes into a new conversation, without the history. */
  onConversationLost?: () => void;
}

/**
 * One conversation, driven a turn at a time: ModelSession on Chat, AetherSession
 * on the agent runtime (Cowork, Code), OfficeAgentSession on an Office app's
 * agent. The proxy's handler works through this.
 */
export interface TurnSession {
  readonly sessionId: string;
  /** The current upstream conversation. */
  readonly conversationId: string;
  /** Turns sent in it; 0 means the next turn opens it. */
  readonly turnCount: number;
  run(
    text: string,
    model?: string,
    signal?: AbortSignal,
    useAgent?: boolean,
    images?: string[],
    waitForBudget?: () => Promise<{ waitedMs: number }>,
    turn?: TurnOptions,
  ): Promise<CopilotStream>;
  /** Continue in a fresh upstream conversation. */
  newConversation(): void;
  /** Re-resolve the tool agent; true when it changed (Chat only). */
  refreshAgent(): Promise<boolean>;
  reset(): void;
  /** The pool drops this conversation for good. */
  close?(): void;
}

/**
 * A stateful session for running M365 Copilot.
 * Manages auth, agent resolution, and conversation continuity.
 * String in, stream out.
 *
 * The same sessionId and conversationId are reused across CopilotSession
 * reconnections so M365 finds the existing server-side conversation
 * instead of creating a new one.
 */
export class ModelSession implements TurnSession {
  private resolveToken: () => Promise<string>;
  private useAgent: boolean;
  private temporaryChat: boolean;
  private copilotSession: CopilotSession | null = null;
  private cachedAgentId: string | null | undefined = undefined;

  /** Stable IDs reused across CopilotSession reconnections. */
  readonly sessionId: string = crypto.randomUUID();
  private _conversationId: string = crypto.randomUUID();
  /** Current M365 ConversationId (the throttle/Disengage state keys on this). */
  get conversationId(): string { return this._conversationId; }
  /**
   * Rotate to a FRESH conversation. A conversation that has Disengaged appears to
   * STAY Disengaged (a clean retry in the same conversation kept refusing), so the
   * Disengage-recovery retry needs a new ConversationId, not just a different prompt.
   * See docs §10 F22.
   */
  newConversation(): void {
    this._conversationId = crypto.randomUUID();
    this.reset();
  }

  constructor(options: ModelSessionOptions = {}) {
    this.resolveToken = options.getToken ?? getToken;
    this.useAgent = options.useAgent !== false;
    this.temporaryChat =
      options.temporaryChat ?? !envFlag("M365_SAVE_HISTORY");
  }

  /** Number of turns completed in this session */
  get turnCount(): number {
    return this.copilotSession?.turnCount ?? 0;
  }

  /** Agent id baked into the current copilotSession (undefined = no agent). */
  private currentAgentId: string | undefined = undefined;

  private createCopilotSession(agentId: string | undefined): CopilotSession {
    return new CopilotSession({
      agentId,
      sessionId: this.sessionId,
      conversationId: this.conversationId,
      temporaryChat: this.temporaryChat,
    });
  }

  /**
   * Send text to M365 Copilot and stream back the response.
   *
   * `useAgent` decides whether THIS turn attaches the tool-calling Copilot Studio
   * agent (`threadLevelGptId`). The handler passes `false` for tool-less requests
   * — the agent is only needed to coerce tool-call output — and for tool requests
   * on tones that don't serve with it (`toneUsesToolAgent`: Claude, GPT-6; with
   * the agent attached, GPT-6, and Claude on a non-premium account, were a dead
   * route in October 2026, and in June Claude was silently routed to GPT —
   * docs/hypotheses.md H8.6, §22). Plain chat therefore always
   * gets the real model the tone selects.
   *
   * If `signal` aborts (the HTTP client disconnects) the in-flight turn is
   * cancelled by sending M365's Stop frame, mirroring the real UI's Stop button.
   *
   * `waitForBudget` waits until the account's turn budget can afford one more
   * turn (M365_AVOID_THROTTLING; awaitTurnBudget). The caller waits before it
   * calls run(); run() waits again before the reconnect's turn. It throws
   * TurnBudgetHold rather than wait too long.
   *
   * `turn.onReasoning` receives the model's chain of thought as it streams.
   */
  async run(
    text: string,
    model: string = "m365-copilot",
    signal?: AbortSignal,
    useAgent: boolean = true,
    images: string[] = [],
    waitForBudget: () => Promise<{ waitedMs: number }> = () => awaitTurnBudget({ signal }),
    turn: TurnOptions = {},
  ): Promise<CopilotStream> {
    let token = await this.resolveToken();
    // Image input (#39): upload each image for this conversation; the message points at them.
    // Any other data URL is a document, which goes to OneDrive like the web client's (file-upload.ts).
    // A failed upload is said in the text, so the model doesn't answer about a file it never got.
    const annotations: (ImageAnnotation | FileAnnotation)[] = [];
    for (const url of images) {
      const isImage = !/^data:(?!image\/)/i.test(url);
      try {
        annotations.push(isImage ? await uploadImage(token, this.conversationId, url) : await uploadFile(url));
      } catch (err: any) {
        if (err instanceof CachePersistenceError) throw err;
        const what = isImage ? "image" : "file";
        log.info(`${isImage ? "Image" : "File"} upload failed: ${err.message}`);
        text += `

(Note: an attached ${what} could not be passed on — ${err.message.slice(0, 120)}. Don't describe it; say it didn't arrive.)`;
      }
    }
    const wantAgent = this.useAgent && useAgent;

    // Resolve agent ID lazily (persists across resets), only when wanted.
    if (wantAgent && this.cachedAgentId === undefined) {
      try {
        this.cachedAgentId = await getOrCreateAgent();
        if (this.cachedAgentId) log.info(`Using agent: ${this.cachedAgentId}`);
        else log.info("No agent available");
      } catch (error) {
        if (error instanceof CachePersistenceError) throw error;
        this.cachedAgentId = null;
      }
    }
    const agentForTurn = wantAgent ? (this.cachedAgentId ?? undefined) : undefined;

    // Create (or recreate) the session when missing or when this turn's
    // agent-ness differs from the current session's — switching the agent on/off
    // changes routing, so the WS session must carry the right threadLevelGptId.
    if (!this.copilotSession || this.currentAgentId !== agentForTurn) {
      this.copilotSession = this.createCopilotSession(agentForTurn);
      this.currentAgentId = agentForTurn;
    }

    log.info(`run: model=${model}, agent=${agentForTurn ?? "none"}, turn=${this.copilotSession.turnCount}, sid=${this.sessionId}, cid=${this.conversationId}, text=${JSON.stringify(trunc(text, 200))}`);

    // Match the GUI: on the agent-less path, image gen is always available, so a
    // plain "draw me an image" produces one with no special mode (§14). Kept OFF on
    // the tool-calling agent path — image optionsSets are agent-less, and we don't
    // want the image tool competing with fenced tool-call emission. Opt out with
    // M365_NO_IMAGE_GEN for a pure-text agent-less turn.
    const turnOpts = {
      generateImages: !agentForTurn && !envFlag("M365_NO_IMAGE_GEN"),
      images: annotations,
      onReasoning: turn.onReasoning,
      reasoningEffort: turn.reasoningEffort,
    };

    try {
      return await this.copilotSession.chat(token, text, model, signal, turnOpts);
    } catch (err: any) {
      // Session might be stale — reconnect with same IDs
      log.info("Session error, reconnecting:", err.message);
      if (signal?.aborted) throw new DOMException("Aborted", "AbortError");
      if (/EAI_AGAIN|ENOTFOUND|ECONNRESET|ECONNREFUSED|ETIMEDOUT|ENETUNREACH/.test(String(err?.message))) {
        await reconnectDelay(signal);
      }
      // The reconnect is one more upstream turn, so it waits on the budget too:
      // otherwise it skips the wait and its recordTurn takes the grant of a turn
      // another request was let through for (#77). A token held through a long
      // wait may be near its end, so fetch it again.
      if ((await waitForBudget()).waitedMs > 0) token = await this.resolveToken();
      if (signal?.aborted) throw new DOMException("Aborted", "AbortError");
      this.copilotSession = this.createCopilotSession(agentForTurn);
      this.currentAgentId = agentForTurn;
      return await this.copilotSession.chat(token, text, model, signal, turnOpts);
    }
  }

  /**
   * Force a re-resolution of the tool-calling agent against the tenant and
   * reconnect if it changed. Recovers from the "deleted-agent trap": a
   * long-lived host caches its agent id for the whole process lifetime, so once
   * that agent is deleted from the tenant (e.g. by a newer-build's cleanup) it
   * would otherwise send `threadLevelGptId` at a dead bot forever and get empty
   * replies. Call this on an empty upstream reply before retrying. No-op when
   * the session isn't using an agent. Returns true if the agent id changed (and
   * the session was dropped to reconnect), so the caller can resend the original
   * prompt to the fresh agent.
   */
  async refreshAgent(): Promise<boolean> {
    if (!this.useAgent) return false;
    try {
      const fresh = await getOrCreateAgent({ forceRefresh: true });
      if (fresh !== this.cachedAgentId) {
        log.info(`Agent refreshed: ${this.cachedAgentId ?? "none"} -> ${fresh ?? "none"}`);
        this.cachedAgentId = fresh;
        this.copilotSession = null; // reconnect so the new agent id takes effect
        this.currentAgentId = undefined;
        return true;
      }
    } catch (err: any) {
      if (err instanceof CachePersistenceError) throw err;
      log.info(`Agent refresh failed: ${err.message}`);
    }
    return false;
  }

  /**
   * Reset the CopilotSession. Next run() reconnects with the same
   * sessionId/conversationId. Also drops the cached agent id so the next run()
   * re-resolves it (cheap cache fast-path in the normal case).
   */
  reset() {
    this.copilotSession = null;
    this.cachedAgentId = undefined;
    this.currentAgentId = undefined;
  }
}
