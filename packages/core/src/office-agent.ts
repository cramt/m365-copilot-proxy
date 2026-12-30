import { randomUUID } from "node:crypto";
import { homedir } from "node:os";
import { join } from "node:path";
import { untilAborted } from "./abort.js";
import { APOLOGY, AugLoopConnection, SESSION_PROTOCOL, apologyReason, typeHeader, type AugLoopClient, type Json } from "./augloop.js";
import { getToken } from "./auth.js";
import { type CapturedImage, type CopilotStream } from "./copilot.js";
import { HISTORY_TIMEOUT_MS, deleteCopilotChats, listCopilotChats, type HistoryList } from "./copilot-history.js";
import { envFlag } from "./env-flags.js";
import { createLogger, trunc } from "./log.js";
import { allowancesLeft, noteAllowanceCount, noteMeteredTurn, refreshAllowances } from "./metering.js";
import type { TurnOptions, TurnSession } from "./model.js";
import { activePriorityAccessExhaustion, exhaustionOfAllowance, forgetPriorityAccessExhaustion, meteredAllowance, notePriorityAccessExhausted, type MeteredBudget, type PriorityAccessExhaustion } from "./priority-access.js";
import { RuntimeLedger, type LedgerEntry } from "./runtime-ledger.js";
import { readMetering } from "./session.js";
import { awaitTurnBudget, recordThrottle, recordTurn } from "./turn-budget.js";

const log = createLogger("office-agent");

// --- The Office apps' Copilot agent ------------------------------------------------
//
// The Copilot pane of an Office app for the web runs on a workflow of AugLoop,
// over the session that augloop.ts keeps (docs/m365-copilot-api.md §15): the
// panes of Word and Excel on the OfficeAgent workflow (`AugLoop_OfficeAgent_*`),
// and PowerPoint's pane on another one (powerpoint-agent.ts). Each app has a
// model picker and allowances of its own: a turn on its Opus 5.5 or Sonnet 5.5
// entry isn't counted by the priority access of Chathub's models. This file is
// what any app's agent needs: the session, what a turn on any workflow needs
// (its timers, its second send and a stop, for example), the model contract, the
// allowances and the chats in the user's history. What belongs to one app is an
// OfficeAgentApp (word-agent.ts, excel-agent.ts, powerpoint-agent.ts), and what
// is particular to a workflow is an OfficeAgentWorkflow: the OfficeAgent workflow
// is OFFICE_AGENT_WORKFLOW below, and what follows describes it.
//
// A turn is one `OfficeAgentSignal`: the message, and an AppContext annotation
// that names the app, the model (`selectedModel`), its reasoning level and the
// mode. The proxy leaves out what belongs to a document or to the user's
// tenant: the document's URL, its sensitivity label, the tenant's plugins, and
// search over the user's files and mail. The server keeps the conversation and
// finds it by its ID, so a later turn sends only its own message.
//
// The agent asks the client to run functions of the app (to read the open
// document, say), and the proxy answers each with what the app's entry gives
// for it. The answer comes as `OfficeAgentAnnotation`s: `Chat` ones carry the
// message in pieces, and `Progress` ones the model's reasoning, as
// `contentType: "ChainOfActions"` entries or `"ChainOfThought"` steps.

const AGENT = "AugLoop_OfficeAgent_";
const SIGNAL = `${AGENT}OfficeAgentSignal`;
const SIGNAL_BASES = ["AugLoop_MicrosoftAiPlugins_PluginFunctionInputSignal", "AugLoop_Signals_Signal"] as const;
const ANSWER = `${AGENT}OfficeAgentAnnotation`;
const INVOKE = `${AGENT}OfficeAgentInvokeFunctionAnnotation`;
const SET_CLP = `${AGENT}OfficeAgentSetClpAnnotation`;
const ADJUSTED = `${AGENT}OfficeAgentModelSelectionAdjustedAnnotation`;
const CONTRACT_SIGNAL = `${AGENT}OfficeAgentGetModelContractSignal`;
const CONTRACT = `${AGENT}OfficeAgentGetModelContractAnnotation`;
const PERMISSIONS_SIGNAL = `${AGENT}OfficeAgentGetUserPermissionsSignal`;
const PERMISSIONS = `${AGENT}OfficeAgentUserPermissionsAnnotation`;

/** The OfficeAgent annotations a session activates, its AugLoopClient's `annotations`: the six that the proxy reads or answers (Word's pane and Excel's pane each activated thirteen of the workflow on 2026-12-27, docs/hypotheses.md §82 F248). */
export const OFFICE_AGENT_ANNOTATIONS: readonly string[] = [INVOKE, SET_CLP, ANSWER, PERMISSIONS, CONTRACT, ADJUSTED];
/** Those whose failures the server reports as apologies: its AugLoopClient's `apologies`. */
export const OFFICE_AGENT_APOLOGIES: readonly string[] = [ANSWER];

// --- An app and its models ------------------------------------------------------------

/** One entry of an app's model picker. */
export interface OfficeAgentModel {
  /** The proxy's name for the model, as `<base>(<backend>)` names it. */
  base: string;
  /** The entry's model ID, sent as the AppContext's `selectedModel` (on PowerPoint's workflow as the signal's `agentModelType`). */
  selectedModel: string;
  /** The reasoning level the entry carries, sent as `reasoningEffort` (on PowerPoint's workflow as `effort`) when the request names none. */
  effort?: string;
  /** The lowest level that the server ran a turn on the entry at, when a turn at a lower one failed or ran at the entry's own level; a request's lower level goes as this one. */
  minEffort?: string;
  /** The entry's names in the picker, and its family, as the model contract carries them. */
  label: string;
  buttonLabel?: string;
  family: "Claude" | "GPT";
  /** The allowance the entry's turns count on (METERED_BUDGETS): one with keys in Chathub's metering map, or one that only the app's model contract counts. */
  budget?: MeteredBudget;
  /** M365 bills the entry's turns by Copilot credits (the contract's `isUbb`). */
  credits?: true;
  /** The app's pane offers the entry; the others the proxy sends on its own. */
  listed: boolean;
  /**
   * False for an entry whose turns go without the pane's Chat mode. In that mode
   * the agent tells the model that it can change nothing. Word's GPT-6.1 Sol,
   * GPT-5.6 and GPT-5.5 then answered most of a client's requests to change a file
   * with "Chat mode can't edit `config.json`" or the like, and its Opus 4.8 most of
   * those that take a command with "I can't run terminal commands". Without it they
   * write the client's tool block (docs/hypotheses.md §78 F236, F242). But without
   * it, and without tools, the agent takes a request to write a text for an edit of
   * the open document, and asks the client to begin one (F243).
   */
  chatMode?: false;
  /** Tokens (o200k) one turn on it has been seen to carry, in the mode its turns go in; absent when not measured. */
  window?: number;
}

/** What a function that the agent asks the client to run is answered with: a text (`text/plain`), or content of another type. */
export type OfficeAgentFunctionResult = string | { contentType: string; content: string };

/** What an Office app's pane sends that is the app's own. */
export interface OfficeAgentApp {
  /** The backend's name in a model ID, for example `word`. */
  backend: string;
  /** The app's name as its pane writes it: the AppContext's `app`, the permission check's `agentId` (`Word`). The signals of PowerPoint's workflow carry neither. */
  name: string;
  /** The app's AugLoop session: its client metadata, flights and annotations. */
  client: AugLoopClient;
  /** The models its picker offers, and the ones the proxy sends on its own. */
  models: readonly OfficeAgentModel[];
  /** The allowance that turns on an ID outside `models` count on, by the ID in lower case. */
  otherBudgets?: Readonly<Record<string, MeteredBudget>>;
  /** The app's name in the model contract (`appName`). */
  contractApp: string;
  /** False for an app whose pane names the contract's entries by their model ID alone: Excel's entries have no `entryId`. */
  contractEntryIds?: false;
  /** The chat signal's AppContext fields that are the app's own (the OfficeAgent workflow). */
  context?: {
    clientSurface: string;
    /** The pane's mode in which the agent answers in chat and edits no document. */
    interactionMode: string;
    /** What the pane says its client can show. */
    clientFeatures: readonly string[];
  };
  /** What else the pane's chat signal carries on every turn, as far as it names no document and no value of the tenant (the OfficeAgent workflow). */
  signal?: {
    /** The kinds of capability that the signal lists (`capabilities`); the proxy sends each one empty. */
    capabilities: readonly string[];
    /** More fields of the message (`content`). */
    content?: Json;
    /** More fields of the signal's body (Excel's `appMetadata`). */
    body?: Json;
  };
  /**
   * What each function the agent asks the client to run is answered with, by
   * `<namespace>.<functionName>`: a text, content of another type, or what a
   * function gives for the request's `argumentsJson` (the OfficeAgent workflow).
   */
  functions?: Readonly<Record<string, OfficeAgentFunctionResult | ((argumentsJson: string) => OfficeAgentFunctionResult)>>;
  /** What the app's history pane sends to list and delete its chats. */
  history: { source: string; productThreadType: string; scenario: string };
  /** The workflow that the app's pane runs on, for one that isn't the OfficeAgent workflow. */
  workflow?: OfficeAgentWorkflow;
}

/** An app whose pane runs on the OfficeAgent workflow: it has the three fields that only that workflow reads (`context`, `signal`, `functions`). */
export type OfficeAgentWorkflowApp = OfficeAgentApp & Required<Pick<OfficeAgentApp, "context" | "signal" | "functions">>;

/** What ended a turn, in the form of the `chat` backend's `result`: `Success`, `Throttled`, `OutOfCredits`, `InternalError`, and two values that no turn of the `chat` backend has: `Forbidden` and `Disengaged` (resultOfStatus). */
export type OfficeAgentTurnResult = { value: string; errorCode?: string; message?: string };

/**
 * What an app's pane and its agent send each other over an AugLoop session: the
 * types of the signals and annotations, and what a turn's annotations mean. What
 * else a turn needs (its session, its timers, a stop, the deletion of its chat)
 * is the same for every workflow: OfficeAgentSession has it.
 */
export interface OfficeAgentWorkflow {
  /** The chat signal: what a turn is sent as, and what its cancel names. `itemIsRequest` for a workflow whose signal's item carries the ID of its request. */
  signal: { type: string; bases: readonly string[]; itemIsRequest?: true };
  /** The model contract's signal, and the annotation that answers it. */
  contract: { type: string; bases: readonly string[]; annotation: string };
  /** Whether a turn reads the items of an annotation of this type. */
  reads(annotationType: string): boolean;
  /** Ask what the account may use, as the pane does when it opens. The answer goes to the log, where it can explain a refusal. */
  askPermissions(app: OfficeAgentApp, c: AugLoopConnection): void;
  /** What a session needs before its first turn. Rejects when the session can then take no turn. */
  prepare?(app: OfficeAgentApp, c: AugLoopConnection, signal?: AbortSignal): Promise<void>;
  /**
   * True for an agent that keeps a conversation in the AugLoop session it began
   * in: another session has nothing of it under the same conversation ID. The
   * session's connection then stays open longer without a turn
   * (CONVERSATION_SESSION_IDLE_MS), and a turn that could only go on another
   * session is one whose conversation the service has lost.
   */
  conversationInSession?: true;
  /**
   * For an agent whose model takes a message that carries nothing but tools'
   * outputs for a message without a request: the line that goes after the
   * outputs, as the user's words, so that the message asks for something.
   */
  afterOutputs?: string;
  /**
   * Whether a reply, given with its whole text, is taken for the agent's remark
   * that the message asked for no change to the app's document. Such a remark
   * came in place of the model's answer, and a caller can ask for the answer
   * again. The function goes by the reply's wording and length, so a short answer
   * that has such a sentence in it is taken for the remark too.
   */
  documentRemark?(reply: string): boolean;
  /** One turn: the body of its signal, and what its annotations mean. */
  turn(t: OfficeAgentTurnContext): OfficeAgentTurnReader;
}

/** What a workflow's reader has of the turn it reads, and what it tells the session. */
export interface OfficeAgentTurnContext {
  app: OfficeAgentApp;
  model: OfficeAgentModel;
  /** The reasoning level the turn goes with, when it has one. */
  effort: string | undefined;
  /** The turn's text. */
  text: string;
  /** The turn's number in its conversation, from 0: for the log. */
  n: number;
  /** Whether the agent may search the web; undefined for the pane's own default. */
  webSearch: boolean | undefined;
  /** The turn's stream. */
  out: OfficeAgentTurn;
  /** The session that the turn's signal last went on. */
  connection(): AugLoopConnection;
  /** The ID of the request that the signal last sent carries. */
  requestId(): string;
  /** Whether the turn is stopped: by its caller, or by `cancel`. */
  stopped(): boolean;
  /** The agent sent something for the turn's request: the turn is answered from here on. */
  heard(): void;
  /** Something of the turn came that isn't the agent's answer to its request. */
  seen(): void;
  /** The client sent a message for the turn (a function's result). */
  sent(): void;
  /** The conversation that the server names for the turn. */
  follow(id: unknown): void;
  /** The conversation takes its next turn (after a stop). */
  ready(): void;
  /** End the turn with a result. Text that came is removed unless the result is `Success`. */
  end(result: OfficeAgentTurnResult, messageType?: string | null): void;
  /** End the turn's stream without a result: for a turn that the caller stopped. */
  finish(): void;
  /** Stop the signal's workflow, as the pane's Stop button does. */
  cancel(): void;
}

/** What a workflow gives for one turn. */
export interface OfficeAgentTurnReader {
  /** The chat signal's body for one send of the turn. */
  signal(ids: { requestId: string; conversationId: string; clientConversationId: string }): Json;
  /** One item of an annotation whose type the workflow reads: the annotation's type, and the item's body. */
  item(annotationType: string, body: Json): void;
  /**
   * True while the agent has acknowledged the turn's signal and not begun the
   * turn: after the acknowledgement it sometimes sends nothing of its own work
   * for minutes. Such a turn is sent again on a new session as one that nothing
   * came for is (after FIRST_ANSWER_MS, or when its connection closes). On the
   * last session that the turn may go to (FIRST_ANSWER_SENDS) it isn't given up
   * after that time: the agent can still begin it.
   */
  waiting?(): boolean;
  /** Whether a message that comes after a stop says that the conversation takes its next turn; absent for a workflow whose conversation takes one at once. */
  readyAfterStop?(message: Json, requestId: string): boolean;
  /** Called once when the turn has ended, with its result, or null for one that was stopped or that failed without one. */
  ended?(result: OfficeAgentTurnResult | null): void;
}

/** The workflow of an app's pane. */
export function officeAgentWorkflowOf(app: OfficeAgentApp): OfficeAgentWorkflow {
  return app.workflow ?? OFFICE_AGENT_WORKFLOW;
}

/** The picker's first entry: the server chooses the model, and the model contract has no entry for it. */
const AUTO = "Auto";

/**
 * An app's entry for a model: by the proxy's name for it, or by the ID its
 * turns send. Any other name goes to the agent as `selectedModel` itself, so a
 * probe can send an ID the table doesn't have. Its turns go in the mode of the
 * table's first entry on the same allowance, or else of `Auto`: Word's agent
 * answers an ID that it doesn't know as it answers `Auto`, and Excel's agent
 * answers it with another model (docs/hypotheses.md §78 H78a, §82 F252).
 */
export function officeAgentModelFor(app: OfficeAgentApp, model: string): OfficeAgentModel {
  const id = model.trim();
  const known = app.models.find((m) => m.base === id.toLowerCase() || m.selectedModel.toLowerCase() === id.toLowerCase());
  if (known) return known;
  const budget = app.otherBudgets?.[id.toLowerCase()];
  const like = app.models.find((m) => budget && m.budget === budget) ?? app.models.find((m) => m.selectedModel === AUTO);
  return { base: id, selectedModel: id, label: id, family: /claude|opus|sonnet|fable|anthropic/i.test(id) ? "Claude" : "GPT", listed: false, ...(budget ? { budget } : {}), ...(like?.chatMode === false ? { chatMode: false } : {}) };
}

// --- Its allowances ---------------------------------------------------------------------
//
// What is left of a model's allowance is kept in metering.ts, under the names
// that METERED_BUDGETS gives its two counts: from the app's model contract
// (below), which costs no turn, from the proxy's own turns, and from Chathub's
// metering map, where a turn that the proxy sends for a request brings one that
// has keys of those names (none has for the allowances of Excel's agent or of
// PowerPoint's agent). That it is used up is also known from the server's own
// refusal of a turn. A request acts on what is known when it comes, and waits
// for none of them.

/** The key a used-up allowance is remembered under (priority-access.ts): its budget, which two
 *  models can share, or the app's backend and the model's own ID (`word:Gpt5Slot15`). */
function allowanceKey(app: OfficeAgentApp, model: OfficeAgentModel): string {
  return model.budget ?? `${app.backend}:${model.selectedModel}`;
}

/**
 * Have what is left of a model's allowance found out for later requests, where no
 * turn of the agent's does it. Returns at once.
 *
 * - The app's model contract has the count of a model that it counts, and a
 *   turn has it asked again once its last answer is 5 minutes old
 *   (contractEntryFor): no turn is sent here for such a model.
 * - A Chathub turn reads a map only for a model whose entry the contract, asked
 *   on this UTC day, has as `available` and without a count, on an account whose
 *   contract counts other entries, and for an allowance with keys in the map
 *   (metering.ts says when). A premium account's contract counted every model
 *   of Word's agent, of Excel's agent and of PowerPoint's agent that has an
 *   allowance here and that it served, and a non-premium account's contract
 *   counted none (docs/hypotheses.md §82 F250, §83 F256, §85 F265): that turn
 *   goes on no account tried. It waits for the day's first answer of the
 *   contract about the model, and none goes after a failed ask: a request that
 *   comes a minute or more after it has the contract asked again.
 * - A caller sends no turn on a model that is used up (officeAgentUsedUp), so the
 *   model has none to ask the contract with. The contract is then asked on a
 *   connection of its own, at most once in the pane's 5 minutes (a minute after an
 *   ask that failed): the count can have been wrong, or have been taken just before
 *   the allowance started again, or the account can pay with credits by now.
 *
 * Nothing is asked for a model that counts on no allowance. One that the server refused
 * for a used-up allowance stays refused until its reset, or, for an entry of the
 * picker, until an ask for another model shows that the account can pay with credits.
 */
export function refreshOfficeAgentAllowance(
  app: OfficeAgentApp,
  model: string,
  /** What sends the turn, what says whether the turn budget has room for it, and what gets the token for the contract's connection; tests give their own. */
  how: { read?: () => Promise<Record<string, number> | null>; spare?: () => boolean; getToken?: () => Promise<string> } = {},
): void {
  const m = officeAgentModelFor(app, model);
  if (!m.budget) return;
  const { budget } = m;
  const read = () => {
    const entry = todays(contracts.get(app.backend)?.get(m.selectedModel))?.entry;
    if (!entry || contractHasNoAllowances(app) || contractCount(entry) !== null || contractResult(app, entry) !== null) return;
    refreshAllowances(budget, how.read ?? (async () => readMetering(await getToken())), Date.now(), how.spare);
  };
  const key = askKey(app, m);
  if (todays(contracts.get(app.backend)?.get(m.selectedModel))) read();
  else readsWaiting.set(key, (readsWaiting.get(key) ?? new Map()).set(budget, read));
  if (!officeAgentUsedUp(app, model)) return;
  refreshContract(app, m, async () => {
    const c = await AugLoopConnection.open({ client: app.client, getToken: how.getToken });
    try {
      await askContract(app, c, m);
    } finally {
      c.close();
    }
  });
}

/**
 * Whether a model's allowance is known to be used up, and until when: the server
 * refused a turn for it, or one of its two counts is 0 and the other isn't (where
 * the model contract's count is all that is known of it, that one count). The
 * counts alone refuse only an account that the contract has said can't pay with
 * Copilot credits and whose contract reports allowances for its picker entries:
 * M365 served one that can with its keys at 0 (docs/hypotheses.md §73 F214).
 */
export function officeAgentUsedUp(app: OfficeAgentApp, model: string, now: Date = new Date()): PriorityAccessExhaustion | null {
  const m = officeAgentModelFor(app, model);
  const refused = activePriorityAccessExhaustion(allowanceKey(app, m), now);
  if (refused || !m.budget || paysWithCredits(app) !== false || contractHasNoAllowances(app)) return refused;
  return exhaustionOfAllowance(m.budget, meteredAllowance(allowancesLeft(app.backend, now.getTime()), m.budget), now);
}

/** Remember that the server refused a turn on a model for its used-up allowance. */
export function noteOfficeAgentUsedUp(app: OfficeAgentApp, model: string, exhaustion: PriorityAccessExhaustion): void {
  notePriorityAccessExhausted(allowanceKey(app, officeAgentModelFor(app, model)), exhaustion);
}

/** The levels the OfficeAgent workflow takes as `reasoningEffort`, and PowerPoint's workflow as `effort`, lowest first. On PowerPoint's workflow a turn at `none` ran at the entry's own level (docs/hypotheses.md §85 F264). */
const EFFORTS: readonly string[] = ["none", "low", "medium", "high", "xhigh", "max"];

/**
 * The reasoning level a turn is sent with: the request's `reasoning_effort`
 * when it is one of the workflow's levels (`minimal` as `low`, and Codex's
 * `ultra`, its level above `max`, as `max`), else the entry's own; undefined
 * when neither names one, and the turn then goes without a level. A level
 * below the entry's lowest (`minEffort`) goes as that one.
 */
export function officeAgentEffort(model: OfficeAgentModel, requested: string | undefined): string | undefined {
  const e = requested?.trim().toLowerCase();
  const asked = e === "minimal" ? "low" : e === "ultra" ? "max" : e;
  if (!asked || !EFFORTS.includes(asked)) return model.effort;
  return model.minEffort && EFFORTS.indexOf(asked) < EFFORTS.indexOf(model.minEffort) ? model.minEffort : asked;
}

// The pane's picker gives an entry one level and no list of the levels the
// entry takes. A turn at a level its entry doesn't take ends in the agent's
// generic failure 6 s later (Word's GPT-6.2 Sol at `none`, 2026-12-21,
// docs/hypotheses.md §78), and that failed turn took no unit of the allowance.
// So a level is remembered once a short turn failed that way with it, and the
// entry's turns go with the entry's own level in its place for a while: a
// request that is sent again after the failure is the first.

/** How long a level that an entry's turn failed with is left out of its turns. */
const EFFORT_REFUSAL_MS = 3_600_000;
/**
 * The generic failure of a turn at least this long isn't taken as a refused
 * level: the turn can be too long for the model. The session's refusal of a
 * message as too large (413) names no message: it is taken for the refusal of a
 * turn's signal when the turn has had no answer and its text has at least this
 * many bytes (OFFICE_AGENT_MESSAGE_TOO_LARGE).
 */
export const OFFICE_AGENT_LONG_TURN_CHARS = 1_000_000;
/**
 * The error code of a turn whose signal the session refused as too large. AugLoop
 * answered a signal of 3.0M characters, and one of 3.4M, 0.3 s later with
 * `ErrorResponse {error: "413 payload too large", code: 413}`, which names no
 * message (4 signals of 4 on PowerPoint's sessions, 2026-12-28, and a signal of
 * 3.0M characters on a session of Word's agent, 2026-12-29).
 */
export const OFFICE_AGENT_MESSAGE_TOO_LARGE = "message_too_large";
/** Until when each level is left out, by `<backend>:<model ID>:<level>`: one process serves one account. */
const refusedEfforts = new Map<string, number>();

/** Forget the levels that turns failed with (tests). */
export function resetOfficeAgentEfforts(): void {
  refusedEfforts.clear();
}

function effortRefused(app: OfficeAgentApp, model: OfficeAgentModel, level: string): boolean {
  const key = `${app.backend}:${model.selectedModel}:${level}`;
  const until = refusedEfforts.get(key);
  if (until === undefined) return false;
  if (Date.now() < until) return true;
  refusedEfforts.delete(key);
  return false;
}

/** The level a turn on `model` goes with: the request's (officeAgentEffort), or the entry's own in place of one its turns failed with. */
function turnEffort(app: OfficeAgentApp, model: OfficeAgentModel, requested: string | undefined): string | undefined {
  const asked = officeAgentEffort(model, requested);
  return asked && asked !== model.effort && effortRefused(app, model, asked) ? model.effort : asked;
}

// --- Signals -------------------------------------------------------------------------

/**
 * The body of the chat signal for one turn, as an app's pane sends it, in its
 * Chat mode or without it. Left out of what the pane sends: the open document
 * (`FileUrl`, and in Excel's signal `provisionedFileMetadata` and the
 * `activeDocumentMetadata` of its `appMetadata`), its sensitivity label
 * (`xMetadata`), and the tenant's plugins and the pane's skills
 * (`capabilities`). `enterpriseSearch` goes as `false`: the pane turns it on,
 * and it would let the agent answer from the user's files and mail.
 * `isConversationHandoff: false` goes for every app, as Word's pane sends it;
 * Excel's pane sent no such field, and its agent answers the turns that have it.
 */
export function officeAgentChatSignal(app: OfficeAgentApp, o: {
  query: string;
  selectedModel: string;
  effort?: string;
  requestId: string;
  /** The server's ID for the conversation; empty on its first turn. */
  conversationId: string;
  /** The client's own ID for the conversation, the same on each of its turns. */
  clientConversationId: string;
  /** Whether the agent may search the web (the pane's switch; on by default there). */
  webSearch?: boolean;
  /** False sends the turn without the pane's Chat mode (OfficeAgentModel.chatMode). */
  chatMode?: boolean;
}): Json {
  const { context, signal } = app;
  if (!context || !signal) throw new Error(`${app.name} has no context or no signal: the chat signal of the OfficeAgent workflow needs both`);
  const chat = o.chatMode !== false;
  return {
    conversationId: o.conversationId,
    clientConversationId: o.clientConversationId,
    requestId: o.requestId,
    content: {
      messageType: "Chat",
      query: o.query,
      messageAnnotations: [{
        id: "app-context",
        messageAnnotationType: "AppContext",
        text: "",
        messageAnnotationSource: "ClientAnnotated",
        messageAnnotationMetadata: {
          app: app.name,
          selectedModel: o.selectedModel,
          clientSurface: context.clientSurface,
          inferenceMode: "standard",
          ...(o.effort ? { reasoningEffort: o.effort } : {}),
          webSearch: o.webSearch !== false,
          enterpriseSearch: false,
          isAgentInChatMode: chat,
          ...(chat ? { interactionMode: context.interactionMode } : {}),
          source: ["keyboard"],
          clientFeatures: [...context.clientFeatures],
          isConversationHandoff: false,
        },
      }],
      H_: typeHeader(`${AGENT}OfficeAgentMessage`, [`${AGENT}OfficeAgentRequest`]),
      ...signal.content,
    },
    capabilities: Object.fromEntries(signal.capabilities.map((kind) => [kind, []])),
    isNewConversation: !o.conversationId,
    ...signal.body,
    isAgentInChatMode: chat,
  };
}

/** One entry of the model contract, as the app's pane sends it: with an `entryId` that names the entry's level, or by its model ID alone. */
function contractEntry(app: OfficeAgentApp, m: OfficeAgentModel, effort: string | undefined): Json {
  return {
    modelId: m.selectedModel,
    ...(app.contractEntryIds === false ? {} : { entryId: `${m.selectedModel}:${effort ?? "default"}` }),
    displayName: m.label,
    buttonLabel: m.buttonLabel ?? m.label,
    family: m.family,
    availabilityState: "available",
    isDefault: false,
    ...(effort ? { defaultReasoningLevel: effort } : {}),
  };
}

/**
 * The body of the model contract an app's pane sends when it opens: its
 * picker's entries, each `available`, and the turn's own entry when the picker
 * hasn't got it. The server answers each with what the account may do with it.
 */
export function officeAgentContractSignal(app: OfficeAgentApp, requestId: string, extra?: OfficeAgentModel): Json {
  const inContract = (m: OfficeAgentModel) => m.listed && m.selectedModel !== AUTO;
  const entries = app.models.filter(inContract).map((m) => contractEntry(app, m, m.effort));
  if (extra && extra.selectedModel !== AUTO && !app.models.some((m) => inContract(m) && m.selectedModel === extra.selectedModel)) entries.push(contractEntry(app, extra, extra.effort));
  return { appName: app.contractApp, requestId, models: entries };
}

// --- The answer -----------------------------------------------------------------------

type TurnResult = OfficeAgentTurnResult;

/**
 * What a message's `completed` annotation adds to its pieces (the texts of its
 * `working` annotations, joined): nothing when its text is the message again,
 * the rest of the message when its text is that rest and then the whole message
 * again, null when it is neither. The texts are compared without their
 * whitespace, because the repeat can lack some of the spaces that the pieces
 * have (`count!= 1` for `count != 1`): it did in 55 of 718 replies on 2026-12-21
 * and 22, and in 185 of 849 on 2026-12-23. The pieces and the rest keep the
 * model's own.
 */
export function restOfMessage(pieces: string, completed: string): string | null {
  const all = completed.replace(/\s+/g, "");
  const sent = pieces.replace(/\s+/g, "");
  if (all === sent) return "";
  const n = (all.length - sent.length) / 2;
  if (!Number.isInteger(n) || n <= 0 || all !== all.slice(0, n) + sent + all.slice(0, n)) return null;
  // The rest ends with its n-th character that isn't whitespace.
  let seen = 0;
  for (let i = 0; i < completed.length; i++) {
    if (!/\s/.test(completed[i]!) && ++seen === n) return completed.slice(0, i + 1);
  }
  return null;
}

/**
 * A `ChainOfThought` annotation's text: a JSON object with a string `headerText`
 * and a `text`. Null for any other text, which is taken as it is.
 */
export function parseThought(raw: string): { header: string; text: string } | null {
  if (!raw.trimStart().startsWith("{")) return null;
  try {
    const v = JSON.parse(raw);
    if (typeof v?.headerText !== "string") return null;
    return { header: v.headerText.trim(), text: typeof v.text === "string" ? v.text : "" };
  } catch {
    return null;
  }
}

/** The status of the agent's generic failure: `Disengaged` with "Something went wrong. Please try again in a moment or start a new chat." */
const GENERIC_FAILURE = "AgentDisengaged";

/**
 * The account's own throttle (turn-budget.ts). On Word's agent it is the throttle
 * that refuses the account's turns on the `chat` backend too (docs/hypotheses.md
 * §78 F238); on Excel's agent and on PowerPoint's agent it has not been seen
 * (§82, §85).
 */
export const OFFICE_AGENT_USER_THROTTLED = "error_user_throttled";
/** The error code of a `Forbidden` turn that the agent would have answered with another model than the one asked for. */
export const OFFICE_AGENT_MODEL_NOT_SERVED = "model_not_served";
/** The statuses that end a turn with a throttle: the account's, a scenario's or a model's. Only the account's has been seen (2026-12-21 to 23). */
const THROTTLED = /^error_(?:throttled|user_throttled|scenario_throttled|llm_scenario_throttled|rdx_throttled|metering_enterprise_model_capacity_throttled|metering_enterprise_at_capacity)$/;

/**
 * A turn's result for a `responseStatus` of the OfficeAgent workflow. `complete` is
 * `Success`, a throttle `Throttled`, a refusal by the service's policy
 * `Disengaged`, used-up credits `Forbidden`, and anything else `InternalError`,
 * which the handler sends once more in a fresh conversation. On the `chat` backend
 * no turn's result has the values `Disengaged` and `Forbidden`.
 */
export function resultOfStatus(app: OfficeAgentApp, status: string, message?: string): TurnResult {
  if (status === "complete") return { value: "Success" };
  const detail = message ? { message } : {};
  if (THROTTLED.test(status)) return { value: "Throttled", errorCode: status, message: message ?? `${app.name}'s agent answered ${status}.` };
  if (status === "error_metering_consumer_credits_exhausted") return { value: "Forbidden", errorCode: status, message: `The credits for ${app.name}'s agent are used up (error_metering_consumer_credits_exhausted).` };
  if (/^error_(?:rai|dlp)_policy/.test(status)) return { value: "Disengaged", errorCode: status, ...detail };
  return { value: "InternalError", errorCode: status || "no_status", ...detail };
}

/** A used-up allowance in words, from the server's fields: "40 of 40 turns for the day". */
function allowanceText(r: Json): string {
  const period = r.limitingPeriod === "weekly" ? "week" : r.limitingPeriod === "monthly" ? "month" : "day";
  const unit = r.allowanceType === "credits" ? "credits" : "turns";
  const counts = typeof r.usedAllowance === "number" && typeof r.totalAllowance === "number" ? `${r.usedAllowance} of ${r.totalAllowance} ${unit} ` : "";
  return `${counts}for the ${period}`;
}

/**
 * What an `OfficeAgentModelSelectionAdjustedAnnotation` means for the turn it
 * comes on. The server sends one when another model would answer in place of
 * the one asked for (`effectiveSelection` names it: `auto`), and as a warning
 * before an allowance runs out (`effectiveSelection: "unchanged"`), which is
 * null here. A used-up turn allowance ends the turn `OutOfCredits`, as a used-up
 * priority access does on the `chat` backend, and a model billed by credits that
 * the account can't pay with ends it `Forbidden`.
 */
export function adjustmentResult(app: OfficeAgentApp, b: Json): TurnResult | null {
  const effective = typeof b.effectiveSelection === "string" ? b.effectiveSelection : "";
  if (!effective || effective === "unchanged") return null;
  const requested = typeof b.requestedModelId === "string" && b.requestedModelId ? b.requestedModelId : "the model asked for";
  const reason = typeof b.reason === "string" && b.reason ? b.reason : "model_selection_adjusted";
  if (reason === "billing_access_denied" || reason === "credit_exhausted") {
    return { value: "Forbidden", errorCode: reason, message: `M365 bills ${app.name}'s ${requested} by Copilot credits, and the signed-in account can't pay with them (${reason}); the server would have answered with ${effective}.` };
  }
  if (b.allowanceType === "turn" || /turn_limit$/.test(reason)) {
    return { value: "OutOfCredits", errorCode: reason, message: `${app.name}'s allowance for ${requested} is used up: ${allowanceText(b)} (${reason}); the server would have answered with ${effective}.` };
  }
  return { value: "InternalError", errorCode: reason, message: `${app.name}'s agent would have answered with ${effective} in place of ${requested} (${reason}).` };
}

/** What the contract's entry for a model means for a turn on it: a result that ends the turn unsent, or null to send it. */
export function contractResult(app: OfficeAgentApp, entry: Json | undefined): TurnResult | null {
  const r: Json = entry?.restriction && typeof entry.restriction === "object" ? entry.restriction : {};
  const id = String(entry?.modelId ?? "the model");
  if (entry?.availabilityState === "disabled_by_billing") {
    const reason = typeof r.reason === "string" && r.reason ? r.reason : "disabled_by_billing";
    const denied = typeof r.accessDenied?.reason === "string" ? `: ${r.accessDenied.reason}` : "";
    return { value: "Forbidden", errorCode: reason, message: `M365 bills ${app.name}'s ${id} by Copilot credits, and the signed-in account can't pay with them (${reason}${denied}); ${app.name}'s model contract marks it disabled_by_billing.` };
  }
  if (entry?.availabilityState === "disabled_by_usage") {
    const reason = typeof r.reason === "string" && r.reason ? r.reason : "disabled_by_usage";
    if (r.allowanceType === "credits") return { value: "Forbidden", errorCode: reason, message: `M365 bills ${app.name}'s ${id} by Copilot credits, and the signed-in account's are used up: ${allowanceText(r)} (${reason}); ${app.name}'s model contract marks it disabled_by_usage.` };
    return { value: "OutOfCredits", errorCode: reason, message: `${app.name}'s allowance for ${id} is used up: ${allowanceText(r)} (${reason}); ${app.name}'s model contract marks it disabled_by_usage.` };
  }
  return null;
}

// --- The model contract ----------------------------------------------------------------

/** How old an answer of the contract is when a turn has it asked again: as long as the pane keeps one. */
const CONTRACT_TTL_MS = 5 * 60_000;
/** How long an ask waits for its answer, which takes about 3 s (docs/hypotheses.md §78 F229). */
const CONTRACT_ANSWER_MS = 60_000;
/** How long after an ask that failed the next one goes. */
const ASK_AGAIN_MS = 60_000;
const DAY_MS = 24 * 3_600_000;

/**
 * What each app's contract last said of each model, by the app's backend and
 * then by model ID, with the time it was asked at: one process serves one
 * account. An answer has the picker's entries and the asking turn's own, so an
 * entry outside the picker is as old as the last ask for its model.
 */
const contracts = new Map<string, Map<string, { at: number; entry: Json }>>();
/** Until when no other ask goes, by askKey: while one waits for its answer, and for ASK_AGAIN_MS after one that failed. */
const contractHeld = new Map<string, number>();

/** The reads of a budget's counts that wait for the answer of an ask that names their model, by askKey and the budget (refreshOfficeAgentAllowance). */
const readsWaiting = new Map<string, Map<MeteredBudget, () => void>>();

/** What an ask that names a model is known by: the app's backend for an entry of the picker, which every ask names, and the model's ID too for any other, which only an ask for that model names. */
function askKey(app: OfficeAgentApp, model: OfficeAgentModel): string {
  return app.models.some((m) => m.listed && m.selectedModel === model.selectedModel) ? app.backend : `${app.backend}:${model.selectedModel}`;
}

/** Forget the contracts' answers (tests). */
export function resetOfficeAgentContracts(): void {
  contracts.clear();
  contractHeld.clear();
  readsWaiting.clear();
}

/** What the contract said of a model, when it said so this UTC day: the daily allowances start again at 00:00 UTC. */
function todays<T extends { at: number }>(kept: T | undefined): T | undefined {
  return kept && Math.floor(kept.at / DAY_MS) === Math.floor(Date.now() / DAY_MS) ? kept : undefined;
}

/**
 * What a contract's entry has of its model's allowance: the turns left of the one
 * of its two periods that has fewer. The entry carries what is used and the total
 * in `usageDetails`, and one that is used up in its `restriction`. Null for an
 * entry without a count of turns.
 */
function contractCount(entry: Json | undefined): { period: "daily" | "weekly"; left: number } | null {
  const u: Json = entry?.usageDetails ?? entry?.restriction ?? {};
  if (u.allowanceType !== "turn" || (u.limitingPeriod !== "daily" && u.limitingPeriod !== "weekly")) return null;
  if (typeof u.usedAllowance !== "number" || typeof u.totalAllowance !== "number") return null;
  return { period: u.limitingPeriod, left: Math.max(0, u.totalAllowance - u.usedAllowance) };
}

/** Take the counts that a contract's answer has, as they were when it was asked at `asked`. Entries that share an allowance carry the same count. */
function noteContractCounts(app: OfficeAgentApp, entries: Iterable<Json>, asked: number): void {
  const seen = new Set<MeteredBudget>();
  for (const entry of entries) {
    const budget = officeAgentModelFor(app, String(entry.modelId)).budget;
    const count = contractCount(entry);
    if (!budget || !count || seen.has(budget)) continue;
    seen.add(budget);
    noteAllowanceCount(budget, count.period, count.left, asked);
  }
}

/** The contract's answer by model ID; of two entries of one model, a restricted one, since an allowance is the model's. */
function contractEntries(answer: Json): Map<string, Json> {
  const out = new Map<string, Json>();
  for (const entry of Array.isArray(answer.models) ? answer.models : []) {
    if (typeof entry?.modelId !== "string") continue;
    const known = out.get(entry.modelId);
    if (!known || (!known.restriction && entry.restriction)) out.set(entry.modelId, entry);
  }
  return out;
}

/** Ask an app's contract over `c` and keep its answer. Rejects when none comes in CONTRACT_ANSWER_MS. */
function askContract(app: OfficeAgentApp, c: AugLoopConnection, model: OfficeAgentModel): Promise<void> {
  const requestId = randomUUID();
  const asked = Date.now();
  return new Promise<void>((resolve, reject) => {
    let unlisten = () => {};
    const settle = (err?: Error) => {
      clearTimeout(timer);
      unlisten();
      if (err) reject(err); else resolve();
    };
    const timer = setTimeout(() => settle(new Error(`no answer in ${CONTRACT_ANSWER_MS / 1000} s`)), CONTRACT_ANSWER_MS);
    timer.unref?.();
    let messageId = "";
    const { contract } = officeAgentWorkflowOf(app);
    unlisten = c.listen((m) => {
      if (m.H_?.T_ === `${SESSION_PROTOCOL}ErrorResponse` && m.messageId === messageId) { settle(new Error(`AugLoop refused it (${m.code ?? ""} ${m.error ?? ""})`)); return; }
      if (m.annotationType !== contract.annotation) return;
      const body = itemBodies(m).find((b) => b.requestId === requestId);
      if (!body) return;
      if (body.success === false) { settle(new Error("the server answered success: false")); return; }
      const entries = contractEntries(body);
      // An entry an earlier answer had and this one doesn't (another turn's own) stays, with that answer's time. So
      // does one that a later ask has answered already: two conversations' asks can be answered out of order.
      const kept = contracts.get(app.backend) ?? new Map<string, { at: number; entry: Json }>();
      for (const [id, entry] of entries) if ((kept.get(id)?.at ?? 0) <= asked) kept.set(id, { at: asked, entry });
      contracts.set(app.backend, kept);
      noteContractCounts(app, entries.values(), asked);
      // An account that can pay with credits is served past a used-up allowance.
      if (paysWithCredits(app)) for (const [id, entry] of entries) if (entry.availabilityState === "available") forgetPriorityAccessExhaustion(allowanceKey(app, officeAgentModelFor(app, id)));
      const restricted = [...entries.values()].filter((e) => e.availabilityState !== "available");
      log.info(`${app.name}'s model contract answered in ${Date.now() - asked} ms: ${restricted.length ? restricted.map((e) => `${e.modelId} ${e.availabilityState}`).join(", ") : "every model available"}`);
      settle();
    }, () => settle(new Error("the connection closed")));
    try {
      messageId = c.signal(contract.type, contract.bases, officeAgentContractSignal(app, requestId, model), requestId).messageId;
    } catch (err: any) {
      settle(err instanceof Error ? err : new Error(String(err)));
    }
  });
}

/** What an app's model contract says of one model (readOfficeAgentContract). */
export interface OfficeAgentContractEntry {
  /** The model's ID, as a turn's `selectedModel` has it. */
  modelId: string;
  /** The proxy's name for the model (`claude-opus-5.5`), where the app's table has the ID. */
  base?: string;
  /** `available`, or why not: `disabled_by_billing`, `disabled_by_usage`. */
  state: string;
  /** Why the contract restricts it: `restriction.reason`, and after `: ` the denial's reason (`restriction.accessDenied.reason`) where it has one. */
  reason?: string;
  /** M365 bills its turns by Copilot credits (`isUbb`). */
  credits: boolean;
  /** The allowance that the proxy counts the model's turns on (METERED_BUDGETS), where it has one. */
  budget?: MeteredBudget;
  /** The count that the entry carries: of turns or of credits, for one of the allowance's periods (in Word's contract the one that has fewer turns left, docs/hypotheses.md §78 F239). */
  count?: { period: string; unit: string; used: number; total: number; left: number };
}

/**
 * The models to ask an app's contract about besides its picker's entries, so
 * that the answers have every allowance that a model ID is known for: for each
 * allowance that no entry of the picker counts on, the first model of the
 * app's table that does, or else the first ID outside the table
 * (`otherBudgets`).
 */
function modelsOfOtherAllowances(app: OfficeAgentApp): OfficeAgentModel[] {
  const found = new Map<MeteredBudget, OfficeAgentModel | null>();
  for (const m of app.models) if (m.budget && m.listed) found.set(m.budget, null);
  for (const m of app.models) if (m.budget && !found.has(m.budget)) found.set(m.budget, m);
  for (const [id, budget] of Object.entries(app.otherBudgets ?? {})) if (!found.has(budget)) found.set(budget, officeAgentModelFor(app, id));
  return [...found.values()].filter((m): m is OfficeAgentModel => m !== null);
}

/**
 * Ask an app's model contract what the account may use, and what is left of
 * its allowances: about the picker's entries, as the app's pane asks when it
 * opens, and then about the models of modelsOfOtherAllowances, since an answer
 * has the picker's entries and the entry of the model that the ask names. The
 * asks go on one connection of their own, one after another; none runs a
 * model, and the account's throttle didn't count the asks of Word's contract
 * (docs/hypotheses.md §78 F239). The answers are kept as a turn's ask keeps
 * them. Resolves to one entry for each model ID answered, in the order asked.
 * Rejects when the connection or an ask fails.
 */
export async function readOfficeAgentContract(app: OfficeAgentApp, options: { getToken?: () => Promise<string>; client?: AugLoopClient; onFrame?: (dir: "send" | "recv", frame: string) => void } = {}): Promise<OfficeAgentContractEntry[]> {
  /** The IDs answered, in the order of the asks and of each answer's entries. */
  const answered: string[] = [];
  const c = await AugLoopConnection.open({ client: options.client ?? app.client, getToken: options.getToken, onFrame: options.onFrame });
  try {
    const picker = app.models.find((m) => m.selectedModel === AUTO) ?? app.models[0];
    for (const model of [picker, ...modelsOfOtherAllowances(app)]) {
      const asked = Date.now();
      await askContract(app, c, model);
      for (const [id, kept] of contracts.get(app.backend) ?? []) if (kept.at >= asked && !answered.includes(id)) answered.push(id);
    }
  } finally {
    c.close();
  }
  const out: OfficeAgentContractEntry[] = [];
  for (const modelId of answered) {
    const entry: Json = contracts.get(app.backend)?.get(modelId)?.entry ?? {};
    const known = officeAgentModelFor(app, modelId);
    const u: Json = entry.usageDetails ?? entry.restriction ?? {};
    const counted = typeof u.usedAllowance === "number" && typeof u.totalAllowance === "number";
    const reason = [entry.restriction?.reason, entry.restriction?.accessDenied?.reason].filter((r) => typeof r === "string" && r).join(": ");
    out.push({
      modelId,
      ...(app.models.includes(known) ? { base: known.base } : {}),
      state: String(entry.availabilityState ?? ""),
      ...(reason ? { reason } : {}),
      credits: entry.isUbb === true,
      ...(known.budget ? { budget: known.budget } : {}),
      ...(counted ? { count: { period: String(u.limitingPeriod ?? ""), unit: u.allowanceType === "credits" ? "credits" : "turns", used: u.usedAllowance, total: u.totalAllowance, left: Math.max(0, u.totalAllowance - u.usedAllowance) } } : {}),
    });
  }
  return out;
}

/**
 * Have the contract say again what it says of a model, unless it did so in the last
 * 5 minutes (the pane keeps an answer that long), or an ask still waits for its
 * answer or failed in the last minute. `ask` asks it. The answer is kept for a later
 * turn, and nothing waits for it. Asking runs no model, and the account's throttle
 * didn't count the asks of Word's contract (docs/hypotheses.md §78 F239).
 */
function refreshContract(app: OfficeAgentApp, model: OfficeAgentModel, ask: () => Promise<void>): void {
  const known = todays(contracts.get(app.backend)?.get(model.selectedModel));
  if (known && Date.now() - known.at < CONTRACT_TTL_MS) return;
  const key = askKey(app, model);
  if (Date.now() < (contractHeld.get(key) ?? 0)) return;
  contractHeld.set(key, Infinity);
  void ask().then(
    () => contractHeld.delete(key),
    (err: Error) => {
      contractHeld.set(key, Date.now() + ASK_AGAIN_MS);
      log.info(`${app.name}'s model contract: ${err.message}`);
    },
  ).then(() => {
    // The reads that waited for this ask: each goes only when the ask was answered, and the answer has no count of its model.
    for (const named of new Set([key, app.backend])) {
      const waiting = readsWaiting.get(named);
      readsWaiting.delete(named);
      for (const read of waiting?.values() ?? []) read();
    }
  });
}

/**
 * The contract's entry for a model before a turn on it: what the contract last
 * said of the model this UTC day, or nothing when it hasn't yet. The turn doesn't
 * wait: it has the contract asked again for a later one. What an earlier day's
 * answer said is never used, since the daily allowances start again at 00:00 UTC.
 */
function contractEntryFor(app: OfficeAgentApp, c: AugLoopConnection, model: OfficeAgentModel): Json | undefined {
  if (model.selectedModel === AUTO) return undefined;
  const known = todays(contracts.get(app.backend)?.get(model.selectedModel));
  refreshContract(app, model, () => askContract(app, c, model));
  return known?.entry;
}

/**
 * Whether a turn on a model would end unsent, by what the contract last said of the
 * model this UTC day (contractResult). Such a turn takes nothing from the account's
 * turn budget, so a caller has it wait for none.
 */
export function officeAgentRefuses(app: OfficeAgentApp, model: string): boolean {
  const { selectedModel } = officeAgentModelFor(app, model);
  return contractResult(app, todays(contracts.get(app.backend)?.get(selectedModel))?.entry) !== null;
}

/** Whether the account may use a model billed by Copilot credits, by what the contract last said of those. Null when it has said nothing of them. */
function paysWithCredits(app: OfficeAgentApp): boolean | null {
  const said = app.models.flatMap((m) => (m.credits && contracts.get(app.backend)?.get(m.selectedModel)?.entry) || []);
  return said.length ? said.some((entry) => entry.availabilityState === "available") : null;
}

/**
 * Whether the model contract, as it last answered, gave no picker entry an
 * allowance: of the entries that count on one here, those billed by credits
 * aside, none came back with a day's or a week's count of turns, or as used up. An
 * earlier day's answer counts too: a count starts again at 00:00 UTC, but an account
 * without allowances stays without them until an answer has one.
 */
function contractHasNoAllowances(app: OfficeAgentApp): boolean {
  const said = app.models.flatMap((m) => (m.listed && m.budget && !m.credits && contracts.get(app.backend)?.get(m.selectedModel)?.entry) || []);
  return said.length > 0 && said.every((entry) => entry.availabilityState !== "disabled_by_usage" && contractCount(entry) === null);
}

/** The items a message's operations carry. */
function itemsOf(m: Json): Json[] {
  return (Array.isArray(m.ops) ? m.ops : []).flatMap((o: Json) => (Array.isArray(o?.items) ? o.items : []));
}

/** The bodies of the items a message's operations carry. */
function itemBodies(m: Json): Json[] {
  return itemsOf(m).map((i: Json) => i?.body ?? {});
}

// --- One turn's stream ------------------------------------------------------------------

/**
 * How long a turn waits for the agent's first annotation, from its signal or from
 * the last time that its session was connected to again. It came 1.0 to 36 s after
 * the signal on 505 first turns of a conversation on 2026-12-21 and 22 (median
 * 2.9 s, 90% within 3.7 s), and 1.3 to 35 s on 408 turns of 2026-12-23 (median
 * 3.0 s, 90% within 3.6 s). On 12 more turns, whose sessions had taken the signal,
 * none came in the time waited, 5 minutes once and this long on the others
 * (docs/hypotheses.md §78 F233). Past this the turn is sent again on a new session,
 * FIRST_ANSWER_SENDS times in all. The cancel of a turn that is stopped before that
 * annotation waits as long for it, since the server ignores an earlier one
 * (AugLoopConnection.cancelSignal).
 */
const FIRST_ANSWER_MS = 60_000;
const FIRST_ANSWER_SENDS = 2;
/**
 * The apology an app's pane answers by sending the turn's signal again, once,
 * when nothing of the turn has come yet. One came 10.5 s after a turn's signal
 * on 2026-12-21, and the turn sent again was answered (docs/hypotheses.md §78).
 */
const APOLOGY_SENT_AGAIN = "NetworkError";
/**
 * A turn with no frame from the agent for this long is given up, and its signal
 * cancelled. A model whose reply comes in one piece sends nothing while it
 * works: 87 s for a reply of 28,892 characters, 422 s for a logic puzzle on
 * Word's `Opus5`, and between 15 and 25 minutes for that puzzle on `Opus48`
 * (docs/hypotheses.md §78). A turn of one sentence on `Auto` once had nothing
 * for 221 s, and was then answered (F233). A model can work longer than that,
 * so the limit is hours: a client that stops waiting ends the turn before it,
 * and the service has a timeout of its own (`error_workflow_timeout`).
 */
const TURN_SILENCE_MS = 3 * 3_600_000;
/**
 * During a turn the client asks the model contract again this often. AugLoop
 * closed a socket that had carried none of the client's messages but
 * keepalives for 20 minutes (§78), and a turn that is silent for longer sends
 * none: the ask is a message the pane sends too, runs no model and counts on
 * no allowance, and its answer keeps the model's count current. A session
 * that sent one every 5 minutes stayed open, and a turn of 27 minutes was
 * answered on the socket it was sent on.
 */
const TURN_ACTIVITY_MS = 5 * 60_000;
/**
 * After the proxy's cancel the agent sends `canceled`, and then a `Progress` of
 * `contentType: "ConversationReady"` (0.25 s and 0.4 s after it, §78); wait this
 * long for each. After a cancel at the turn's first annotation came neither, but
 * an apology, up to 5 s later: the stream then ends without it.
 */
const CANCEL_GRACE_MS = 3_000;

/** One turn of an app's agent as the CopilotStream that a turn of the `chat` backend is. */
export class OfficeAgentTurn implements CopilotStream {
  images: CapturedImage[] = [];
  throttle = null;
  scores = null;
  /** What is left of the app's allowances after the turn, as far as is known then; null for a model that counts on none. */
  metering: Record<string, number> | null = null;
  credits = null;
  apology = false;
  contentOrigin: string | null = null;
  messageType: string | null = null;
  messageId: string | null = null;
  turnCount: number | null = null;
  turnState: string | null = null;
  result: TurnResult | null = null;
  reasoning = "";
  conversationLost = false;

  /** The answer so far: the messages before the current one, and the current one's pieces. */
  private base = "";
  private pieces = "";
  private currentMessage: string | null = null;
  /** The reasoning step whose pieces are still coming, and the whole steps seen. */
  private stepId: string | null = null;
  private readonly steps = new Set<string>();
  /** The entries of the turn's ChainOfActions, by segment and ID: each one's type, and how much of its thought is in `reasoning`. */
  private readonly entries = new Map<string, { type: string; shown: string }>();
  private emitted = "";
  private queue: string[] = [];
  private waiting: { resolve: (r: IteratorResult<string>) => void; reject: (e: Error) => void } | null = null;
  private done = false;
  private error: Error | null = null;

  constructor(private readonly onReasoning?: (delta: string) => void) {}

  /** The answer as the model wrote it, without the whitespace at its end. */
  get fullText(): string {
    return (this.base + this.pieces).trimEnd();
  }

  get hasContent(): boolean {
    return this.fullText.length > 0;
  }

  get finished(): boolean {
    return this.done;
  }

  /** One `Chat` annotation's text: a `working` one's is the next piece of its message, a `completed` one's ends it. */
  chat(text: string, status: string, messageId: string | null): void {
    if (messageId !== this.currentMessage) {
      if (this.pieces.trim()) this.base = `${(this.base + this.pieces).replace(/\s+$/, "")}\n\n`;
      this.pieces = "";
      this.currentMessage = messageId;
    }
    if (status === "working") this.pieces += text;
    // No piece came: the text is the whole message, or, for one that begins with `[^`, before which the pieces stop, that message twice.
    else if (!this.pieces.trim()) this.pieces = (/^\s*\[\^/.test(text) ? restOfMessage("", text) : null) ?? text;
    else {
      const rest = restOfMessage(this.pieces, text);
      if (rest !== null) this.pieces += rest;
      else {
        log.info(`The completed text (${text.length} chars) is neither the message's pieces (${this.pieces.length} chars) again nor its rest and the message — keeping the longer`);
        if (text.length > this.pieces.length) this.pieces = text;
      }
    }
    this.flush();
  }

  /**
   * The whole text of the current message, for a workflow whose last output has
   * it: it takes the place of the pieces that came for the message. What is
   * streamed is only ever extended (flush): when the text begins with what was
   * streamed, the rest of it is streamed, and when it doesn't, nothing more is
   * streamed and `fullText` alone has the text.
   */
  whole(text: string): void {
    this.pieces = text;
    this.flush();
  }

  /** One `ChainOfThought` annotation. Those with one `messageId` are pieces of one step. */
  thought(raw: string, id: string): void {
    const parsed = parseThought(raw);
    const text = parsed ? parsed.text : raw;
    // An annotation with the last step's ID carries the next piece of that step.
    if (id && id === this.stepId) {
      this.addReasoning(text);
      return;
    }
    // One without an ID is a whole step, and one already shown is left out.
    if (!id) {
      if (this.steps.has(raw)) return;
      this.steps.add(raw);
    }
    this.stepId = id || null;
    const body = id ? text.trimStart() : text.trim();
    const step = parsed?.header ? (body ? `**${parsed.header}**\n\n${body}` : `**${parsed.header}**`) : body;
    if (step) this.addReasoning(this.reasoning ? `\n\n${step}` : step);
  }

  /**
   * One `ChainOfActions` annotation: a JSON object whose `upserts` each carry
   * fields of one entity, to be merged by the entity's ID with those that came
   * before. An entry of `entryType: "thought"` carries the model's reasoning
   * in `thought`, whole so far in each upsert that has the field; its
   * `headerText` ("Thinking") is the server's and is left out. The other
   * entities describe the agent's own steps (a search, a document read) and
   * carry no text of the model's.
   */
  actions(raw: string): void {
    let v: Json;
    try { v = JSON.parse(raw); } catch { return; }
    if (!v || !Array.isArray(v.upserts)) return;
    const segment = typeof v.segmentId === "string" ? v.segmentId : "";
    for (const u of v.upserts) {
      if (typeof u?.id !== "string" || typeof u.data !== "string") continue;
      let data: Json;
      try { data = JSON.parse(u.data); } catch { continue; }
      if (!data || typeof data !== "object") continue;
      const key = `${segment}\u0000${u.id}`;
      const entry = this.entries.get(key) ?? { type: "", shown: "" };
      this.entries.set(key, entry);
      if (typeof data.entryType === "string") entry.type = data.entryType;
      const text = typeof data.thought === "string" ? data.thought : typeof data.text === "string" ? data.text : null;
      if (entry.type !== "thought" || text === null || !text.startsWith(entry.shown)) continue;
      const delta = text.slice(entry.shown.length);
      if (!delta) continue;
      // An entry's first text starts a new paragraph of the reasoning.
      this.addReasoning(!entry.shown && this.reasoning ? `\n\n${delta}` : delta);
      entry.shown = text;
    }
  }

  private addReasoning(delta: string): void {
    if (!delta) return;
    this.reasoning += delta;
    try { this.onReasoning?.(delta); } catch {}
  }

  /** Stream what the answer has gained: the text is only ever extended. */
  private flush(): void {
    const text = this.fullText;
    if (text.length <= this.emitted.length || !text.startsWith(this.emitted)) return;
    const delta = text.slice(this.emitted.length);
    this.emitted = text;
    if (this.waiting) {
      const w = this.waiting;
      this.waiting = null;
      w.resolve({ value: delta, done: false });
    } else this.queue.push(delta);
  }

  /** Remove what the turn wrote: another model's answer, or a failed turn's. */
  discard(): void {
    this.base = "";
    this.pieces = "";
  }

  finish(err?: Error): void {
    if (this.done) return;
    if (!err) this.flush();
    this.done = true;
    if (err) this.error = err;
    if (this.waiting) {
      const w = this.waiting;
      this.waiting = null;
      if (err) w.reject(err); else w.resolve({ value: undefined as never, done: true });
    }
  }

  [Symbol.asyncIterator](): AsyncIterator<string> {
    return {
      next: (): Promise<IteratorResult<string>> => {
        if (this.queue.length) return Promise.resolve({ value: this.queue.shift()!, done: false });
        if (this.error) return Promise.reject(this.error);
        if (this.done) return Promise.resolve({ value: undefined as never, done: true });
        return new Promise((resolve, reject) => { this.waiting = { resolve, reject }; });
      },
    };
  }
}

// --- History ------------------------------------------------------------------------------

// The server saves every chat with an app's agent in the user's Copilot history,
// and the OfficeAgent workflow has nothing like Chathub's temporary chats. The
// app's history pane lists and deletes its chats (copilot-history.ts), and the
// proxy deletes the ones it opened.

/** What an app's history pane names in a request: its list is the chats of the app's own product. */
export function officeAgentHistoryList(app: OfficeAgentApp): HistoryList {
  const { source, productThreadType, scenario } = app.history;
  // The pane's request names no number of chats: the server then answers up to 200 a page.
  return { source, productThreadType, threadType: "appchat", scenario, fields: { traceId: "", mergeWorkWebChats: true, MaxReturnedChatsCount: undefined } };
}

/** The chats of an app's agent in the user's Copilot history, as the app's history pane lists them, every page of them. `token` is Chathub's token (getToken). */
export function listOfficeAgentChats(app: OfficeAgentApp, token: string): Promise<Json[]> {
  return listCopilotChats(token, officeAgentHistoryList(app));
}

/**
 * Delete chats of an app's agent from the user's Copilot history, as the
 * history pane's Delete does. Resolves to the IDs the server says it deleted:
 * it answers `Success` and names none for a conversation its history doesn't
 * have, and names one again whose chat it has deleted before. `signal` ends the
 * request, and once it has aborted none is sent.
 */
export function deleteOfficeAgentChats(app: OfficeAgentApp, token: string, conversationIds: string[], signal?: AbortSignal): Promise<string[]> {
  return deleteCopilotChats(token, officeAgentHistoryList(app), conversationIds, signal);
}

/** How long after a turn, with no next turn started, a conversation's chat is deleted from history. */
const HISTORY_DELETE_DELAY_MS = 5_000;
/** A chat the history didn't have is asked for this many times in all, one delay apart: the server lists one 6 to 12 s
 *  into its first turn (docs/hypotheses.md §78 F232). The request without a delay at a conversation's end (`flush`) can
 *  come before that, and isn't one of them. */
const HISTORY_DELETE_ATTEMPTS = 2;
/**
 * A chat whose deletion fails (an HTTP error, no token, no network) is asked
 * for this many times in all, one delay apart. After that it stays in this
 * process's list, if trackOfficeAgentChats has it keep one, for a later process.
 */
const HISTORY_DELETE_FAILURES = 3;

/** Every deletion that is scheduled or running, until it has run or a next turn has put it off. */
const scheduledDeletions = new Set<Promise<void>>();

/**
 * Resolves once every chat deletion that is due has run: at most
 * HISTORY_DELETE_DELAY_MS and a request after the last turn, twice for a chat
 * the history didn't have yet, and three times when the request fails. For a
 * process that is about to exit: the chats that one leaves are deleted by a later
 * process only where both called trackOfficeAgentChats.
 */
export async function officeAgentChatDeletionsSettled(): Promise<void> {
  while (scheduledDeletions.size > 0) await Promise.all([...scheduledDeletions]);
}

/**
 * Deletes a conversation's chat from history once a turn has ended and no next
 * one has started for `delayMs`, so that the server has saved the turn first.
 * The conversation itself stays on the server. On Word's agent a later turn
 * finds it by its ID, and none has been seen to put a deleted chat back
 * (docs/hypotheses.md §78 F232). On PowerPoint's agent, which keeps the
 * conversation in its session, a turn after the deletion was answered in the
 * conversation too. In the one conversation for which the history was read
 * between two turns, the later turn didn't store the chat again (a premium
 * account, 2026-12-29, §85 F261). The answer to a request for the deletion
 * doesn't show whether a turn stored it again: it also names a chat that was
 * deleted before. The deletion is asked for again after each turn in any case.
 * `deleteChats` resolves to the IDs deleted; one it doesn't name is asked for
 * once more, and `onGone` is told of each ID that needs no more deleting. After
 * its `limit` it sends nothing: the next turn can go on then.
 */
export class ChatDeleter {
  /** The conversations whose chats are still to delete, and how often each was asked for. */
  private readonly due = new Map<string, number>();
  /** How often the request for each one's deletion has failed. */
  private readonly failed = new Map<string, number>();
  private pending: { timer: ReturnType<typeof setTimeout>; settle: () => void } | null = null;
  private running: Promise<void> = Promise.resolve();
  /** A turn is about to go or goes on: its end schedules the next request (turnEnded). */
  private inTurn = false;

  constructor(
    private readonly deleteChats: (conversationIds: string[], limit: AbortSignal) => Promise<string[]>,
    private readonly delayMs = HISTORY_DELETE_DELAY_MS,
    private readonly onGone: (conversationId: string) => void = () => {},
  ) {}

  /** Before a turn: put off the pending deletion and wait for one that is running. Rejects when `signal` aborts meanwhile. */
  async turnStarting(signal?: AbortSignal): Promise<void> {
    this.inTurn = true;
    this.cancel();
    try {
      await untilAborted(this.running, signal);
    } catch (err) {
      this.turnEnded(""); // the turn doesn't go
      throw err;
    }
  }

  /**
   * After a turn: delete its chat once `delayMs` pass without another turn. The
   * turn can have saved a chat that the history didn't have yet, so the requests
   * made before it don't count. Without an ID, only what was due before is.
   */
  turnEnded(conversationId: string): void {
    this.inTurn = false;
    this.cancel();
    if (conversationId) {
      this.due.set(conversationId, 0);
      this.failed.delete(conversationId);
    }
    this.schedule();
  }

  /** One more chat to delete with the next request: that of a conversation which a turn was in before it was sent again in another one. */
  leftBehind(conversationId: string): void {
    if (!conversationId) return;
    this.due.set(conversationId, 0);
    this.failed.delete(conversationId);
  }

  private schedule(): void {
    if (this.inTurn || this.due.size === 0 || this.pending) return;
    let settle!: () => void;
    const done = new Promise<void>((resolve) => { settle = resolve; });
    scheduledDeletions.add(done);
    void done.then(() => scheduledDeletions.delete(done));
    const timer = setTimeout(() => {
      this.pending = null;
      this.running = this.deleteDue();
      void this.running.then(() => {
        // A chat the history didn't have yet: once more, a delay later.
        this.schedule();
        settle();
      });
    }, this.delayMs);
    this.pending = { timer, settle };
  }

  /** Ask for the deletion of every chat that is due, with `early` before its delay has passed. Never rejects. */
  private async deleteDue(early = false): Promise<void> {
    const ids = [...this.due.keys()];
    if (ids.length === 0) return;
    let gone: string[];
    try {
      // The time limit is for the token too: the conversation's next turn waits for all of this.
      const limit = AbortSignal.timeout(HISTORY_TIMEOUT_MS);
      gone = await untilAborted(this.deleteChats(ids, limit), limit);
    } catch (err: any) {
      // Asked for again a delay later, a few times; after that the chat isn't reported as gone (onGone).
      const left: string[] = [];
      for (const id of ids) {
        const failures = (this.failed.get(id) ?? 0) + 1;
        if (failures < HISTORY_DELETE_FAILURES) {
          this.failed.set(id, failures);
          continue;
        }
        this.failed.delete(id);
        this.due.delete(id);
        left.push(id);
      }
      log.info(`Couldn't delete chat ${ids.join(", ")} from Copilot history: ${err?.message ?? err}${left.length ? ` — not asking again for ${left.join(", ")}` : ""}`);
      return;
    }
    for (const id of ids) {
      const attempts = (this.due.get(id) ?? 0) + (early ? 0 : 1);
      if (!gone.includes(id) && attempts < HISTORY_DELETE_ATTEMPTS) {
        this.due.set(id, attempts);
        continue;
      }
      this.due.delete(id);
      this.failed.delete(id);
      try { this.onGone(id); } catch {}
    }
    const missing = ids.filter((id) => !gone.includes(id));
    if (gone.length) log.info(`Deleted chat ${gone.join(", ")} from Copilot history`);
    if (missing.length) log.info(`Copilot history has no chat ${missing.join(", ")}${missing.some((id) => this.due.has(id)) ? " yet" : ""}`);
  }

  /** Delete what is due now, without the wait: the conversation is over. */
  flush(): void {
    if (this.due.size === 0) return;
    this.cancel();
    const done = this.running.then(() => this.deleteDue(true));
    this.running = done;
    scheduledDeletions.add(done);
    void done.then(() => {
      scheduledDeletions.delete(done);
      this.schedule();
    });
  }

  private cancel(): void {
    if (!this.pending) return;
    clearTimeout(this.pending.timer);
    this.pending.settle();
    this.pending = null;
  }
}

// --- The chats a proxy that stopped left ----------------------------------------------
//
// A proxy deletes a conversation's chat a few seconds after its last turn, and
// one that is stopped first can't. So trackOfficeAgentChats has a process list
// the conversations whose chats it has still to delete in a file of its own
// (runtime-ledger.ts), and deletes the ones that processes no longer running left.

/** Where a process that called trackOfficeAgentChats lists the conversations with the apps' agents whose chats it has still to delete. */
export const DEFAULT_OFFICE_AGENT_LEDGER_DIR = join(homedir(), ".config", "opencode-m365", "office-agent-chats");
/** Older leftovers aren't tried again. */
const LEFTOVER_MAX_AGE_MS = 7 * 24 * 3_600_000;

/** The conversations whose chats this process has still to delete, by app, once trackOfficeAgentChats is on. */
let ledger: RuntimeLedger<string> | null = null;
let leftoversSwept: Promise<number> | null = null;

/**
 * List the conversations whose chats this process has still to delete in a
 * file, and delete the chats that proxies no longer running left in the user's
 * Copilot history, for the apps given. A deletion that fails is tried again by
 * the next process; a chat that the history doesn't have yet, since its proxy
 * stopped in the first seconds of its first turn, isn't, and stays there. The
 * conversations of another app (one whose backend this process doesn't have on)
 * stay listed, in this process's file, for a process that has that app. To be
 * called once per process, at its startup.
 * Resolves to how many it deleted, in a container after five minutes
 * (RuntimeLedger.takeLeftovers). Not under M365_SAVE_HISTORY=1, which keeps them
 * all.
 */
export function trackOfficeAgentChats(apps: readonly OfficeAgentApp[], options: { dir?: string; getChatToken?: () => Promise<string> } = {}): Promise<number> {
  if (envFlag("M365_SAVE_HISTORY") || apps.length === 0) return Promise.resolve(0);
  if (leftoversSwept) return leftoversSwept;
  // Every app's entries are read: a leftover list that a process claims is removed whole.
  const own = new RuntimeLedger<string>(options.dir ?? DEFAULT_OFFICE_AGENT_LEDGER_DIR, process.pid, null, "conversations with the Office apps' agents");
  ledger = own;
  leftoversSwept = (async () => {
    const seen = new Set<string>();
    const sweep = async (entries: LedgerEntry<string>[]): Promise<number> => {
      const leftovers = entries.filter((e) => {
        if (Date.now() - e.at >= LEFTOVER_MAX_AGE_MS || seen.has(e.session)) return false;
        seen.add(e.session);
        return true;
      });
      // In this process's list before a request goes, for the next process should this one stop first: a
      // conversation of an app that this process has until the history has answered, and one of another app for a
      // process that has that app.
      for (const entry of leftovers) own.add(entry);
      const others = leftovers.filter((e) => !apps.some((app) => app.backend === e.mode));
      if (others.length) log.info(`${others.length} conversation(s) that proxies no longer running left are of another app (${[...new Set(others.map((e) => e.mode))].join(", ")}): their chats stay in Copilot history, and listed, for a proxy that has that backend on`);
      let deleted = 0;
      for (const app of apps) {
        const mine = leftovers.filter((e) => e.mode === app.backend);
        if (mine.length === 0) continue;
        try {
          const gone = await deleteOfficeAgentChats(app, await (options.getChatToken ?? getToken)(), mine.map((e) => e.session));
          for (const entry of mine) own.remove(entry.session);
          deleted += gone.length;
          log.info(`Deleted ${gone.length} chat(s) of ${app.name}'s agent that proxies no longer running left in Copilot history (of ${mine.length} listed)`);
        } catch (err: any) {
          log.info(`The chats of ${app.name}'s agent that proxies no longer running left weren't deleted: ${err?.message ?? err}`);
        }
      }
      return deleted;
    };
    const immediate = await sweep(own.takeImmediateLeftovers());
    const delayed = await sweep(await own.takeLeftovers());
    return immediate + delayed;
  })();
  return leftoversSwept;
}

/** Stop listing conversations (tests). */
export function resetOfficeAgentChatTracking(): void {
  ledger?.stop();
  ledger = null;
  leftoversSwept = null;
}

// --- The OfficeAgent workflow -----------------------------------------------------------------

/** The workflow of the panes of Word and Excel: what their turns send, and what the agent's annotations mean. */
export const OFFICE_AGENT_WORKFLOW: OfficeAgentWorkflow = {
  signal: { type: SIGNAL, bases: SIGNAL_BASES },
  contract: { type: CONTRACT_SIGNAL, bases: SIGNAL_BASES, annotation: CONTRACT },
  reads: (annotationType) => annotationType.startsWith(AGENT),

  askPermissions(app, c) {
    const requestId = randomUUID();
    const unlisten = c.listen((m) => {
      if (m.annotationType !== PERMISSIONS) return;
      const body = itemBodies(m).find((b) => b.requestId === requestId);
      if (!body) return;
      unlisten();
      const flags = Object.entries(body).filter(([k, v]) => typeof v === "boolean" && k.startsWith("is")).map(([k, v]) => `${k}=${v}`).join(", ");
      log.info(`${app.name}'s agent, the account's permissions: ${flags || "none named"}`);
    }, () => unlisten());
    try {
      c.signal(PERMISSIONS_SIGNAL, SIGNAL_BASES, { requestId, xMetadata: { agentId: app.name } }, requestId);
    } catch {
      unlisten();
    }
  },

  turn(t) {
    const { app, model, effort, out } = t;

    const onAnswer = (b: Json) => {
      t.follow(b.conversationId);
      const content: Json = b.content ?? {};
      const status: string = typeof content.status === "string" ? content.status : "";
      const type: string = content.messageType ?? "";
      if (type === "Progress" && content.contentType === "ConversationReady") {
        t.ready();
        return;
      }
      if (type === "Progress" && content.contentType === "ChainOfThought" && typeof content.text === "string" && content.text) {
        out.thought(content.text, typeof content.messageId === "string" ? content.messageId.trim() : "");
        return;
      }
      if (type === "Progress" && content.contentType === "ChainOfActions" && typeof content.text === "string") {
        out.actions(content.text);
        return;
      }
      if (type === "Disengaged") {
        // The workflow's one shape for a stop, a refusal and a failure: its status says which.
        // One that the service cancelled by itself has failed: what came of its reply isn't the whole.
        const why = [content.responseStatus, b.responseStatus, content.errorCode].find((s): s is string => typeof s === "string" && s !== "") ?? "";
        if (t.stopped() && why !== OFFICE_AGENT_USER_THROTTLED) { t.finish(); return; } // the turn budget needs to know of a throttle also when nobody waits for the turn
        const message = typeof content.text === "string" && content.text ? content.text : undefined;
        const result = why.startsWith("error_") ? resultOfStatus(app, why, message) : { value: "InternalError", errorCode: why || "Disengaged", ...(message ? { message } : {}) };
        // The generic failure of a short turn that named a level of its own: the entry doesn't take the level.
        if (why === GENERIC_FAILURE && effort && effort !== model.effort && !out.hasContent && t.text.length < OFFICE_AGENT_LONG_TURN_CHARS) {
          refusedEfforts.set(`${app.backend}:${model.selectedModel}:${effort}`, Date.now() + EFFORT_REFUSAL_MS);
          log.info(`${app.name}'s ${model.selectedModel} failed a turn at reasoningEffort=${effort} (${why}): for ${EFFORT_REFUSAL_MS / 60_000} min its turns go ${model.effort ? `at ${model.effort}` : "without a level"} instead`);
        }
        t.end(result, result.value === "Disengaged" ? "Disengaged" : null);
        return;
      }
      if (type === "RequireHumanInTheLoop") {
        t.cancel();
        t.end({ value: "InternalError", errorCode: "RequireHumanInTheLoop", message: `${app.name}'s agent asked for an approval, which the proxy can't give.` });
        return;
      }
      if (type === "Chat" && (status === "working" || status === "completed") && typeof content.text === "string" && content.text) {
        out.chat(content.text, status, typeof content.messageId === "string" ? content.messageId : null);
      }
      if (type === "Chat" && status === "completed") t.end({ value: "Success" });
      else if (status === "failed" || status === "error") t.end(resultOfStatus(app, typeof content.responseStatus === "string" ? content.responseStatus : status, typeof content.text === "string" ? content.text : undefined));
    };

    return {
      signal: ({ requestId, conversationId, clientConversationId }) => officeAgentChatSignal(app, {
        query: t.text,
        selectedModel: model.selectedModel,
        effort,
        requestId,
        conversationId,
        clientConversationId,
        webSearch: t.webSearch,
        chatMode: model.chatMode,
      }),

      item(at, b) {
        const correlation = b.workflowExecutionCorrelation;
        if (at === ANSWER) {
          if (b.requestId !== t.requestId()) return;
          t.heard();
          onAnswer(b);
        } else if (at === INVOKE && correlation) {
          if (b.invokeMetadata?.requestId !== t.requestId()) return;
          t.heard();
          t.follow(b.invokeMetadata.conversationId); // a later turn's first annotation is this one
          const fn = `${b.namespace ?? ""}.${b.functionName ?? ""}`;
          const known = app.functions?.[fn];
          const result = typeof known === "function" ? known(String(b.argumentsJson ?? "")) : known;
          if (result === undefined) log.info(`${app.name}'s agent asked the client to run ${fn} (${trunc(String(b.argumentsJson ?? ""), 200)}) — answered that no document is open`);
          const item = typeof result === "object" ? result : { contentType: "text/plain", content: result ?? `There is no document open here, so ${fn} has nothing to return.` };
          t.connection().respond(correlation, { items: [item], H_: typeHeader(`${AGENT}OfficeAgentInvokeFunctionResultResponse`, []) });
          t.sent();
        } else if (at === SET_CLP && correlation) {
          t.seen();
          t.connection().respond(correlation, { success: true, H_: typeHeader(`${AGENT}OfficeAgentSetClpResponseObject`, []) });
        } else if (at === ADJUSTED) {
          if (b.requestId !== t.requestId()) return;
          t.heard();
          t.follow(b.conversationId);
          officeAgentAdjusted(t, b);
        }
      },

      readyAfterStop: (m, requestId) => m.annotationType === ANSWER && itemBodies(m).some((b) => b.requestId === requestId && b.content?.contentType === "ConversationReady"),
    };
  },
};

/** The type of the annotation that says that another model would answer a turn, or that an allowance runs out: one type for every app's workflow. */
export const OFFICE_AGENT_MODEL_ADJUSTED = ADJUSTED;

/**
 * Act on an OfficeAgentModelSelectionAdjustedAnnotation that came for a turn
 * (adjustmentResult): when another model would answer, the turn is stopped, as
 * the pane's Stop does, and nothing of it is kept.
 */
export function officeAgentAdjusted(t: OfficeAgentTurnContext, b: Json): void {
  log.info(`${t.app.name}'s agent adjusted the model selection: ${trunc(JSON.stringify(b), 400)}`);
  const result = adjustmentResult(t.app, b);
  if (!result || t.out.finished) return;
  log.info(`${t.app.name}'s agent would answer with ${b.effectiveSelection} in place of ${t.model.selectedModel} — stopping the turn`);
  t.cancel();
  t.end(result);
}

// --- The session --------------------------------------------------------------------------

/**
 * How long the connection of a session stays open without a turn when the agent
 * keeps the conversation in that session (OfficeAgentWorkflow.conversationInSession).
 * Once it closes, the conversation is lost for its next turn, whose caller
 * sends the history in a new one.
 */
const CONVERSATION_SESSION_IDLE_MS = 60 * 60_000;
/** How many sessions one connect opens when a workflow can't prepare one (OfficeAgentWorkflow.prepare). A turn that goes again connects once more. */
const PREPARED_SESSIONS = 2;

export interface OfficeAgentSessionOptions {
  /** A token for AugLoop (AUGLOOP_SCOPE). Defaults to getTokenForScope. */
  getToken?: () => Promise<string>;
  /** Chathub's token, for deleting the conversation's chat from history. Defaults to auth.ts's getToken. */
  getChatToken?: () => Promise<string>;
  /** Keep the chats in the user's Copilot history. Default: M365_SAVE_HISTORY. */
  saveHistory?: boolean;
  /** How long after a turn its chat is deleted (default 5 s). */
  deleteDelayMs?: number;
  /** How long a turn waits for the agent's first annotation, and for an agent that has acknowledged the turn to begin it (OfficeAgentTurnReader.waiting), before it is sent again on a new session (default 60 s). */
  firstAnswerMs?: number;
  /** After how long without a frame a turn that was answered is given up (default 3 hours). */
  turnSilenceMs?: number;
  /** How often the contract is asked again during a turn, so that the session isn't idle (default 5 min). */
  turnActivityMs?: number;
  /** The session's client, for a probe that sends other flights. Default: the app's. */
  client?: AugLoopClient;
  /** Whether the agent may search the web, as the pane's switch sets it. Default: on. */
  webSearch?: boolean;
  /** Fields to add to each chat signal's body: for a probe of what the server reads there. A conversation that they name (`conversationId`, or `conversation.conversationId` as in the signal of PowerPoint's pane) may be one of the user's conversations, so its chat is never deleted. */
  signalFields?: Json;
  /** The server's ID of a conversation to go on with, in place of a new one: for a probe. Its chat may be the user's own, so it is never deleted. */
  conversationId?: string;
  /** How long the session's connection stays open without a turn. Default: 10 minutes, and CONVERSATION_SESSION_IDLE_MS for an agent that keeps the conversation in its session. */
  idleCloseMs?: number;
  /** Every frame of the session's connections, without its tokens: for probes that keep them. */
  onFrame?: (dir: "send" | "recv", frame: string) => void;
}

/** A turn that ended before it was sent, or at once: no text, only its result, or none for one whose conversation is lost. */
function endedTurn(result: TurnResult | null, messageType: string | null = null): OfficeAgentTurn {
  const t = new OfficeAgentTurn();
  t.result = result;
  t.messageType = messageType;
  t.turnState = result?.value === "Success" ? "Completed" : "Failed";
  t.finish();
  return t;
}

/**
 * A conversation with an Office app's Copilot agent, driven like the `chat`
 * backend's ModelSession: string in, stream out, the history kept on the server.
 */
export class OfficeAgentSession implements TurnSession {
  readonly sessionId: string = randomUUID();
  private readonly opts: OfficeAgentSessionOptions;
  private readonly workflow: OfficeAgentWorkflow;
  /** Deletes the current conversation's chat; null when the chats are kept. Each conversation
   *  has a deleter of its own, so that no turn waits for another conversation's chat. */
  private deleter: ChatDeleter | null;
  private readonly newDeleter: () => ChatDeleter | null;
  /** The proxy's own ID for the conversation: the signal's `clientConversationId`. */
  private clientId: string = randomUUID();
  /** The server's ID for it, from its first answer on. */
  private serverId = "";
  private connection: AugLoopConnection | null = null;
  /** The AugLoop session that the current conversation's turns went on, for a workflow that keeps a conversation there (`conversationInSession`). */
  private home: AugLoopConnection | null = null;
  private turns = 0;
  /** How often this OfficeAgentSession was closed (close). */
  private closings = 0;
  /** Turns go one at a time: each waits for the one before it to end. */
  private chain: Promise<unknown> = Promise.resolve();

  constructor(
    readonly app: OfficeAgentApp,
    options: OfficeAgentSessionOptions = {},
  ) {
    this.opts = options;
    this.workflow = officeAgentWorkflowOf(app);
    const keep = options.saveHistory ?? envFlag("M365_SAVE_HISTORY");
    const chatToken = options.getChatToken ?? getToken;
    this.newDeleter = () => (keep ? null : new ChatDeleter(async (ids, limit) => deleteOfficeAgentChats(app, await chatToken(), ids, limit), options.deleteDelayMs, (id) => ledger?.remove(id)));
    this.deleter = this.newDeleter();
    if (options.conversationId) this.serverId = options.conversationId;
  }

  /** The proxy's ID for the current conversation. */
  get conversationId(): string {
    return this.clientId;
  }

  /** The server's ID for the current conversation; empty until its first turn is answered. */
  get serverConversationId(): string {
    return this.serverId;
  }

  /** Turns sent in the current conversation. */
  get turnCount(): number {
    return this.turns;
  }

  /** Whether a conversation is the one the session was given: the session didn't open it, and leaves its chat in the history. */
  private wasGiven(id: string): boolean {
    const fields = this.opts.signalFields;
    // A signal names its conversation in `conversationId` on the OfficeAgent workflow, and in `conversation.conversationId` on the workflow of PowerPoint's pane.
    return [this.opts.conversationId, fields?.conversationId, fields?.conversation?.conversationId].some((given) => typeof given === "string" && given.toLowerCase() === id.toLowerCase());
  }

  /** Begin another conversation. For between turns: a turn that is going on would set its own conversation's ID again (follow). */
  newConversation(): void {
    this.deleter?.flush();
    this.deleter = this.newDeleter();
    this.forget();
  }

  /** Clear the fields that describe the current conversation: the next turn opens a new one. The conversation's deleter still deletes its chat. */
  private forget(): void {
    this.clientId = randomUUID();
    this.serverId = "";
    this.turns = 0;
    this.home = null;
  }

  reset(): void {}

  async refreshAgent(): Promise<boolean> {
    return false;
  }

  /** The pool is removing this conversation. */
  close(): void {
    this.closings++;
    this.deleter?.flush();
    const c = this.connection;
    this.connection = null; // first: a turn that hasn't begun is sent again when its connection closes by itself
    c?.close();
  }

  private async connect(signal?: AbortSignal): Promise<AugLoopConnection> {
    const c = this.connection;
    // A reconnect needs the session's anonymous token, which lasts a day: past it, a new session. The
    // same once its Entra ID token has run out, which its refreshes then have failed to replace.
    if (c?.alive && !c.anonymousTokenExpiresWithin(10 * 60_000) && Date.now() < c.tokenExpiresAt) return c;
    c?.close();
    const idleCloseMs = this.opts.idleCloseMs ?? (this.workflow.conversationInSession ? CONVERSATION_SESSION_IDLE_MS : undefined);
    // Read before the first open: a `close` during an open or a preparation changes the count, which is
    // compared after the preparation.
    const closings = this.closings;
    for (let session = 1; ; session++) {
      const opened = await AugLoopConnection.open({ client: this.opts.client ?? this.app.client, getToken: this.opts.getToken, signal, onFrame: this.opts.onFrame, idleCloseMs });
      this.workflow.askPermissions(this.app, opened);
      if (this.workflow.prepare) {
        try {
          await this.workflow.prepare(this.app, opened, signal);
          // A preparation can succeed on a connection that has closed meanwhile: no turn can go on that one.
          if (!opened.alive) throw new Error("the connection closed while the session was prepared");
        } catch (err) {
          opened.close();
          if (signal?.aborted) throw new DOMException("Aborted", "AbortError");
          if (session >= PREPARED_SESSIONS || this.closings !== closings) throw err;
          // Sessions are on different hosts of the service: what one host didn't take, another can.
          log.info(`${this.app.name}'s session couldn't be prepared (${(err as Error)?.message ?? err}) — opening another one`);
          continue;
        }
        // The session was closed while it was being opened or prepared: `close` had no connection to close yet.
        if (this.closings !== closings) {
          opened.close();
          throw new Error(`${this.app.name}'s session was closed while it was being opened or prepared`);
        }
      }
      this.connection = opened;
      return opened;
    }
  }

  /** `waitForBudget` waits until the account's turn budget can afford one more turn: the turn may be sent a second time (sendAgain). */
  async run(
    text: string,
    model: string = AUTO,
    signal?: AbortSignal,
    _useAgent?: boolean,
    images: string[] = [],
    waitForBudget: () => Promise<{ waitedMs: number }> = () => awaitTurnBudget({ signal }),
    turn: TurnOptions = {},
  ): Promise<CopilotStream> {
    if (images.length > 0) {
      text += `\n\n(Note: ${images.length === 1 ? "an attached file" : `${images.length} attached files`} could not be passed on: this backend doesn't take attachments. Don't describe ${images.length === 1 ? "it" : "them"}; say ${images.length === 1 ? "it" : "they"} didn't arrive.)`;
    }
    let release!: () => void;
    const ended = new Promise<void>((r) => { release = r; });
    const previous = this.chain;
    this.chain = previous.then(() => ended, () => ended);
    try {
      await untilAborted(previous.catch(() => {}), signal);
      return await this.startTurn(text, officeAgentModelFor(this.app, model), signal, waitForBudget, turn, release);
    } catch (err) {
      release();
      throw err;
    }
  }

  private async startTurn(
    text: string,
    model: OfficeAgentModel,
    signal: AbortSignal | undefined,
    waitForBudget: () => Promise<{ waitedMs: number }>,
    turn: TurnOptions,
    release: () => void,
  ): Promise<CopilotStream> {
    const app = this.app;
    const workflow = this.workflow;
    if (signal?.aborted) throw new DOMException("Aborted", "AbortError");
    const effort = turnEffort(app, model, turn.reasoningEffort);
    const { deleter } = this; // the turn's own conversation's, also when another one begins before the turn has ended
    await deleter?.turnStarting(signal);
    let c: AugLoopConnection;
    try {
      c = await this.connect(signal);
      if (signal?.aborted) throw new DOMException("Aborted", "AbortError");
    } catch (err) {
      deleter?.turnEnded(""); // no turn went out: the deletion that this one put off is due again
      throw err;
    }
    // The agent kept the conversation in a session that is gone, and the turn would go on another one,
    // which has nothing of it. A caller that needs the earlier turns is told, and the turn isn't sent;
    // for any other caller the turn opens a new conversation. The caller of a later turn that was called
    // while this one was going isn't told: that turn has no conversation when it begins, and opens one.
    if (workflow.conversationInSession && this.home && c !== this.home) {
      log.info(`${app.name}'s agent kept this conversation in a session that is gone — ${turn.onConversationLost ? "the turn isn't sent, and its caller is told" : "the turn opens a new conversation"}`);
      this.forget();
      if (turn.onConversationLost) {
        deleter?.turnEnded("");
        release();
        const lost = endedTurn(null);
        lost.conversationLost = true;
        try { turn.onConversationLost(); } catch (e) { log.error("onConversationLost failed:", (e as Error).message); }
        return lost;
      }
    }
    const unsent = contractResult(app, contractEntryFor(app, c, model));
    if (unsent) {
      log.info(`Not sending the turn: ${unsent.message}`);
      deleter?.turnEnded("");
      release();
      return endedTurn(unsent);
    }

    const n = this.turns++;
    /** The conversation that the turn goes into: none for a conversation's first turn. */
    let sentInto = this.serverId;
    /** The turn goes on with a conversation that the agent keeps in the turn's session: no other session has it. */
    let continues = workflow.conversationInSession === true && n > 0;
    log.info(`${app.name} turn ${n}: selectedModel=${model.selectedModel}${effort ? `, reasoningEffort=${effort}` : ""}, cid=${this.serverId || "new"}, text=${JSON.stringify(trunc(text, 200))} (${text.length} chars)`);
    recordTurn(); // what that line is to the turn budget (turn-budget.ts)

    const out = new OfficeAgentTurn(turn.onReasoning);
    out.turnCount = this.turns;
    out.contentOrigin = `${app.name}/${model.selectedModel}`;

    const firstAnswerMs = this.opts.firstAnswerMs ?? FIRST_ANSWER_MS;
    const turnSilenceMs = this.opts.turnSilenceMs ?? TURN_SILENCE_MS;
    const turnActivityMs = this.opts.turnActivityMs ?? TURN_ACTIVITY_MS;
    // What changes when the turn is sent again.
    let requestId = "";
    let signalItem = "";
    let signalMessage = "";
    let sentAt = Date.now();
    /** How many sessions the turn has gone to. */
    let sessions = 1;
    /** One session of the turn hasn't been counted in `sessions`: it closed before the turn's signal had left the client. */
    let uncounted = false;
    let resending = false;
    /** The turn's signal has been sent again after an apology (APOLOGY_SENT_AGAIN). */
    let sentAfterApology = false;
    let unlisten = () => {};
    let letGo = () => {};
    /** The items of the session already read, by ID and sequence number. */
    const seenItems = new Set<string>();
    /** The agent has sent something for this turn's request. */
    let answered = false;
    let lastFrame = Date.now();
    /** When the client last sent a message of the turn's (its signal, a function's result, a contract ask). */
    let lastSent = Date.now();
    let stopped = false;
    /** The turn is stopped, and its cancel waits for its first annotation. */
    let cancelDue = false;
    /** The agent has said the conversation takes its next turn (after a stop). */
    let ready = false;

    const finish = (err?: Error) => {
      if (out.finished) return;
      clearInterval(watch);
      letGo();
      unlisten();
      signal?.removeEventListener("abort", onAbort);
      if (!out.turnState) out.turnState = out.result?.value === "Success" ? "Completed" : "Failed";
      if (model.budget && !contractHasNoAllowances(app)) out.metering = allowancesLeft(app.backend);
      const left = model.budget ? meteredAllowance(out.metering, model.budget) : null;
      // The contract has one of the two counts, and a map both (metering.ts).
      const known = [left?.daily !== undefined ? `${left.daily} left today` : "", left?.weekly !== undefined ? `${left.weekly} left this week` : ""].filter(Boolean);
      const status = out.result?.value ?? (err ? `error: ${err.message}` : stopped ? "stopped" : "no result");
      log.info(`${app.name} turn ${n} ended: ${status}${out.result?.errorCode ? ` (${out.result.errorCode})` : ""}, ${out.fullText.length} chars${out.reasoning ? `, reasoning ${out.reasoning.length} chars` : ""}${known.length ? `; of its model's turns ${known.join(", ")}` : ""}`);
      deleter?.turnEnded(this.wasGiven(this.serverId) ? "" : this.serverId);
      // The line doesn't begin `<app> turn <n>:`, which the turn budget reads as a turn that was sent (turn-budget.ts).
      try { reader.ended?.(err ? null : out.result); } catch (e) { log.info(`Turn ${n} of ${app.name}'s agent: ${(e as Error).message}`); }
      out.finish(err);
      // A stopped turn's conversation takes the next turn once the agent says it is ready.
      const says = reader.readyAfterStop?.bind(reader);
      if (stopped && !ready && says && c.alive) {
        const request = requestId;
        const timer = setTimeout(() => { stopListening(); release(); }, CANCEL_GRACE_MS);
        timer.unref?.();
        const stopListening = c.listen((m) => {
          if (!says(m, request)) return;
          clearTimeout(timer);
          stopListening();
          release();
        }, () => { clearTimeout(timer); release(); });
      } else release();
    };

    const cancel = () => {
      stopped = true;
      cancelDue = false;
      try { c.cancelSignal(workflow.signal.type, signalItem); } catch {}
    };

    /** Cancel the turn and end its stream: when the agent says it has stopped, or CANCEL_GRACE_MS later. */
    const stop = () => {
      cancel();
      setTimeout(() => finish(), CANCEL_GRACE_MS).unref?.();
    };

    const onAbort = () => {
      if (stopped || out.finished) return;
      log.info(`Request aborted — stopping ${app.name} turn ${n}`);
      stopped = true;
      if (c.withdraw(signalMessage)) ready = true; // it still waited for a new socket: the server has nothing of the turn
      if (ready || resending) finish(); // resending: the signal sent first is given up already, and no other has gone
      else if (answered) stop();
      else cancelDue = true;
    };

    /** The agent sent something for the turn. */
    const heard = () => {
      answered = true;
      lastFrame = Date.now();
      if (cancelDue) stop();
    };

    const end = (result: TurnResult, messageType: string | null = null) => {
      if (result.errorCode === OFFICE_AGENT_USER_THROTTLED) recordThrottle();
      // An answered turn on a model with an allowance takes one of its turns.
      if (result.value === "Success" && model.budget && !contractHasNoAllowances(app)) noteMeteredTurn(model.budget);
      out.result = result;
      if (messageType) out.messageType = messageType;
      if (result.value !== "Success") out.discard();
      finish();
    };

    /** Tell the turn's caller that the conversation is lost, once. */
    let toldLost = false;
    const tellLost = () => {
      if (toldLost) return;
      toldLost = true;
      try { turn.onConversationLost?.(); } catch (e) { log.error("onConversationLost failed:", (e as Error).message); }
    };

    /**
     * Take the conversation ID the server names. Another one than the turn was sent
     * into means that the turn is the first of a new conversation, read without the
     * history. The server hasn't been seen to do that: it answered an ID it doesn't
     * have under that ID, without history, and nothing in the annotations said so
     * (docs/hypotheses.md §78 F232).
     */
    const follow = (id: unknown) => {
      if (typeof id !== "string" || !id) return;
      // Its chat is in the user's history from now until the proxy deletes it, which
      // it does again after each later turn. The list takes an ID once.
      if (deleter && !this.wasGiven(id)) ledger?.add({ session: id, mode: app.backend, at: Date.now() });
      if (id === this.serverId) return;
      const lost = !!this.serverId;
      if (lost) log.info(`${app.name}'s agent answered turn ${n} in conversation ${id}, not in ${this.serverId}: it no longer has that one`);
      this.serverId = id;
      if (!lost || out.conversationLost) return;
      out.conversationLost = true;
      // Known from the turn's first annotation, before the model has answered:
      // the caller can stop the turn there and send the history instead.
      tellLost();
    };

    const reader = workflow.turn({
      app,
      model,
      effort,
      text,
      n,
      webSearch: this.opts.webSearch,
      out,
      connection: () => c,
      requestId: () => requestId,
      stopped: () => stopped,
      heard,
      seen: () => { lastFrame = Date.now(); },
      sent: () => { lastSent = Date.now(); },
      follow,
      ready: () => { ready = true; },
      end,
      finish: () => finish(),
      cancel,
    });

    const onMessage = (m: Json) => {
      if (m.H_?.T_ === `${SESSION_PROTOCOL}ErrorResponse` && m.messageId === signalMessage) {
        finish(new Error(`AugLoop refused the chat signal: ${m.code ?? ""} ${m.error ?? ""}`.trim()));
        return;
      }
      // The refusal of a message that is too large names no message. While a long turn has had no answer yet, it
      // is taken for the refusal of the turn's signal: the turn ends at once, and isn't sent again. The length is
      // counted in bytes, as a message's size is. A turn that was stopped meanwhile ends too: the agent has nothing
      // of it to cancel.
      if (m.H_?.T_ === `${SESSION_PROTOCOL}ErrorResponse` && m.messageId === undefined && Number(m.code) === 413 && !answered && Buffer.byteLength(text) >= OFFICE_AGENT_LONG_TURN_CHARS) {
        answered = true;
        if (stopped) {
          ready = true;
          finish();
          return;
        }
        end({ value: "InternalError", errorCode: OFFICE_AGENT_MESSAGE_TOO_LARGE, message: `AugLoop refused the turn's signal, of ${text.length} characters, as too large (${m.error ?? m.code}).` });
        return;
      }
      const at: string = typeof m.annotationType === "string" ? m.annotationType : "";
      if (!workflow.reads(at)) return;
      for (const item of itemsOf(m)) {
        if (out.finished) return; // an item before this one has ended the turn
        // Each item once. A session connected to again has its annotations
        // activated again, and the server may then send the ones it has a
        // second time: a piece read twice would double the reply's text.
        const b: Json = item?.body ?? {};
        if (typeof item?.id === "string" && item.id) {
          const key = `${item.id}:${b.M_?.seq ?? ""}`;
          if (seenItems.has(key)) continue;
          seenItems.add(key);
        }
        // An apology in place of an annotation: the workflow failed the signal it names.
        if (b.H_?.T_ === APOLOGY) {
          const path: unknown = b.scopeItemReference?.referencedPath;
          if (!Array.isArray(path) || path.at(-1) !== signalItem) continue;
          const reason = apologyReason(b.errorCode);
          log.info(`AugLoop's workflow failed the chat signal of turn ${n} (${reason}): ${trunc(JSON.stringify(b), 300)}`);
          if (stopped) { finish(); return; }
          if (reason === APOLOGY_SENT_AGAIN && !answered && !sentAfterApology) {
            sentAfterApology = true;
            void sendAgain("its signal failed before the agent answered", false);
            return;
          }
          answered = true;
          const message = `AugLoop's workflow for ${app.name}'s agent failed the turn's signal and sent an apology in place of an answer (${reason}).`;
          end(reason === "WorkflowExecutionThrottled" ? { value: "Throttled", errorCode: `apology_${reason}`, message } : { value: "InternalError", errorCode: `apology_${reason}`, message });
          return;
        }
        reader.item(at, b);
      }
    };

    /** Send the turn's signal over `connection`, as a request of its own. */
    const send = (connection: AugLoopConnection) => {
      // Item IDs are a session's own.
      if (connection !== c) seenItems.clear();
      c = connection;
      if (workflow.conversationInSession) this.home = c;
      letGo = c.hold();
      requestId = randomUUID();
      out.messageId = requestId;
      answered = false; // nothing has come for this request yet
      sentAt = lastFrame = lastSent = Date.now();
      unlisten = c.listen(onMessage, () => {
        // Closed with nothing of the turn answered (a socket that couldn't be
        // replaced, a session its slice no longer had), or with a turn that the
        // agent had acknowledged and not begun (OfficeAgentTurnReader.waiting):
        // the turn goes to a new session, as after one that stays silent. Not when
        // it was closed (close()).
        const begun = answered && (out.hasContent || reader.waiting?.() !== true);
        // A signal that still waited for a new socket never left the client: it isn't one of the FIRST_ANSWER_SENDS.
        // That holds for one session of a turn: otherwise a service that closes each new session immediately would have
        // the turn go to new sessions without end.
        if (c.withdraw(signalMessage) && !uncounted) {
          uncounted = true;
          sessions--;
        }
        if (!begun && !stopped && !out.finished && sessions < FIRST_ANSWER_SENDS && this.connection === c) {
          void sendAgain(answered ? "its connection closed before the agent had begun it" : "its connection closed before the agent answered", true);
          return;
        }
        // An error also when part of the reply has come: the caller takes a stream that ends without one for the whole.
        finish(stopped ? undefined : new Error("The AugLoop connection closed during the turn"));
      });
      const sent = c.signal(workflow.signal.type, workflow.signal.bases, {
        ...reader.signal({ requestId, conversationId: this.serverId, clientConversationId: this.clientId }),
        ...this.opts.signalFields,
      }, workflow.signal.itemIsRequest ? requestId : undefined);
      signalItem = sent.itemId;
      signalMessage = sent.messageId;
    };

    /** Close the turn's session, whose agent answers nothing, so that no other turn waits for it. */
    const dropSession = () => {
      if (this.connection === c) this.connection = null;
      c.close();
    };

    /**
     * The turn's session is gone, and it was to go on with a conversation that
     * the agent kept there: the turn ends unanswered, with the conversation lost,
     * and its caller, which passed onConversationLost, sends the history in a
     * new one.
     */
    const endLost = () => {
      out.conversationLost = true;
      finish();
      dropSession();
      this.forget();
      tellLost();
    };

    /** The turn is to open a conversation when it goes again: it is that conversation's first turn, counted when its signal goes. */
    let opens = false;
    /**
     * The turn goes to another session, and the agent keeps a conversation in
     * its session: the turn opens a conversation there. That is so for a
     * conversation's first turn, and for a later one whose caller passed no
     * onConversationLost (as in startTurn). The chats of the
     * conversation that the turn was sent into and of the one that the first
     * session's agent named for it are deleted with the turn's own chat.
     */
    const openAnother = () => {
      for (const id of new Set([sentInto, this.serverId])) if (id && !this.wasGiven(id)) deleter?.leftBehind(id);
      if (!continues) {
        this.serverId = sentInto;
        return;
      }
      this.forget();
      opens = true;
      sentInto = "";
      continues = false;
    };

    /**
     * The agent sent nothing for the turn, or has acknowledged it and not begun
     * it (OfficeAgentTurnReader.waiting): send it again, on a new session when
     * `anew`. A session's workflows now and then never answer, though the server
     * took the signal (docs/hypotheses.md §78). The account's throttle may count
     * the second signal too, so it waits for the turn budget and is recorded, as
     * a turn that ModelSession sends again is. Nothing is sent once the request
     * was aborted meanwhile.
     *
     * A new session has nothing of a conversation that the agent keeps in its
     * session: a later turn of that conversation ends unanswered, with the
     * conversation lost, when its caller passed onConversationLost, and opens a
     * new conversation otherwise. The same holds when the turn was to go again on
     * its own session and that session ended meanwhile.
     */
    const sendAgain = async (why: string, anew: boolean) => {
      if (anew && continues && turn.onConversationLost) {
        log.info(`Turn ${n} of ${app.name}'s agent: ${why}, and the agent kept the conversation in that session — it is lost`);
        try { c.cancelSignal(workflow.signal.type, signalItem); } catch {}
        endLost();
        return;
      }
      resending = true;
      log.info(`Turn ${n} of ${app.name}'s agent: ${why} — sending it again${anew && continues ? ", in a new conversation: the agent kept this one in that session" : ""}`);
      unlisten();
      letGo();
      unlisten = () => {};
      letGo = () => {};
      if (anew) {
        try { c.cancelSignal(workflow.signal.type, signalItem); } catch {}
        dropSession();
        sessions++;
        if (workflow.conversationInSession) openAnother();
      }
      try {
        await waitForBudget();
        const next = await this.connect(signal);
        if (out.finished) return;
        if (!anew && workflow.conversationInSession && next !== c) {
          if (continues && turn.onConversationLost) {
            log.info(`Turn ${n} of ${app.name}'s agent: its session ended before it went again, and the agent kept the conversation there — it is lost`);
            endLost();
            return;
          }
          log.info(`Turn ${n} of ${app.name}'s agent: its session ended before it went again — it opens a conversation on the new one`);
          openAnother();
        }
        log.info(`${app.name} turn ${n}: sent again${anew ? " on a new session" : ""}`);
        recordTurn();
        if (opens) {
          opens = false;
          this.turns = 1;
          out.turnCount = this.turns;
        }
        send(next);
      } catch (err: any) {
        finish(err instanceof Error ? err : new Error(String(err)));
      } finally {
        resending = false;
      }
    };

    // A turn given up is cancelled first, as the pane cancels the signal it stops
    // waiting for: the agent would otherwise go on with a turn nobody reads.
    const giveUp = (why: string) => {
      cancel();
      finish(new Error(why));
    };

    const watch = setInterval(() => {
      if (out.finished || resending) return;
      // The agent has acknowledged the signal and not begun the turn (OfficeAgentTurnReader.waiting).
      const waiting = answered && !stopped && !out.hasContent && reader.waiting?.() === true;
      // The wait begins again on a new socket: without one nothing that the agent sends can arrive.
      const since = answered && !waiting ? null : c.connectedSince;
      if (since !== null && Date.now() - Math.max(sentAt, since) > firstAnswerMs) {
        if (!cancelDue && sessions < FIRST_ANSWER_SENDS) {
          const waited = Math.round((Date.now() - sentAt) / 1000);
          void sendAgain(waiting ? `the agent hadn't begun it after ${waited} s` : `nothing came for it in ${waited} s`, true);
          return;
        }
        // A turn that the agent has acknowledged isn't given up: the agent can still begin it.
        if (!waiting) {
          if (cancelDue) { cancel(); finish(); }
          else giveUp(`${app.name}'s agent sent nothing for the turn in ${Math.round(firstAnswerMs / 1000)} s, on ${sessions} sessions`);
          dropSession();
          return;
        }
      }
      if (Date.now() - lastFrame > turnSilenceMs) {
        giveUp(`${app.name}'s agent sent nothing for ${Math.round(turnSilenceMs / 60_000)} min`);
        return;
      }
      // A long silent turn: keep the session from being idle (TURN_ACTIVITY_MS).
      if (answered && !stopped && Date.now() - lastSent >= turnActivityMs) {
        lastSent = Date.now();
        askContract(app, c, model).catch((err: Error) => log.info(`${app.name}'s model contract, asked during turn ${n}: ${err.message}`));
      }
    }, Math.min(5_000, Math.max(10, Math.floor(Math.min(firstAnswerMs, turnSilenceMs, turnActivityMs) / 4))));
    watch.unref?.();

    signal?.addEventListener("abort", onAbort, { once: true });
    try {
      send(c);
    } catch (err: any) {
      this.turns--;
      finish(err instanceof Error ? err : new Error(String(err)));
      throw err;
    }
    return out;
  }
}
