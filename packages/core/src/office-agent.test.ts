import { mkdtempSync, readFileSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { fakeAugLoop, fakeOfficeAgent, type FakeAugLoop, type FakeTurn } from "./augloop-server.fixture.js";
import {
  ChatDeleter,
  OFFICE_AGENT_ANNOTATIONS,
  OFFICE_AGENT_APOLOGIES,
  OfficeAgentSession,
  adjustmentResult,
  contractResult,
  deleteOfficeAgentChats,
  listOfficeAgentChats,
  noteOfficeAgentUsedUp,
  officeAgentChatDeletionsSettled,
  officeAgentChatSignal,
  officeAgentContractSignal,
  officeAgentEffort,
  officeAgentModelFor,
  officeAgentUsedUp,
  readOfficeAgentContract,
  refreshOfficeAgentAllowance,
  parseThought,
  resetOfficeAgentChatTracking,
  officeAgentRefuses,
  resetOfficeAgentContracts,
  resetOfficeAgentEfforts,
  restOfMessage,
  resultOfStatus,
  trackOfficeAgentChats,
  type OfficeAgentApp,
  type OfficeAgentSessionOptions,
} from "./office-agent.js";
import { allowancesLeft, noteMetering, resetMetering } from "./metering.js";
import { resetPriorityAccessState } from "./priority-access.js";
import { RuntimeLedger } from "./runtime-ledger.js";
import { TurnBudgetHold, budgetConfig, proxyBudgetStatus, readLogEvents, resetTurnBudget } from "./turn-budget.js";

const AGENT = "AugLoop_OfficeAgent_";
const CHAT_SIGNAL = `${AGENT}OfficeAgentSignal`;

/** An app of the tests' own: what the workflow's code does with any app's values. */
const APP: OfficeAgentApp = {
  backend: "testapp",
  name: "TestApp",
  client: { appName: "TestApp", appVersion: "1.0", runtimeVersion: "3.0", origin: "https://testapp.example", flights: ["Some.Flight:True"], annotations: OFFICE_AGENT_ANNOTATIONS, apologies: OFFICE_AGENT_APOLOGIES },
  models: [
    { base: "claude-sonnet-5.5", selectedModel: "sonnet-id", label: "Sonnet 5.5", family: "Claude", listed: true },
    { base: "claude-opus-5.5", selectedModel: "Opus55", label: "Opus 5.5", family: "Claude", listed: true },
    { base: "claude-fable-5.2", selectedModel: "fable-id", label: "Fable 5.2", family: "Claude", credits: true, listed: true },
    { base: "gpt-6.2-sol", selectedModel: "sol-id", effort: "medium", minEffort: "low", label: "GPT-6.2 Sol", buttonLabel: "Sol", family: "GPT", listed: true },
    { base: "gpt-6.1-sol", selectedModel: "old-sol-id", effort: "low", label: "GPT-6.1 Sol", family: "GPT", listed: true },
    { base: "unlisted", selectedModel: "unlisted-id", label: "Unlisted", family: "GPT", listed: false, chatMode: false },
    { base: "auto", selectedModel: "Auto", label: "Auto", family: "Claude", listed: true },
  ],
  contractApp: "testapp-contract",
  context: { clientSurface: "testapp-user", interactionMode: "chat_only", clientFeatures: ["FeatureOne", "FeatureTwo"] },
  signal: { capabilities: ["skills", "connectors"] },
  functions: { "testapp.read_document": "<empty-document/>" },
  history: { source: "testapp-source", productThreadType: "TestAppThread", scenario: "TestAppScenario" },
};

/** An app whose models count on allowances: the counts are those of Word's allowances, whose keys a metering map has. */
const METERED: OfficeAgentApp = {
  ...APP,
  backend: "word",
  models: [
    ...APP.models.map((m) => (m.base === "claude-opus-5.5" ? { ...m, budget: "word-opus-5.5" as const } : m)),
    { base: "claude-opus-5", selectedModel: "Opus5", budget: "word-opus", label: "Opus 5", family: "Claude", listed: false },
    { base: "claude-opus-4.8", selectedModel: "Opus48", budget: "word-opus", label: "Opus 4.8", family: "Claude", listed: false },
  ],
  otherBudgets: { sonnet55: "word-sonnet-5.5" },
};

// What a contract's entry has, as Word's has it (docs/hypotheses.md §78 F229, F239).
/** A model with an allowance: the turns used, for the period with fewer turns left. */
const used = (usedAllowance: number, totalAllowance = 40, limitingPeriod = "daily") => ({ usageDetails: { limitingPeriod, allowanceType: "turn", usedAllowance, totalAllowance } });
/** One whose allowance is used up. */
const USED_UP = { availabilityState: "disabled_by_usage", restriction: { reason: "opus_turn_limit", limitingPeriod: "daily", allowanceType: "turn", usedAllowance: 40, totalAllowance: 40 } };
/** One that M365 bills by Copilot credits, for an account that can't pay with them. */
const UNPAID = { availabilityState: "disabled_by_billing", restriction: { reason: "billing_access_denied", allowanceType: "credits", accessDenied: { reason: "not_entitled" } } };

describe("an app's models", () => {
  it("names each by the proxy's name and by the ID its turns send", () => {
    expect(officeAgentModelFor(APP, "claude-opus-5.5")).toMatchObject({ selectedModel: "Opus55", label: "Opus 5.5" });
    expect(officeAgentModelFor(APP, "opus55").base).toBe("claude-opus-5.5");
    expect(officeAgentModelFor(APP, "CLAUDE-SONNET-5.5").selectedModel).toBe("sonnet-id");
    expect(officeAgentModelFor(APP, "auto").selectedModel).toBe("Auto");
  });

  it("sends any other name as the ID itself", () => {
    expect(officeAgentModelFor(APP, "NotAModel123")).toMatchObject({ base: "NotAModel123", selectedModel: "NotAModel123", listed: false, family: "GPT" });
    expect(officeAgentModelFor(APP, "Sonnet99").family).toBe("Claude");
  });

  it("sends an ID outside the table in the mode of the entry on its allowance, else of Auto", () => {
    const mode = (selectedModel: string): OfficeAgentApp => ({ ...METERED, models: METERED.models.map((m) => (m.selectedModel === selectedModel ? { ...m, chatMode: false } : m)), otherBudgets: { opus47: "word-opus" } });
    expect(officeAgentModelFor(mode("Auto"), "NotAModel123").chatMode).toBe(false);
    expect(officeAgentModelFor(mode("Auto"), "Opus47").chatMode).toBeUndefined();
    expect(officeAgentModelFor(mode("Opus5"), "Opus47").chatMode).toBe(false);
    expect(officeAgentModelFor(mode("Opus5"), "NotAModel123").chatMode).toBeUndefined();
  });

  it("names the allowance that an ID outside the table counts on, when the app says one", () => {
    expect(officeAgentModelFor(METERED, "Sonnet55")).toMatchObject({ selectedModel: "Sonnet55", budget: "word-sonnet-5.5" });
    expect(officeAgentModelFor(METERED, "NotAModel123").budget).toBeUndefined();
    expect(officeAgentModelFor(APP, "Sonnet55").budget).toBeUndefined();
  });

  it("officeAgentEffort: the request's level when the workflow has it, else the entry's own", () => {
    const sonnet = officeAgentModelFor(APP, "claude-sonnet-5.5");
    const sol = officeAgentModelFor(APP, "gpt-6.2-sol");
    expect(officeAgentEffort(sonnet, undefined)).toBeUndefined();
    expect(officeAgentEffort(sol, undefined)).toBe("medium");
    expect(officeAgentEffort(sol, "high")).toBe("high");
    expect(officeAgentEffort(sonnet, "XHIGH")).toBe("xhigh");
    expect(officeAgentEffort(sonnet, "minimal")).toBe("low");
    expect(officeAgentEffort(sonnet, "ultra")).toBe("max");
    expect(officeAgentEffort(sonnet, "none")).toBe("none");
    expect(officeAgentEffort(sol, "extreme")).toBe("medium");
  });

  it("officeAgentEffort: a level below the entry's lowest goes as its lowest", () => {
    const sol = officeAgentModelFor(APP, "gpt-6.2-sol");
    expect(officeAgentEffort(sol, "none")).toBe("low");
    expect(officeAgentEffort(sol, "minimal")).toBe("low");
    expect(officeAgentEffort(sol, "low")).toBe("low");
    expect(officeAgentEffort(sol, "max")).toBe("max");
    expect(officeAgentEffort(sol, undefined)).toBe("medium");
  });
});

describe("officeAgentUsedUp: what is known of a model's allowance when a request comes", () => {
  const refused = { window: "day" as const, resetsAt: new Date(Date.now() + 3_600_000), message: "40 of 40 turns for the day" };
  const reset = () => {
    resetMetering();
    resetPriorityAccessState();
    resetOfficeAgentContracts();
  };
  beforeEach(reset);
  afterEach(reset);

  it("is null when nothing is known", () => {
    expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
    expect(officeAgentUsedUp(METERED, "auto")).toBeNull();
  });

  it("doesn't go by the counts until the contract has said whether the account pays with credits", () => {
    noteMetering({ ClaudeOpus55QueryDailyWord: 0, ClaudeOpus55QueryWeeklyWord: 30 });
    expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
  });

  it("goes by the server's refusal, for every model on the same allowance", () => {
    noteOfficeAgentUsedUp(METERED, "claude-opus-5", refused);
    expect(officeAgentUsedUp(METERED, "claude-opus-5")).toBe(refused);
    expect(officeAgentUsedUp(METERED, "claude-opus-4.8")).toBe(refused);
    expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
    // A model whose allowance has no keys is remembered on its own.
    noteOfficeAgentUsedUp(METERED, "NotAModel123", refused);
    expect(officeAgentUsedUp(METERED, "NotAModel123")).toBe(refused);
    expect(officeAgentUsedUp(METERED, "NotAModel124")).toBeNull();
  });
});

describe("signals", () => {
  const base = { query: "hello", selectedModel: "Opus55", requestId: "r1", clientConversationId: "c1" };

  it("officeAgentChatSignal: the app's own values, the model, no document, no search of the user's files", () => {
    const body = officeAgentChatSignal(APP, { ...base, conversationId: "" });
    expect(body).toMatchObject({ conversationId: "", clientConversationId: "c1", requestId: "r1", isNewConversation: true, isAgentInChatMode: true });
    expect(body.capabilities).toEqual({ skills: [], connectors: [] });
    expect(body.content).toMatchObject({ messageType: "Chat", query: "hello" });
    const context = body.content.messageAnnotations[0];
    expect(context).toMatchObject({ id: "app-context", messageAnnotationType: "AppContext" });
    expect(context.messageAnnotationMetadata).toEqual({
      app: "TestApp",
      selectedModel: "Opus55",
      clientSurface: "testapp-user",
      inferenceMode: "standard",
      webSearch: true,
      enterpriseSearch: false,
      isAgentInChatMode: true,
      interactionMode: "chat_only",
      source: ["keyboard"],
      clientFeatures: ["FeatureOne", "FeatureTwo"],
      isConversationHandoff: false,
    });
    expect("reasoningEffort" in context.messageAnnotationMetadata).toBe(false);
    // No document's URL and no sensitivity label.
    expect(JSON.stringify(body)).not.toMatch(/FileUrl|xMetadata|SensitivityLabel/i);
  });

  it("officeAgentChatSignal: without the Chat mode, no interaction mode, and the chat-mode flags false", () => {
    const body = officeAgentChatSignal(APP, { query: "q", selectedModel: "sol-id", requestId: "r1", clientConversationId: "c1", conversationId: "", chatMode: false });
    const meta = body.content.messageAnnotations[0].messageAnnotationMetadata;
    expect(meta.isAgentInChatMode).toBe(false);
    expect("interactionMode" in meta).toBe(false);
    expect(body.isAgentInChatMode).toBe(false);
    // The default is the Chat mode.
    const chat = officeAgentChatSignal(APP, { query: "q", selectedModel: "Opus55", requestId: "r1", clientConversationId: "c1", conversationId: "" });
    expect(chat.content.messageAnnotations[0].messageAnnotationMetadata).toMatchObject({ isAgentInChatMode: true, interactionMode: "chat_only" });
    expect(chat.isAgentInChatMode).toBe(true);
  });

  it("officeAgentChatSignal: the fields that an app's pane adds to the message and to the body", () => {
    const app: OfficeAgentApp = { ...APP, signal: { capabilities: ["plugins"], content: { includeCustomSkills: false }, body: { appMetadata: { testapp: { tools: [] } } } } };
    const body = officeAgentChatSignal(app, { ...base, conversationId: "" });
    expect(body.capabilities).toEqual({ plugins: [] });
    expect(body.appMetadata).toEqual({ testapp: { tools: [] } });
    expect(body.content).toMatchObject({ messageType: "Chat", query: "hello", includeCustomSkills: false });
    // The turn's own fields are there, as they are without the app's fields.
    expect(body).toMatchObject({ requestId: "r1", isNewConversation: true, isAgentInChatMode: true });
    expect("appMetadata" in officeAgentChatSignal(APP, { ...base, conversationId: "" })).toBe(false);
  });

  it("officeAgentChatSignal: throws for an app without one of the two fields that the chat signal of the OfficeAgent workflow needs", () => {
    for (const field of ["context", "signal"] as const) {
      expect(() => officeAgentChatSignal({ ...APP, [field]: undefined }, { ...base, conversationId: "" }), field).toThrow("TestApp has no context or no signal");
    }
  });

  it("officeAgentChatSignal: a later turn names the server's conversation, and a level when there is one", () => {
    const body = officeAgentChatSignal(APP, { ...base, conversationId: "server-1", effort: "high", webSearch: false });
    expect(body).toMatchObject({ conversationId: "server-1", isNewConversation: false });
    expect(body.content.messageAnnotations[0].messageAnnotationMetadata).toMatchObject({ reasoningEffort: "high", webSearch: false });
  });

  it("officeAgentContractSignal: the picker's entries without Auto, and the turn's own entry when the picker hasn't got it", () => {
    const listed = officeAgentContractSignal(APP, "r1");
    expect(listed).toMatchObject({ appName: "testapp-contract", requestId: "r1" });
    expect(listed.models.map((m: any) => m.modelId)).toEqual(["sonnet-id", "Opus55", "fable-id", "sol-id", "old-sol-id"]);
    expect(listed.models.find((m: any) => m.modelId === "sol-id")).toEqual({ modelId: "sol-id", entryId: "sol-id:medium", displayName: "GPT-6.2 Sol", buttonLabel: "Sol", family: "GPT", availabilityState: "available", isDefault: false, defaultReasoningLevel: "medium" });
    expect(listed.models.find((m: any) => m.modelId === "Opus55")).toMatchObject({ entryId: "Opus55:default", buttonLabel: "Opus 5.5", family: "Claude" });
    const extra = officeAgentContractSignal(APP, "r2", officeAgentModelFor(APP, "Opus48"));
    expect(extra.models.at(-1)).toMatchObject({ modelId: "Opus48", entryId: "Opus48:default" });
    expect(officeAgentContractSignal(APP, "r3", officeAgentModelFor(APP, "unlisted")).models.at(-1)).toMatchObject({ modelId: "unlisted-id" });
    expect(officeAgentContractSignal(APP, "r4", officeAgentModelFor(APP, "auto")).models).toHaveLength(listed.models.length);
    expect(officeAgentContractSignal(APP, "r5", officeAgentModelFor(APP, "claude-opus-5.5")).models).toHaveLength(listed.models.length);
  });

  it("officeAgentContractSignal: entries by their model ID alone, for an app whose pane names them so", () => {
    const app: OfficeAgentApp = { ...APP, contractEntryIds: false };
    const listed = officeAgentContractSignal(app, "r1", officeAgentModelFor(app, "Opus48"));
    expect(listed.models.map((m: any) => m.modelId)).toEqual(["sonnet-id", "Opus55", "fable-id", "sol-id", "old-sol-id", "Opus48"]);
    expect(listed.models.some((m: any) => "entryId" in m)).toBe(false);
    expect(listed.models.find((m: any) => m.modelId === "Opus55")).toEqual({ modelId: "Opus55", displayName: "Opus 5.5", buttonLabel: "Opus 5.5", family: "Claude", availabilityState: "available", isDefault: false });
  });
});

describe("reading the answer", () => {
  it("restOfMessage: nothing when the completed text is the message again", () => {
    expect(restOfMessage("Hello there", "Hello there")).toBe("");
    expect(restOfMessage("Hello there\n\n", "Hellothere")).toBe("");
  });

  it("restOfMessage: the rest when the completed text is the rest and then the message again", () => {
    expect(restOfMessage("Hello", " world.Hello world.")).toBe(" world.");
    // The repeat can come without its spaces; the rest keeps the model's own.
    expect(restOfMessage("The answer", " is 42.Theansweris42.")).toBe(" is 42.");
    expect(restOfMessage("line one\n", "line two\nline one\nline two\n")).toBe("line two");
  });

  it("restOfMessage: the message when no piece came and the text is the message twice", () => {
    expect(restOfMessage("", "[^a-z]+\n\n[^a-z]+\n\n")).toBe("[^a-z]+");
    expect(restOfMessage("", "[^a-z]+")).toBeNull();
  });

  it("restOfMessage: null for any other text", () => {
    expect(restOfMessage("Hello", "Goodbye")).toBeNull();
    expect(restOfMessage("Hello", "Hell")).toBeNull();
  });

  it("parseThought: a header and a text, or null for text that isn't that JSON", () => {
    expect(parseThought('{"headerText":" Planning ","text":"first step"}')).toEqual({ header: "Planning", text: "first step" });
    expect(parseThought('{"headerText":"Only a header"}')).toEqual({ header: "Only a header", text: "" });
    expect(parseThought("plain text")).toBeNull();
    expect(parseThought('{"text":"no header"}')).toBeNull();
    expect(parseThought("{broken")).toBeNull();
  });

  it("resultOfStatus: the workflow's statuses as the handler's results", () => {
    expect(resultOfStatus(APP, "complete")).toEqual({ value: "Success" });
    for (const s of ["error_throttled", "error_user_throttled", "error_llm_scenario_throttled", "error_rdx_throttled", "error_metering_enterprise_at_capacity"]) {
      expect(resultOfStatus(APP, s)).toMatchObject({ value: "Throttled", errorCode: s });
    }
    expect(resultOfStatus(APP, "error_metering_consumer_credits_exhausted")).toMatchObject({ value: "Forbidden", errorCode: "error_metering_consumer_credits_exhausted" });
    expect(resultOfStatus(APP, "error_rai_policy_violation", "No.")).toEqual({ value: "Disengaged", errorCode: "error_rai_policy_violation", message: "No." });
    expect(resultOfStatus(APP, "error_dlp_policy_violation")).toEqual({ value: "Disengaged", errorCode: "error_dlp_policy_violation" });
    expect(resultOfStatus(APP, "error_internal_error", "Something went wrong.")).toEqual({ value: "InternalError", errorCode: "error_internal_error", message: "Something went wrong." });
    expect(resultOfStatus(APP, "")).toEqual({ value: "InternalError", errorCode: "no_status" });
  });

  it("adjustmentResult: a used-up turn allowance, a model the account can't pay for, a warning", () => {
    expect(adjustmentResult(APP, { requestedModelId: "Opus55", effectiveSelection: "auto", reason: "opus_turn_limit", limitingPeriod: "daily", allowanceType: "turn", usedAllowance: 40, totalAllowance: 40 }))
      .toMatchObject({ value: "OutOfCredits", errorCode: "opus_turn_limit", message: expect.stringContaining("40 of 40 turns for the day") });
    expect(adjustmentResult(APP, { requestedModelId: "Opus55", effectiveSelection: "auto", reason: "opus_turn_limit", limitingPeriod: "weekly", allowanceType: "turn" })?.message).toContain("for the week");
    expect(adjustmentResult(APP, { requestedModelId: "fable-id", effectiveSelection: "auto", reason: "billing_access_denied" })).toMatchObject({ value: "Forbidden", errorCode: "billing_access_denied", message: expect.stringContaining("TestApp's fable-id") });
    expect(adjustmentResult(APP, { requestedModelId: "Opus55", effectiveSelection: "unchanged", reason: "turn_limit_approaching" })).toBeNull();
    expect(adjustmentResult(APP, {})).toBeNull();
    expect(adjustmentResult(APP, { effectiveSelection: "auto", reason: "something_new" })).toMatchObject({ value: "InternalError", errorCode: "something_new" });
  });

  it("contractResult: what the contract's entry means for a turn", () => {
    expect(contractResult(APP, { modelId: "Opus55", availabilityState: "available" })).toBeNull();
    expect(contractResult(APP, undefined)).toBeNull();
    expect(contractResult(APP, { modelId: "Opus55", availabilityState: "disabled_by_usage", restriction: { reason: "opus_turn_limit", limitingPeriod: "weekly", allowanceType: "turn", usedAllowance: 75, totalAllowance: 75 } }))
      .toMatchObject({ value: "OutOfCredits", errorCode: "opus_turn_limit", message: expect.stringContaining("75 of 75 turns for the week") });
    expect(contractResult(APP, { modelId: "fable-id", availabilityState: "disabled_by_usage", restriction: { reason: "credit_exhausted", limitingPeriod: "monthly", allowanceType: "credits" } }))
      .toMatchObject({ value: "Forbidden", errorCode: "credit_exhausted", message: expect.stringContaining("for the month") });
    expect(contractResult(APP, { modelId: "fable-id", availabilityState: "disabled_by_billing", restriction: { reason: "billing_access_denied", accessDenied: { reason: "not_entitled" } } }))
      .toMatchObject({ value: "Forbidden", errorCode: "billing_access_denied", message: expect.stringContaining("not_entitled") });
  });
});

describe("ChatDeleter", () => {
  beforeEach(() => { vi.useFakeTimers(); });
  afterEach(() => { vi.useRealTimers(); });
  /** A history that has every chat asked for. */
  const history = () => {
    const calls: string[][] = [];
    return { calls, deleteChats: async (ids: string[]) => { calls.push(ids); return ids; } };
  };

  it("deletes a conversation's chat once the delay passes without another turn", async () => {
    const h = history();
    const gone: string[] = [];
    const d = new ChatDeleter(h.deleteChats, 5_000, (id) => gone.push(id));
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(4_999);
    expect(h.calls).toEqual([]);
    await vi.advanceTimersByTimeAsync(1);
    expect(h.calls).toEqual([["conversation-1"]]);
    await officeAgentChatDeletionsSettled();
    expect(gone).toEqual(["conversation-1"]);
    // Nothing is left to ask for.
    await vi.advanceTimersByTimeAsync(60_000);
    expect(h.calls).toHaveLength(1);
  });

  it("puts the deletion off while turns follow each other, and deletes once after the last", async () => {
    const h = history();
    const d = new ChatDeleter(h.deleteChats, 5_000);
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(3_000);
    await d.turnStarting();
    await vi.advanceTimersByTimeAsync(10_000);
    expect(h.calls).toEqual([]);
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(5_000);
    expect(h.calls).toEqual([["conversation-1"]]);
  });

  it("a turn that starts during a deletion waits for it", async () => {
    let finish!: (ids: string[]) => void;
    const d = new ChatDeleter(() => new Promise<string[]>((r) => { finish = r; }), 1_000);
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(1_000);
    let started = false;
    void d.turnStarting().then(() => { started = true; });
    await vi.advanceTimersByTimeAsync(0);
    expect(started).toBe(false);
    finish(["conversation-1"]);
    await vi.advanceTimersByTimeAsync(0);
    expect(started).toBe(true);
  });

  it("a turn waits for a deletion no longer than its request may take, token included, nor once the turn is aborted", async () => {
    const limit = new AbortController();
    const timeout = vi.spyOn(AbortSignal, "timeout").mockReturnValue(limit.signal);
    try {
      const calls: string[][] = [];
      const d = new ChatDeleter((ids) => { calls.push(ids); return new Promise<string[]>(() => {}); }, 1_000); // the token never comes
      d.turnEnded("conversation-1");
      await vi.advanceTimersByTimeAsync(1_000);
      const stop = new AbortController();
      const aborted = d.turnStarting(stop.signal);
      stop.abort();
      await expect(aborted).rejects.toThrow(/abort/i);
      let started = false;
      void d.turnStarting().then(() => { started = true; });
      await vi.advanceTimersByTimeAsync(0);
      expect(started).toBe(false);
      limit.abort(new Error("no answer in time"));
      await vi.advanceTimersByTimeAsync(0);
      expect(started).toBe(true);
      // It counts as a request that failed: after the turn the chat is asked for again, three times in all.
      d.turnEnded("");
      await vi.advanceTimersByTimeAsync(60_000);
      expect(calls).toHaveLength(3);
      await officeAgentChatDeletionsSettled();
    } finally {
      timeout.mockRestore();
    }
  });

  it("a turn that waited for a deletion puts off the next request for a chat it didn't delete", async () => {
    const calls: string[][] = [];
    let finish!: (ids: string[]) => void;
    const d = new ChatDeleter((ids) => { calls.push(ids); return new Promise<string[]>((r) => { finish = r; }); }, 1_000);
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(1_000);
    const started = d.turnStarting();
    finish([]); // the history doesn't have the chat yet
    await started;
    await vi.advanceTimersByTimeAsync(60_000);
    expect(calls).toHaveLength(1);
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(1_000);
    expect(calls).toHaveLength(2);
    // A turn that is aborted while it waits doesn't go, and puts nothing off.
    const stop = new AbortController();
    const aborted = d.turnStarting(stop.signal);
    stop.abort();
    await expect(aborted).rejects.toThrow(/abort/i);
    finish([]);
    await vi.advanceTimersByTimeAsync(1_000);
    expect(calls).toHaveLength(3);
    finish(["conversation-1"]);
    await officeAgentChatDeletionsSettled();
  });

  it("asks for nothing while a turn goes on, also when an earlier request ends then", async () => {
    const calls: string[][] = [];
    const answers: Array<(ids: string[]) => void> = [];
    const d = new ChatDeleter((ids) => { calls.push(ids); return new Promise<string[]>((r) => { answers.push(r); }); }, 1_000);
    d.turnEnded("conversation-1");
    d.flush(); // the conversation is over; the answer to its request comes late
    await vi.advanceTimersByTimeAsync(0);
    d.turnEnded("conversation-2"); // the next one's first turn, which waits for no request
    await vi.advanceTimersByTimeAsync(1_000);
    const started = d.turnStarting();
    answers[1]!([]); // the history has neither chat yet
    await started;
    answers[0]!([]);
    await vi.advanceTimersByTimeAsync(60_000);
    expect(calls).toEqual([["conversation-1"], ["conversation-1", "conversation-2"]]);
    d.turnEnded("conversation-2");
    await vi.advanceTimersByTimeAsync(1_000);
    expect(calls).toHaveLength(3);
    answers[2]!(["conversation-1", "conversation-2"]);
    await officeAgentChatDeletionsSettled();
    expect(calls).toHaveLength(3);
  });

  it("a later turn makes its chat due for as many requests as the first one did", async () => {
    const calls: string[][] = [];
    const d = new ChatDeleter(async (ids) => { calls.push(ids); return []; }, 5_000);
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(5_000);
    expect(calls).toHaveLength(1);
    await d.turnStarting();
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(60_000);
    expect(calls).toHaveLength(3);
  });

  it("asks once more, a delay later, for a chat the history didn't have, and then no more", async () => {
    const calls: string[][] = [];
    const gone: string[] = [];
    const d = new ChatDeleter(async (ids) => { calls.push(ids); return []; }, 5_000, (id) => gone.push(id));
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(5_000);
    expect(calls).toHaveLength(1);
    expect(gone).toEqual([]);
    await vi.advanceTimersByTimeAsync(5_000);
    expect(calls).toHaveLength(2);
    expect(gone).toEqual(["conversation-1"]);
    await vi.advanceTimersByTimeAsync(60_000);
    expect(calls).toHaveLength(2);
    await officeAgentChatDeletionsSettled();
  });

  it("asks twice more after the request that flush makes, when the history doesn't have the chat yet", async () => {
    const calls: string[][] = [];
    const d = new ChatDeleter(async (ids) => { calls.push(ids); return []; }, 5_000);
    d.turnEnded("conversation-1");
    d.flush();
    await vi.advanceTimersByTimeAsync(0);
    expect(calls).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(10_000);
    expect(calls).toHaveLength(3);
    await vi.advanceTimersByTimeAsync(60_000);
    expect(calls).toHaveLength(3);
  });

  it("flush deletes what is due at once, and a failed deletion is tried again with the next", async () => {
    const calls: string[][] = [];
    let fail = true;
    const d = new ChatDeleter(async (ids) => { calls.push(ids); if (fail) throw new Error("HTTP 500"); return ids; }, 5_000);
    d.turnEnded("conversation-1");
    d.flush();
    await vi.advanceTimersByTimeAsync(0);
    expect(calls).toEqual([["conversation-1"]]);
    fail = false;
    d.turnEnded("conversation-2");
    d.flush();
    await vi.advanceTimersByTimeAsync(0);
    expect(calls[1]).toEqual(["conversation-1", "conversation-2"]);
    d.flush();
    await vi.advanceTimersByTimeAsync(60_000);
    expect(calls).toHaveLength(2);
  });

  it("asks three times in all for a chat whose deletion fails, and doesn't report it as gone", async () => {
    const calls: string[][] = [];
    const gone: string[] = [];
    const d = new ChatDeleter(async (ids) => { calls.push(ids); throw new Error("DeleteConversation answered HTTP 429"); }, 5_000, (id) => gone.push(id));
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(15_000);
    expect(calls).toHaveLength(3);
    await vi.advanceTimersByTimeAsync(600_000);
    expect(calls).toHaveLength(3);
    // A list of the chats still to delete keeps it (trackOfficeAgentChats).
    expect(gone).toEqual([]);
    await officeAgentChatDeletionsSettled();
    // A later turn in the conversation makes its chat due again, for three requests more.
    d.turnEnded("conversation-1");
    await vi.advanceTimersByTimeAsync(5_000);
    expect(calls).toHaveLength(4);
    await vi.advanceTimersByTimeAsync(600_000);
    expect(calls).toHaveLength(6);
    await officeAgentChatDeletionsSettled();
  });

  it("officeAgentChatDeletionsSettled waits for a scheduled deletion, and for the next when the history didn't have the chat yet", async () => {
    const calls: string[][] = [];
    const d = new ChatDeleter(async (ids) => { calls.push(ids); return calls.length === 1 ? [] : ids; }, 2_000);
    d.turnEnded("conversation-1");
    let settled = false;
    void officeAgentChatDeletionsSettled().then(() => { settled = true; });
    await vi.advanceTimersByTimeAsync(3_999);
    expect(calls).toHaveLength(1);
    expect(settled).toBe(false);
    await vi.advanceTimersByTimeAsync(1);
    await vi.advanceTimersByTimeAsync(0);
    expect(settled).toBe(true);
    expect(calls).toHaveLength(2);
  });
});

describe("OfficeAgentSession", () => {
  let fake: FakeAugLoop;
  let sessions: OfficeAgentSession[] = [];
  const session = (options: OfficeAgentSessionOptions = {}) => {
    const s = new OfficeAgentSession(APP, { getToken: async () => "entra-token", saveHistory: true, ...options });
    sessions.push(s);
    return s;
  };
  const agent = (turns: FakeTurn[], contract: Record<string, any> = {}) => fakeOfficeAgent(fake, turns, contract);
  /** Run one turn to its end: the deltas streamed, and the stream. */
  const turn = async (s: OfficeAgentSession, text: string, model: string, options: Parameters<OfficeAgentSession["run"]>[6] = {}, signal?: AbortSignal) => {
    const stream = await s.run(text, model, signal, false, [], undefined, options);
    const deltas: string[] = [];
    for await (const d of stream) deltas.push(d);
    return { stream, deltas };
  };
  const context = (chat: any) => chat.content.messageAnnotations[0].messageAnnotationMetadata;

  beforeEach(async () => {
    fake = await fakeAugLoop();
    process.env.M365_AUGLOOP_URL = fake.url;
    delete process.env.M365_AVOID_THROTTLING; // a turn sent again would wait for the account's real turn budget
    resetOfficeAgentContracts();
    resetOfficeAgentEfforts();
    resetMetering();
    resetPriorityAccessState();
  });
  // M365_AUGLOOP_URL stays: nothing that a test leaves running may reach the real service.
  afterEach(async () => {
    for (const s of sessions) s.close();
    sessions = [];
    await fake.close();
  });

  it("sends a turn as the app's pane does, answers the function the agent asks for with the app's answer, and streams the pieces", async () => {
    const state = agent([{ pieces: ["Hello", " there", "."] }]);
    const s = session();
    const { stream, deltas } = await turn(s, "hi", "claude-sonnet-5.5");
    expect(deltas).toEqual(["Hello", " there", "."]);
    expect(stream.fullText).toBe("Hello there.");
    expect(stream.result).toEqual({ value: "Success" });
    expect(stream.turnState).toBe("Completed");
    expect(stream.contentOrigin).toBe("TestApp/sonnet-id");
    expect(stream.conversationLost).toBe(false);
    expect(state.chats).toHaveLength(1);
    expect(state.chats[0]).toMatchObject({ conversationId: "", isNewConversation: true, clientConversationId: s.conversationId });
    expect(state.chats[0].content.query).toBe("hi");
    expect(context(state.chats[0])).toMatchObject({ app: "TestApp", selectedModel: "sonnet-id", interactionMode: "chat_only" });
    expect("reasoningEffort" in context(state.chats[0])).toBe(false);
    expect(state.functionResults).toHaveLength(1);
    expect(state.functionResults[0]).toMatchObject({
      workflowExecutionCorrelation: { callerMessageId: "caller-1", workflowExecutionId: "execution-1" },
      finalResponse: true,
      content: { items: [{ contentType: "text/plain", content: "<empty-document/>" }] },
    });
    expect(s.serverConversationId).toBe("server-conversation-1");
    expect(s.turnCount).toBe(1);
  });

  it("answers a function with what the app's entry gives for the request's arguments, in that answer's content type", async () => {
    const app: OfficeAgentApp = {
      ...APP,
      functions: { "testapp.run": (argumentsJson) => ({ contentType: "application/json", content: JSON.stringify({ ran: JSON.parse(argumentsJson).script }) }), "testapp.list": { contentType: "application/json", content: "[]" } },
    };
    const run = async (functionName: string, argumentsJson?: string) => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["ok"] }], {}, { namespace: "testapp", functionName, argumentsJson });
      const s = new OfficeAgentSession(app, { getToken: async () => "entra-token", saveHistory: true });
      sessions.push(s);
      await turn(s, "hi", "auto");
      return state.functionResults[0].content.items;
    };
    expect(await run("run", '{"script":"1 + 1"}')).toEqual([{ contentType: "application/json", content: '{"ran":"1 + 1"}' }]);
    expect(await run("list")).toEqual([{ contentType: "application/json", content: "[]" }]);
    // A function for which the app gives no result gets a text.
    expect(await run("other")).toEqual([{ contentType: "text/plain", content: "There is no document open here, so testapp.other has nothing to return." }]);
  });

  it("asks the model contract and the account's permissions once, before the first turn", async () => {
    const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    const s = session();
    await turn(s, "first", "claude-opus-5.5");
    await turn(s, "second", "claude-opus-5.5");
    expect(state.contracts).toHaveLength(1);
    expect(fake.signals(`${AGENT}OfficeAgentGetUserPermissionsSignal`)).toEqual([expect.objectContaining({ xMetadata: { agentId: "TestApp" } })]);
    const order = fake.of("SyncMessage").map((m) => m.ops[0].parentPath[1].replace(AGENT, ""));
    for (const ask of ["OfficeAgentGetModelContractSignal", "OfficeAgentGetUserPermissionsSignal"]) {
      expect(order.indexOf(ask), ask).toBeLessThan(order.indexOf("OfficeAgentSignal"));
    }
  });

  it("a later turn names the server's conversation and sends only its own message", async () => {
    const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    const s = session();
    await turn(s, "first", "claude-opus-5.5");
    const second = await turn(s, "second", "claude-opus-5.5");
    expect(state.chats[1]).toMatchObject({ conversationId: "server-conversation-1", isNewConversation: false, clientConversationId: s.conversationId });
    expect(state.chats[1].content.query).toBe("second");
    expect(second.stream.conversationLost).toBe(false);
    expect(s.turnCount).toBe(2);
  });

  it("newConversation starts one the server hasn't seen", async () => {
    const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    const s = session();
    await turn(s, "first", "auto");
    const before = s.conversationId;
    s.newConversation();
    expect(s.turnCount).toBe(0);
    expect(s.conversationId).not.toBe(before);
    await turn(s, "again", "auto");
    expect(state.chats[1]).toMatchObject({ conversationId: "", isNewConversation: true });
  });

  it("reports a conversation the server no longer has: it answers in another one", async () => {
    agent([{ pieces: ["one"] }, { pieces: ["no context"], conversationId: "server-conversation-2" }]);
    const s = session();
    await turn(s, "first", "auto");
    const { stream } = await turn(s, "second", "auto");
    expect(stream.conversationLost).toBe(true);
    expect(s.serverConversationId).toBe("server-conversation-2");
  });

  it("tells the caller of a lost conversation with the turn's first annotation, before the reply", async () => {
    const state = agent([{ pieces: ["first"] }, { conversationId: "server-conversation-2", pieces: ["Written", " without the history."] }]);
    const s = session();
    await turn(s, "first", "auto");
    const seen: string[] = [];
    const stream = await s.run("second", "auto", undefined, false, [], undefined, { onConversationLost: () => seen.push(`lost, ${state.functionResults.length} function results sent`) });
    for await (const d of stream) seen.push(d);
    expect(seen[0]).toBe("lost, 1 function results sent"); // the first turn's: the agent writes a reply once it has the turn's own result
    expect(seen.filter((e) => e.startsWith("lost"))).toHaveLength(1);
    expect(stream.conversationLost).toBe(true);
    expect(state.chats).toHaveLength(2);
    // A turn in the conversation it was sent into tells nothing.
    let told = false;
    const next = await s.run("third", "auto", undefined, false, [], undefined, { onConversationLost: () => { told = true; } });
    for await (const _ of next) { /* drain */ }
    expect(told).toBe(false);
  });

  it("tells the caller of a lost conversation once, whatever conversations the turn's annotations name", async () => {
    const state = agent([{ pieces: ["one"] }, { completed: null, conversationId: "server-conversation-2" }]);
    const s = session();
    await turn(s, "first", "auto");
    let calls = 0;
    const stream = await s.run("second", "auto", undefined, false, [], undefined, { onConversationLost: () => { calls++; } });
    await fake.until(() => state.functionResults.length === 2, "the document read");
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[1]!.requestId, conversationId: "server-conversation-3", content: { messageType: "Chat", status: "completed", messageId: "m2", text: "two" } });
    for await (const _ of stream) { /* drain */ }
    expect(calls).toBe(1);
    expect(stream.conversationLost).toBe(true);
    expect(s.serverConversationId).toBe("server-conversation-3");
  });

  it("reads nothing more of a message once one of its items has ended the turn", async () => {
    const state = agent([{ completed: null }]);
    const stream = await session().run("hi", "auto");
    await fake.until(() => state.functionResults.length === 1, "the document read");
    const { requestId } = state.chats[0]!;
    const item = (id: string, content: Record<string, unknown>) => ({ id, body: { requestId, conversationId: "server-conversation-1", content } });
    fake.push({
      H_: { T_: "AugLoop_Session_Protocol_AnnotationResultsMessage", B_: [] }, messageId: "s-two", annotationType: `${AGENT}OfficeAgentAnnotation`,
      ops: [{ items: [item("end", { messageType: "Chat", status: "completed", messageId: "m1", text: "Whole." }), item("after", { messageType: "Disengaged", status: "completed", text: "", responseStatus: "error_llm_error" })] }],
    });
    const deltas: string[] = [];
    for await (const d of stream) deltas.push(d);
    expect(deltas.join("")).toBe("Whole.");
    expect(stream.fullText).toBe("Whole.");
    expect(stream.result).toEqual({ value: "Success" });
  });

  it("reads an annotation once when the server sends it a second time, and its item again under another number", async () => {
    agent([{ pieces: ["One", " reply."], completed: null }]);
    const s = session();
    const stream = await s.run("hi", "auto");
    const deltas: string[] = [];
    const reading = (async () => { for await (const d of stream) deltas.push(d); })();
    await fake.until(() => deltas.length === 2, "the two pieces");
    // The pieces again, as a server might send what it has after the annotations are activated again.
    const pieces = fake.annotations.filter((a) => a.includes('"status":"working"') && a.includes('"messageType":"Chat"'));
    expect(pieces).toHaveLength(2);
    for (const p of pieces) fake.push(p);
    const second = JSON.parse(pieces[1]);
    const [item] = second.ops[0].items;
    second.ops[0].items = [{ ...item, body: { ...item.body, M_: { seq: 2 }, content: { ...item.body.content, text: " Whole." } } }];
    fake.push(second);
    await fake.until(() => deltas.length === 3, "the piece under another number");
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { ...item.body, content: { ...item.body.content, text: "One reply. Whole.", status: "completed" } });
    await reading;
    expect(deltas.join("")).toBe("One reply. Whole.");
    expect(stream.fullText).toBe("One reply. Whole.");
    expect(stream.result).toEqual({ value: "Success" });
  });

  it("leaves out what the server still sends of an earlier turn", async () => {
    const state = agent([{ pieces: ["one"] }, { completed: null }]);
    const s = session();
    await turn(s, "first", "auto");
    const earlier = JSON.parse(fake.annotations.at(-1)!); // the first turn's `completed`
    const stream = await s.run("second", "auto");
    await fake.until(() => state.functionResults.length === 2, "the document read");
    earlier.ops[0].items[0].id = "item-again"; // an item that wasn't read yet
    fake.push(earlier);
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[1].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "final-2", text: "two" } });
    let text = "";
    for await (const d of stream) text += d;
    expect(text).toBe("two");
  });

  it("sends the request's reasoning level, or the entry's own", async () => {
    const state = agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }]);
    const s = session();
    await turn(s, "one", "gpt-6.2-sol");
    await turn(s, "two", "gpt-6.2-sol", { reasoningEffort: "high" });
    await turn(s, "three", "claude-opus-5.5", { reasoningEffort: "max" });
    expect(state.chats.map((c) => [context(c).selectedModel, context(c).reasoningEffort])).toEqual([["sol-id", "medium"], ["sol-id", "high"], ["Opus55", "max"]]);
  });

  it("sends an entry's turns without the Chat mode when the entry says so", async () => {
    const state = agent([{ pieces: ["a"] }, { pieces: ["b"] }]);
    const s = session();
    await turn(s, "one", "unlisted");
    await turn(s, "two", "claude-opus-5.5");
    expect(state.chats.map((c) => [context(c).selectedModel, context(c).isAgentInChatMode, context(c).interactionMode, c.isAgentInChatMode])).toEqual([
      ["unlisted-id", false, undefined, false],
      ["Opus55", true, "chat_only", true],
    ]);
  });

  it("sends the chat signal with the base types of the workflow, and with web search off when the session's option says so", async () => {
    const state = agent([{ pieces: ["a"] }, { pieces: ["b"] }]);
    await turn(session({ webSearch: false }), "one", "auto");
    await turn(session(), "two", "auto");
    expect(state.chats.map((c) => context(c).webSearch)).toEqual([false, true]);
    expect(state.chats[0].H_).toEqual({ T_: CHAT_SIGNAL, B_: ["AugLoop_MicrosoftAiPlugins_PluginFunctionInputSignal", "AugLoop_Signals_Signal"] });
  });

  it("doesn't wait for the contract's answer, nor ask again while one is still to come", async () => {
    const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    const answer = fake.onSignal;
    fake.onSignal = (type, body, id) => { if (!type.endsWith("GetModelContractSignal")) answer(type, body, id); };
    const s = session();
    expect((await turn(s, "first", "claude-opus-5.5")).stream.result).toEqual({ value: "Success" });
    expect((await turn(s, "second", "claude-opus-5.5")).stream.result).toEqual({ value: "Success" });
    expect(state.chats).toHaveLength(2);
    expect(fake.signals(`${AGENT}OfficeAgentGetModelContractSignal`)).toHaveLength(1);
  });

  it("Auto asks no contract entry", async () => {
    const state = agent([{ pieces: ["ok"] }]);
    const { stream } = await turn(session(), "hi", "auto");
    expect(stream.result).toEqual({ value: "Success" });
    expect(context(state.chats[0]).selectedModel).toBe("Auto");
    expect(state.contracts).toHaveLength(0);
    expect(stream.metering).toBeNull();
  });

  it("an ID the picker hasn't got is sent as it is, with a contract entry of its own", async () => {
    const state = agent([{ pieces: ["ok"] }]);
    await turn(session(), "hi", "NotAModel123");
    expect(context(state.chats[0]).selectedModel).toBe("NotAModel123");
    expect(state.contracts[0].models.at(-1)).toMatchObject({ modelId: "NotAModel123" });
  });

  it("takes the rest of a message from its completed annotation", async () => {
    agent([{ pieces: ["The answer"], completed: " is 42.The answer is 42." }, { pieces: ["Same text."], completed: "Same text." }, { pieces: [], completed: "Only completed." }]);
    const s = session();
    const a = await turn(s, "one", "auto");
    expect(a.stream.fullText).toBe("The answer is 42.");
    expect(a.deltas.join("")).toBe("The answer is 42.");
    const b = await turn(s, "two", "auto");
    expect(b.deltas).toEqual(["Same text."]);
    const c = await turn(s, "three", "auto");
    expect(c.stream.fullText).toBe("Only completed.");
  });

  // As GPT56 and GPT6-sol were seen to answer (docs/hypotheses.md §78 F240): the pieces stop before a `[^`.
  it("takes a message that begins with `[^` once, whose completed annotation has it twice without a piece before it", async () => {
    agent([{ pieces: [], completed: "[^a-z]+\n\n[^a-z]+\n\n" }, { pieces: [], completed: "[^a-z]+" }, { pieces: [], completed: "No. No." }]);
    const s = session();
    for (const text of ["[^a-z]+", "[^a-z]+", "No. No."]) {
      const { stream, deltas } = await turn(s, "hi", "auto");
      expect(stream.fullText).toBe(text);
      expect(deltas.join("")).toBe(text);
    }
  });

  it("removes the whitespace at the end of an answer", async () => {
    agent([{ pieces: ["16826\n\n"], completed: "16826\n\n" }]);
    const { stream, deltas } = await turn(session(), "sum", "auto");
    expect(stream.fullText).toBe("16826");
    expect(deltas.join("")).toBe("16826");
  });

  it("passes on a thought entry of the ChainOfActions as reasoning, piece by piece, without the server's header", async () => {
    const actions = (version: number, responseStatus: string, data: Record<string, unknown>, id = "entry_0") =>
      JSON.stringify({ version, responseStatus, segmentId: "segment-1", rootRequestId: "r", upserts: [{ id, type: "entry", sortIndex: 0, data: JSON.stringify(data) }] });
    agent([{
      progress: [
        ["ChainOfActions", actions(1, "streaming", { entryType: "thought", headerText: "Thinking", thought: "**Checking**\n\nFirst" })],
        ["ChainOfActions", actions(2, "streaming", { entryType: "thought", headerText: "Thinking", thought: "**Checking**\n\nFirst, then second." })],
        ["ChainOfActions", actions(3, "streaming", { entryType: "search", headerText: "Searching the web", text: "not the model's" }, "entry_1")],
        ["ChainOfActions", actions(4, "streaming", { thought: "Another step." }, "entry_2")],
        ["ChainOfActions", actions(5, "streaming", { entryType: "thought", thought: "Another step." }, "entry_2")],
      ],
      pieces: ["Done."],
      late: [["ChainOfActions", actions(6, "complete", { entryType: "thought", headerText: "Thinking" })], ["ChainOfActions", "not json"]],
    }]);
    const pieces: string[] = [];
    const { stream } = await turn(session(), "think", "gpt-6.1-sol", { onReasoning: (d) => pieces.push(d) });
    expect(pieces).toEqual(["**Checking**\n\nFirst", ", then second.", "\n\nAnother step."]);
    expect(stream.reasoning).toBe("**Checking**\n\nFirst, then second.\n\nAnother step.");
    expect(stream.fullText).toBe("Done.");
  });

  it("passes on ChainOfThought annotations as reasoning: a step's pieces by its ID, a whole step once", async () => {
    agent([{
      progress: [
        ["ChainOfThought", JSON.stringify({ headerText: "Plan", text: "Read the task" }), "step-1"],
        ["ChainOfThought", JSON.stringify({ headerText: "", text: " carefully." }), "step-1"],
        ["ChainOfThought", JSON.stringify({ headerText: "Check", text: "Done checking." })],
        ["ChainOfThought", JSON.stringify({ headerText: "Check", text: "Done checking." })],
        ["ChainOfThought", "a plain line"],
      ],
      pieces: ["Answer."],
    }]);
    const { stream } = await turn(session(), "think", "auto");
    expect(stream.reasoning).toBe("**Plan**\n\nRead the task carefully.\n\n**Check**\n\nDone checking.\n\na plain line");
  });

  it("ends a turn the service's policy refuses as Disengaged, and one that failed or that the service cancelled as InternalError with the service's text", async () => {
    agent([
      { disengaged: { responseStatus: "error_rai_policy_violation" } },
      { disengaged: { responseStatus: "AgentDisengaged", text: "Something went wrong. Please try again in a moment or start a new chat." } },
      { pieces: ["Half of the"], disengaged: { status: "canceled", text: "Operation cancelled" } },
    ]);
    const s = session();
    const refused = await turn(s, "one", "auto");
    expect(refused.stream.result).toMatchObject({ value: "Disengaged", errorCode: "error_rai_policy_violation" });
    expect(refused.stream.messageType).toBe("Disengaged");
    const failed = await turn(s, "two", "auto");
    expect(failed.stream.result).toEqual({ value: "InternalError", errorCode: "AgentDisengaged", message: "Something went wrong. Please try again in a moment or start a new chat." });
    expect(failed.stream.fullText).toBe("");
    const cancelled = await turn(s, "three", "auto");
    expect(cancelled.deltas).toEqual(["Half of the"]);
    expect(cancelled.stream.result).toMatchObject({ value: "InternalError", message: "Operation cancelled" });
    expect(cancelled.stream.fullText).toBe("");
  });

  it("ends a turn that the account's throttle refuses as Throttled, and records the throttle for the turn budget", async () => {
    resetTurnBudget();
    agent([{ disengaged: { responseStatus: "error_user_throttled", beside: true, text: "Something went wrong. Please try again in a moment or start a new chat." } }]);
    const { stream } = await turn(session(), "hi", "auto");
    expect(stream.result).toMatchObject({ value: "Throttled", errorCode: "error_user_throttled" });
    expect(proxyBudgetStatus(Date.now(), { ...budgetConfig({}), dirs: [] }, false).lastThrottle).not.toBeNull();
    resetTurnBudget();
  });

  it("records the throttle also when the turn that it refuses was aborted just before", async () => {
    resetTurnBudget();
    agent([{ disengaged: { responseStatus: "error_user_throttled", beside: true } }]);
    fake.onCancel = () => {}; // the refusal goes before the server reads the cancel
    // The agent refuses the turn when told to, once it has the document.
    let refuse: (() => void) | undefined;
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      original(type, body, itemId);
      if (type !== CHAT_SIGNAL) return;
      const answer = fake.onClientResponse;
      fake.onClientResponse = (m) => { refuse = () => answer(m); };
    };
    const stop = new AbortController();
    const stream = await session().run("hi", "auto", stop.signal);
    await fake.until(() => refuse !== undefined, "the document read");
    stop.abort();
    refuse!();
    for await (const _ of stream) { /* drain */ }
    expect(proxyBudgetStatus(Date.now(), { ...budgetConfig({}), dirs: [] }, false).lastThrottle).not.toBeNull();
    resetTurnBudget();
  });

  it("doesn't stream the text of a Chat annotation that says the turn failed", async () => {
    const state = agent([{ completed: null }]);
    const stream = await session().run("hi", "auto");
    await fake.until(() => state.functionResults.length === 1, "the document read");
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "failed", messageId: "final-1", text: "Something went wrong." } });
    const deltas: string[] = [];
    for await (const d of stream) deltas.push(d);
    expect(deltas).toEqual([]);
    expect(stream.result).toMatchObject({ value: "InternalError", message: "Something went wrong." });
  });

  it("leaves out a level that a short turn failed with: the entry's turns then go with the entry's own level", async () => {
    const FAILED = { disengaged: { responseStatus: "AgentDisengaged", text: "Something went wrong. Please try again in a moment or start a new chat." } };
    const state = agent([FAILED, { pieces: ["ok"] }, { pieces: ["ok"] }, { pieces: ["ok"] }]);
    const s = session();
    const failed = await turn(s, "one", "gpt-6.1-sol", { reasoningEffort: "xhigh" });
    expect(failed.stream.result).toMatchObject({ value: "InternalError", errorCode: "AgentDisengaged" });
    expect(context(state.chats[0]).reasoningEffort).toBe("xhigh");
    // The same level again: the entry's own goes in its place.
    await turn(s, "two", "gpt-6.1-sol", { reasoningEffort: "xhigh" });
    expect(context(state.chats[1]).reasoningEffort).toBe("low");
    // Another level of that entry, and that level on another entry, go as asked.
    await turn(s, "three", "gpt-6.1-sol", { reasoningEffort: "high" });
    expect(context(state.chats[2]).reasoningEffort).toBe("high");
    await turn(s, "four", "claude-sonnet-5.5", { reasoningEffort: "xhigh" });
    expect(context(state.chats[3]).reasoningEffort).toBe("xhigh");
  });

  it("doesn't take a failed long turn as a refused level", async () => {
    const state = agent([{ disengaged: { responseStatus: "AgentDisengaged", text: "Something went wrong." } }, { pieces: ["ok"] }]);
    const s = session();
    await turn(s, "x".repeat(1_000_000), "gpt-6.1-sol", { reasoningEffort: "max" });
    await turn(s, "two", "gpt-6.1-sol", { reasoningEffort: "max" });
    expect(context(state.chats[1]).reasoningEffort).toBe("max");
  });

  it("ends a turn whose signal the workflow failed with an apology, and names the apology's reason", async () => {
    const state = agent([{ apology: { errorCode: 0 } }]);
    const { stream, deltas } = await turn(session(), "hi", "claude-sonnet-5.5");
    expect(stream.result).toMatchObject({ value: "InternalError", errorCode: "apology_LambdaExecutionUnhandledError" });
    expect(deltas).toEqual([]);
    expect(state.chats).toHaveLength(1);
  });

  it("sends a turn's signal again, once, after a NetworkError apology that came before anything of the turn", async () => {
    const state = agent([{ apology: { errorCode: 3 } }, { pieces: ["Answered the second signal."] }]);
    const s = session();
    const { stream, deltas } = await turn(s, "hi", "auto");
    expect(deltas.join("")).toBe("Answered the second signal.");
    expect(stream.result).toEqual({ value: "Success" });
    // The same session and the same conversation, as a request of its own.
    expect(fake.of("SessionInitMessage")).toHaveLength(1);
    expect(state.chats).toHaveLength(2);
    expect(state.chats[1].requestId).not.toBe(state.chats[0].requestId);
    expect(state.chats.map((c) => [c.content.query, c.conversationId, c.clientConversationId])).toEqual([["hi", "", s.conversationId], ["hi", "", s.conversationId]]);
    expect(state.cancelled).toEqual([]);
    expect(s.turnCount).toBe(1);
  });

  it("fails the turn when the signal sent again gets an apology too", async () => {
    const state = agent([{ apology: { errorCode: 3 } }, { apology: { errorCode: 3 } }]);
    const { stream } = await turn(session(), "hi", "auto");
    expect(stream.result).toMatchObject({ value: "InternalError", errorCode: "apology_NetworkError" });
    expect(state.chats).toHaveLength(2);
  });

  it("doesn't send a turn again after an apology that came once the turn had begun", async () => {
    const state = agent([{ apology: { errorCode: 3, begun: true } }]);
    const { stream } = await turn(session(), "hi", "auto");
    expect(stream.result).toMatchObject({ value: "InternalError", errorCode: "apology_NetworkError" });
    expect(state.chats).toHaveLength(1);
  });

  it("ends a turn whose workflow AugLoop throttled as Throttled", async () => {
    const state = agent([{ apology: { errorCode: 8 } }]);
    const { stream } = await turn(session(), "hi", "auto");
    expect(stream.result).toMatchObject({ value: "Throttled", errorCode: "apology_WorkflowExecutionThrottled" });
    expect(state.chats).toHaveLength(1);
  });

  it("ends a turn whose signal AugLoop refuses with an error", async () => {
    const state = agent([{ silent: true }]);
    fake.onMessage = (m) => { if (m.ops?.[0]?.parentPath?.[1] === CHAT_SIGNAL) fake.push({ H_: { T_: "AugLoop_Session_Protocol_ErrorResponse", B_: [] }, messageId: m.messageId, code: 400, error: "BadRequest" }); };
    const stream = await session().run("hi", "auto");
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/refused the chat signal: 400 BadRequest/);
    expect(state.chats).toHaveLength(1);
  });

  it("leaves a turn alone when the apology names another signal", async () => {
    const state = agent([{ pieces: ["Fine."] }]);
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      if (type === `${AGENT}OfficeAgentGetUserPermissionsSignal`) {
        fake.annotate(`${AGENT}OfficeAgentAnnotation`, {
          H_: { T_: "AugLoop_Core_Apology", B_: ["AugLoop_Core_Annotation"] },
          annotationTypeName: `${AGENT}OfficeAgentAnnotation`,
          errorCode: 3,
          consecutiveFailuresCount: 1,
          scopeItemReference: { referencedPath: ["Signal", type, itemId] },
        });
        return;
      }
      original(type, body, itemId);
    };
    const { stream } = await turn(session(), "hi", "auto");
    expect(stream.result).toEqual({ value: "Success" });
    expect(stream.fullText).toBe("Fine.");
    expect(state.chats).toHaveLength(1);
  });

  it("stops a turn the server would answer with another model, and reports the used-up allowance", async () => {
    const state = agent([{
      adjusted: { requestedModelId: "Opus55", effectiveSelection: "auto", reason: "opus_turn_limit", limitingPeriod: "daily", allowanceType: "turn", usedAllowance: 40, totalAllowance: 40 },
      pieces: ["Another model's answer."],
    }]);
    const { stream, deltas } = await turn(session(), "hi", "claude-opus-5.5");
    expect(stream.result).toMatchObject({ value: "OutOfCredits", errorCode: "opus_turn_limit" });
    expect(stream.fullText).toBe("");
    expect(deltas).toEqual([]);
    await fake.until(() => state.cancelled.length === 1, "the cancel");
  });

  it("goes on with a turn when the server only warns that an allowance is nearly used up", async () => {
    agent([{ adjusted: { requestedModelId: "Opus55", effectiveSelection: "unchanged", reason: "turn_limit_approaching" }, pieces: ["Still Opus."] }]);
    const { stream } = await turn(session(), "hi", "claude-opus-5.5");
    expect(stream.result).toEqual({ value: "Success" });
    expect(stream.fullText).toBe("Still Opus.");
  });

  it("goes on with a turn when an adjustment of the model selection names an earlier turn's request", async () => {
    const state = agent([{ pieces: ["one"] }, { completed: null }]);
    const s = session();
    await turn(s, "first", "claude-opus-5.5");
    const stream = await s.run("second", "claude-opus-5.5");
    await fake.until(() => state.functionResults.length === 2, "the second turn's document read");
    fake.annotate(`${AGENT}OfficeAgentModelSelectionAdjustedAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", requestedModelId: "Opus55", effectiveSelection: "auto", reason: "opus_turn_limit", limitingPeriod: "daily", allowanceType: "turn", usedAllowance: 40, totalAllowance: 40 });
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[1].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "m2", text: "two" } });
    for await (const _ of stream) { /* drain */ }
    expect(stream.result).toEqual({ value: "Success" });
    expect(stream.fullText).toBe("two");
    expect(state.cancelled).toEqual([]);
  });

  it("answers no function that the agent asks for in an earlier turn's request", async () => {
    const state = agent([{ pieces: ["one"] }, { completed: null }]);
    const s = session();
    await turn(s, "first", "auto");
    const stream = await s.run("second", "auto");
    await fake.until(() => state.functionResults.length === 2, "the second turn's document read");
    const ask = (requestId: string, name: string) => fake.annotate(`${AGENT}OfficeAgentInvokeFunctionAnnotation`, {
      namespace: "testapp", functionName: "read_document", argumentsJson: "{}", invokeMetadata: { conversationId: "server-conversation-1", requestId },
      workflowExecutionCorrelation: { callerMessageId: name, workflowExecutionId: name },
    });
    ask(state.chats[0].requestId, "earlier");
    ask(state.chats[1].requestId, "present");
    // The answer to the second of the two comes after the answer to the first would have.
    await fake.until(() => fake.of("ExecutionCorrelatedClientResponse").length > 2, "the answer");
    expect(fake.of("ExecutionCorrelatedClientResponse").slice(2).map((m) => m.workflowExecutionCorrelation.callerMessageId)).toEqual(["present"]);
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[1].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "m2", text: "two" } });
    for await (const _ of stream) { /* drain */ }
    expect(stream.fullText).toBe("two");
  });

  it("answers an OfficeAgentSetClpAnnotation, which names no request, with success, and goes on with the turn", async () => {
    const state = agent([{ completed: null }]);
    const stream = await session().run("hi", "auto");
    await fake.until(() => state.functionResults.length === 1, "the document read");
    const correlation = { callerMessageId: "caller-clp", workflowExecutionId: "execution-clp" };
    fake.annotate(`${AGENT}OfficeAgentSetClpAnnotation`, { workflowExecutionCorrelation: correlation });
    await fake.until(() => fake.of("ExecutionCorrelatedClientResponse").length === 2, "the answer");
    expect(fake.of("ExecutionCorrelatedClientResponse")[1]).toMatchObject({ workflowExecutionCorrelation: correlation, finalResponse: true, content: { success: true } });
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "m1", text: "Done." } });
    for await (const _ of stream) { /* drain */ }
    expect(stream.fullText).toBe("Done.");
    expect(stream.result).toEqual({ value: "Success" });
  });

  it("ends a turn whose agent asks for an approval as InternalError, cancels its signal and keeps nothing of its text", async () => {
    const state = agent([{ pieces: ["I will"], completed: null }]);
    const stream = await session().run("hi", "auto");
    await fake.until(() => state.functionResults.length === 1, "the document read");
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "RequireHumanInTheLoop", status: "working", text: "" } });
    for await (const _ of stream) { /* drain */ }
    expect(stream.result).toMatchObject({ value: "InternalError", errorCode: "RequireHumanInTheLoop" });
    expect(stream.fullText).toBe("");
    await fake.until(() => state.cancelled.length === 1, "the cancel");
    // AugLoop's cancel operation, which names the signal's type and its item.
    const ops = fake.of("SyncMessage").flatMap((m) => m.ops);
    const signal = ops.find((op: any) => op.parentPath[1] === CHAT_SIGNAL && op.H_.T_ === "AugLoop_Signals_SignalOperation");
    const cancels = ops.filter((op: any) => op.H_.T_ === "AugLoop_Core_CancelSignalTriggeredWorkflowExecutionOperation");
    expect(cancels.map((op: any) => [op.parentPath, op.items])).toEqual([[["Signal", CHAT_SIGNAL], [{ id: signal.items[0].id }]]]);
  });

  it("sends no turn on a model the contract has marked used up or not paid for", async () => {
    const state = agent([{ pieces: ["Another model's turn, which asks the contract."] }], { Opus55: USED_UP, "fable-id": UNPAID });
    const s = session();
    const refused = () => ["claude-opus-5.5", "claude-fable-5.2", "claude-sonnet-5.5", "auto", "NotAModel123"].filter((m) => officeAgentRefuses(APP, m));
    expect(refused()).toEqual([]); // the contract hasn't been asked
    await turn(s, "hi", "claude-sonnet-5.5");
    expect(refused()).toEqual(["claude-opus-5.5", "claude-fable-5.2"]);
    const usedUp = await turn(s, "hi", "claude-opus-5.5");
    expect(usedUp.stream.result).toMatchObject({ value: "OutOfCredits", errorCode: "opus_turn_limit" });
    const unpaid = await turn(s, "hi", "claude-fable-5.2");
    expect(unpaid.stream.result).toMatchObject({ value: "Forbidden", errorCode: "billing_access_denied" });
    expect(state.chats).toHaveLength(1);
    expect(s.turnCount).toBe(1);
  });

  it("doesn't use what an earlier day's contract said of a model, also one outside the picker", async () => {
    const contract: Record<string, any> = { Opus48: USED_UP, Opus55: USED_UP };
    const state = agent([{ pieces: ["asks"] }, { pieces: ["picker"] }, { pieces: ["outside"] }, { pieces: ["again"] }], contract);
    const s = session();
    // The first turn on each asks. The one outside the picker goes, and what the contract says of it is known after.
    expect((await turn(s, "hi", "Opus48")).stream.result).toEqual({ value: "Success" });
    expect((await turn(s, "hi", "Opus48")).stream.result).toMatchObject({ value: "OutOfCredits" });
    expect((await turn(s, "hi", "claude-opus-5.5")).stream.result).toMatchObject({ value: "OutOfCredits" });
    expect(state.chats).toHaveLength(1);
    // The next UTC day: the daily allowances have started again.
    delete contract.Opus48;
    delete contract.Opus55;
    const now = Date.now;
    const later = vi.spyOn(Date, "now").mockImplementation(() => now() + 24 * 3_600_000);
    try {
      // A turn on a picker model asks first. Its answer has no entry for the ID outside the picker,
      // whose entry of the day before must not pass as today's.
      expect((await turn(s, "hi", "claude-sonnet-5.5")).stream.result).toEqual({ value: "Success" });
      expect((await turn(s, "hi", "Opus48")).stream.result).toEqual({ value: "Success" });
      expect((await turn(s, "hi", "claude-opus-5.5")).stream.result).toEqual({ value: "Success" });
    } finally {
      later.mockRestore();
    }
    expect(state.chats.map((c) => context(c).selectedModel)).toEqual(["Opus48", "sonnet-id", "Opus48", "Opus55"]);
  });

  it("doesn't use an answer of the contract that was asked for on an earlier day and came on this one", async () => {
    vi.useFakeTimers({ toFake: ["Date"], now: Date.parse("2026-12-23T23:59:59Z") });
    try {
      const state = agent([{ pieces: ["asks"] }, { pieces: ["goes"] }], { Opus55: USED_UP });
      const answers = fake.onSignal;
      fake.onSignal = (type, body, itemId) => {
        if (type.endsWith("GetModelContractSignal")) vi.setSystemTime(Date.parse("2026-12-24T00:00:01Z"));
        answers(type, body, itemId);
      };
      const s = session();
      await turn(s, "hi", "claude-sonnet-5.5");
      expect((await turn(s, "hi", "claude-opus-5.5")).stream.result).toEqual({ value: "Success" });
      expect(state.chats).toHaveLength(2);
    } finally {
      vi.useRealTimers();
    }
  });

  // The refusal names no message. One rule, the same on every workflow, says when it is taken for the refusal of a turn's
  // signal. These tests run it on the OfficeAgent workflow, and powerpoint-agent.test.ts on PowerPoint's workflow.
  describe("the session's refusal of a message as too large", () => {
    const LONG = "x".repeat(1_000_000);
    const refuse = (more: Record<string, unknown> = {}) => fake.push({ error: "413 payload too large", code: 413, H_: { T_: "AugLoop_Session_Protocol_ErrorResponse", B_: ["AugLoop_Session_Protocol_Response"] }, ...more });
    const read = async (stream: AsyncIterable<string>) => {
      let text = "";
      for await (const d of stream) text += d;
      return text;
    };
    /** The agent's answer to the first turn, as one whole message. */
    const answer = (chat: any) => fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: chat.requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "final-1", text: "answered" } });

    it("ends a long turn that has had no answer at once, and the turn isn't sent again", async () => {
      const state = agent([{ silent: true }]);
      const stream = await session({ firstAnswerMs: 2_000 }).run(LONG, "auto");
      await fake.until(() => state.chats.length === 1, "the chat signal");
      refuse();
      await read(stream);
      expect(stream.result).toMatchObject({ value: "InternalError", errorCode: "message_too_large" });
      expect([state.chats.length, fake.of("SessionInitMessage").length]).toEqual([1, 1]);
    });

    it("ends a long turn that its caller had stopped, and the session's next turn goes at once: the agent has nothing of the turn to stop", async () => {
      const state = agent([{ silent: true }, { pieces: ["next"] }]);
      const s = session();
      const stop = new AbortController();
      const stream = await s.run(LONG, "auto", stop.signal);
      await fake.until(() => state.chats.length === 1, "the chat signal");
      stop.abort();
      const refused = Date.now();
      refuse();
      await read(stream);
      expect(stream.result).toBeNull();
      expect((await turn(s, "hi", "auto")).stream.fullText).toBe("next");
      expect(Date.now() - refused).toBeLessThan(2_500); // without the 3 s that the agent of a stopped turn has to say that the conversation is ready
      expect(state.cancelled).toEqual([]);
    });

    it("doesn't end a long turn that the agent has begun to answer", async () => {
      const state = agent([{ readsDocument: false, completed: null }]);
      const s = session();
      const stream = await s.run(LONG, "auto");
      await fake.until(() => s.serverConversationId !== "", "the turn's first annotation");
      refuse();
      answer(state.chats[0]);
      expect(await read(stream)).toBe("answered");
      expect(stream.result).toEqual({ value: "Success" });
    });

    it("doesn't end a long turn when it names another message, and neither does another error that names no message", async () => {
      const state = agent([{ silent: true }]);
      const stream = await session().run(LONG, "auto");
      await fake.until(() => state.chats.length === 1, "the chat signal");
      refuse({ messageId: "c9999" });
      refuse({ code: 500, error: "InternalError" });
      answer(state.chats[0]);
      expect(await read(stream)).toBe("answered");
      expect(stream.result).toEqual({ value: "Success" });
      expect(state.chats).toHaveLength(1);
    });
  });

  describe("a model's allowance", () => {
    const metered = (app = METERED) => {
      const s = new OfficeAgentSession(app, { getToken: async () => "entra-token", saveHistory: true });
      sessions.push(s);
      return s;
    };
    /** The app with a second entry in the picker that has keys in the map. */
    const WITH_SONNET: OfficeAgentApp = { ...METERED, models: METERED.models.map((m) => (m.base === "claude-sonnet-5.5" ? { ...m, budget: "word-sonnet-5.5" as const } : m)) };
    /** The app with one more entry, billed by credits, that has keys in the map. */
    const WITH_ASTRA: OfficeAgentApp = { ...METERED, models: [...METERED.models, { base: "gpt-6.2-astra", selectedModel: "astra-id", budget: "word-gpt-6.2-astra", label: "GPT-6.2 Astra", family: "GPT", credits: true, listed: true }] };
    /** Move the clock on. It starts at 10:00 UTC, so that the minutes a test adds stay in one UTC day. */
    const later = (minutes: number) => vi.setSystemTime(Date.now() + minutes * 60_000);
    beforeEach(() => { vi.useFakeTimers({ toFake: ["Date"], now: Date.parse("2026-12-23T10:00:00Z") }); });
    afterEach(() => { vi.useRealTimers(); });

    const OPUS55 = (daily: number, weekly: number) => ({ ClaudeOpus55QueryDailyWord: daily, ClaudeOpus55QueryWeeklyWord: weekly });
    const OPUS = (daily: number, weekly: number) => ({ ClaudeOpusQueryDailyWord: daily, ClaudeOpusQueryWeeklyWord: weekly });

    it("has each answered turn counted on it, and the stream reports what is known to be left after the turn", async () => {
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }, { pieces: ["partial"], completed: null, disengaged: { responseStatus: "error_llm_error" } }, { pieces: ["d"] }]);
      // No contract answer yet: counts come from Chathub's map and the turns answered since.
      const answers = fake.onSignal;
      fake.onSignal = (type, body, itemId) => { if (!type.endsWith("GetModelContractSignal")) answers(type, body, itemId); };
      const s = metered();
      // Before a map has come nothing is known, and the turn goes all the same.
      expect((await turn(s, "one", "claude-opus-5.5")).stream.metering).toBeNull();
      later(1);
      noteMetering({ ClaudeOpusQueryDaily: 40, ...OPUS55(38, 44), ...OPUS(40, 44) });
      expect((await turn(s, "two", "claude-opus-5.5")).stream.metering).toEqual({ ...OPUS55(37, 43), ...OPUS(40, 44) });
      expect((await turn(s, "three", "Opus48")).stream.metering).toEqual({ ...OPUS55(37, 43), ...OPUS(39, 43) });
      // A turn that failed takes no unit, and a model without an allowance reports none.
      expect((await turn(s, "four", "claude-opus-5.5")).stream.result).toMatchObject({ value: "InternalError" });
      expect((await turn(s, "five", "auto")).stream.metering).toBeNull();
      expect(allowancesLeft("word")).toEqual({ ...OPUS55(37, 43), ...OPUS(39, 43) });
    });

    it("has the counts of the contract: its own period's, and the other one moved with it", async () => {
      agent([{ pieces: ["a"] }], { Opus55: used(5), Opus48: used(47, 75, "weekly"), "astra-id": { usageDetails: { limitingPeriod: "weekly", allowanceType: "credits", usedAllowance: 1, totalAllowance: 9 } } });
      noteMetering({ ...OPUS55(38, 44), ...OPUS(40, 30) });
      later(1);
      // A turn on a model outside the picker: its ask has the picker's entries and its own. The turn's unit is subtracted
      // after it. A count of credits isn't one of turns.
      expect((await turn(metered(WITH_ASTRA), "hi", "Opus48")).stream.metering).toEqual({ ...OPUS55(35, 41), ...OPUS(37, 27) });
    });

    it("has a count of the contract as of the time it was asked for", async () => {
      agent([{ pieces: ["a"] }], { Opus55: used(2), "fable-id": UNPAID });
      const answers = fake.onSignal;
      let answer = () => {};
      fake.onSignal = (type, body, itemId) => {
        if (type.endsWith("GetModelContractSignal")) answer = () => answers(type, body, itemId);
        else answers(type, body, itemId);
      };
      noteMetering({ ...OPUS55(38, 44), ...OPUS(0, 30) });
      // The turn has the contract asked, and ends before the answer comes, which doesn't have it.
      await turn(metered(), "hi", "claude-opus-5.5");
      later(0.1);
      answer();
      await fake.until(() => officeAgentUsedUp(METERED, "claude-opus-5") !== null, "the contract's answer");
      expect(allowancesLeft("word")).toMatchObject(OPUS55(37, 43));
    });

    it("is used up when the counts have no turn left, whichever name the model is given by, unless the contract lets the account pay with credits", async () => {
      const contract: Record<string, any> = { "fable-id": UNPAID, Opus55: used(39) };
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }], contract);
      const s = metered();
      noteMetering(OPUS55(1, 30));
      await turn(s, "hi", "claude-sonnet-5.5");
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
      await turn(s, "hi", "claude-opus-5.5");
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toMatchObject({ window: "day" });
      expect(officeAgentUsedUp(METERED, "Opus55")).toMatchObject({ window: "day" });
      expect(officeAgentUsedUp(METERED, "claude-opus-5")).toBeNull();
      expect(officeAgentUsedUp(METERED, "auto")).toBeNull();
      // The server's refusal is enough where the counts say nothing.
      noteOfficeAgentUsedUp(METERED, "claude-opus-5", { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "used up" });
      expect(officeAgentUsedUp(METERED, "claude-opus-5")).toMatchObject({ window: "day" });
      // For an account that pays with credits a used-up allowance refuses nothing, also after the server has refused a turn.
      noteOfficeAgentUsedUp(METERED, "claude-opus-5.5", { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "used up" });
      contract.Opus55 = used(40);
      delete contract["fable-id"]; // available
      later(6);
      await turn(s, "hi", "claude-sonnet-5.5");
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
    });

    it("is used up by the contract's count and the turns since, where no map has the allowance and one count is all that is known", async () => {
      // Excel's allowances: the contract has the count of one period, and no turn is sent to read a map (§82 F250).
      const ONE_COUNT: OfficeAgentApp = { ...METERED, backend: "excel", models: METERED.models.map((m) => (m.base === "claude-opus-5.5" ? { ...m, budget: "excel-opus-5.5" as const } : m.budget ? { ...m, budget: "excel-opus" as const } : m)), otherBudgets: {} };
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }], { "fable-id": UNPAID, Opus55: used(38) });
      const s = metered(ONE_COUNT);
      const first = await turn(s, "hi", "claude-opus-5.5");
      expect(first.stream.metering).toEqual({ ClaudeOpus55QueryDailyExcel: 1 });
      expect(officeAgentUsedUp(ONE_COUNT, "claude-opus-5.5")).toBeNull();
      await turn(s, "hi", "claude-opus-5.5");
      expect(allowancesLeft("excel")).toEqual({ ClaudeOpus55QueryDailyExcel: 0 });
      expect(officeAgentUsedUp(ONE_COUNT, "claude-opus-5.5")).toMatchObject({ window: "day", message: expect.stringContaining("the model contract's count of Excel Opus 5.5") });
      expect(officeAgentUsedUp(ONE_COUNT, "Opus55")).toMatchObject({ window: "day" });
      expect(officeAgentUsedUp(ONE_COUNT, "claude-opus-5")).toBeNull();
      expect(officeAgentUsedUp(ONE_COUNT, "auto")).toBeNull();
    });

    it("goes by what the contract last said of credits, also on a later day", async () => {
      agent([{ pieces: ["a"] }], { "fable-id": UNPAID, Opus55: used(2) });
      await turn(metered(), "hi", "claude-opus-5.5");
      later(24 * 60);
      noteMetering(OPUS55(0, 30));
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toMatchObject({ window: "day" });
    });

    it("counts no turn, reports none and sends no reading turn when the contract gives no picker entry an allowance", async () => {
      agent([{ pieces: ["a"] }, { pieces: ["b"] }], { "fable-id": UNPAID });
      const s = metered();
      noteMetering(OPUS55(1, 30));
      const first = await turn(s, "one", "claude-opus-5.5");
      expect(first.stream.metering).toBeNull();
      expect(allowancesLeft("word")).toEqual(OPUS55(1, 30));
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
      const second = await turn(s, "two", "claude-opus-5.5");
      expect(second.stream.metering).toBeNull();
      expect(allowancesLeft("word")).toEqual(OPUS55(1, 30));
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
      const read = vi.fn(async () => OPUS55(1, 30));
      later(31);
      refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
      for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r));
      expect(read).not.toHaveBeenCalled();
      // A refusal from the server itself still stops later turns.
      noteOfficeAgentUsedUp(METERED, "claude-opus-5.5", { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "used up" });
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toMatchObject({ window: "day" });
    });

    it("is never used up by the map's counts when the contract gives no picker entry an allowance, also when one billed by credits has keys in the map", async () => {
      const usedUpCredits = { availabilityState: "disabled_by_usage", restriction: { reason: "credit_exhausted", limitingPeriod: "monthly", allowanceType: "credits" } };
      for (const astra of [UNPAID, usedUpCredits]) {
        resetOfficeAgentContracts();
        resetMetering();
        agent([{ pieces: ["a"] }], { "fable-id": UNPAID, "astra-id": astra });
        noteMetering(OPUS55(0, 30));
        expect((await turn(metered(WITH_ASTRA), "hi", "claude-opus-5.5")).stream.metering).toBeNull();
        expect(officeAgentUsedUp(WITH_ASTRA, "claude-opus-5.5")).toBeNull();
      }
    });

    it("goes by the map for a model without a count in the contract, when the contract counts another of the picker's", async () => {
      agent([{ pieces: ["a"] }], { "sonnet-id": used(2, 80), "fable-id": UNPAID });
      noteMetering(OPUS55(1, 30));
      expect((await turn(metered(WITH_SONNET), "hi", "claude-opus-5.5")).stream.metering).toMatchObject(OPUS55(0, 29));
      expect(officeAgentUsedUp(WITH_SONNET, "claude-opus-5.5")).toMatchObject({ window: "day" });
    });

    it("takes another of the picker's without a count for one without an allowance, also when it isn't available, but not when it is used up", async () => {
      for (const [state, without] of [["disabled_by_billing", true], ["disabled_by_usage", false]] as const) {
        resetOfficeAgentContracts();
        resetMetering();
        agent([{ pieces: ["a"] }], { "sonnet-id": { availabilityState: state }, "fable-id": UNPAID });
        noteMetering(OPUS55(0, 30));
        await turn(metered(WITH_SONNET), "hi", "claude-opus-5.5");
        expect(officeAgentUsedUp(WITH_SONNET, "claude-opus-5.5") === null, state).toBe(without);
      }
    });

    it("sends no reading turn when the contract last gave no entry an allowance, also with a process's first request and on a later day, and none while it has never answered", async () => {
      const contract: Record<string, any> = { "fable-id": UNPAID };
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }], contract);
      const read = vi.fn(async () => OPUS55(40, 75));
      const settled = async () => { for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r)); };
      // The order for a request: the refresh comes before the turn, whose session asks the contract.
      refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
      await settled();
      expect(read).not.toHaveBeenCalled();
      expect((await turn(metered(), "one", "claude-opus-5.5")).stream.metering).toBeNull();
      refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
      await settled();
      expect(read).not.toHaveBeenCalled();
      // The next day's ask fails: no turn goes after a failed ask, whatever the answer of the day before said.
      later(24 * 60);
      const answers = fake.onSignal;
      fake.onSignal = (type, body, itemId) => {
        if (type.endsWith("GetModelContractSignal")) fake.annotate(`${AGENT}OfficeAgentGetModelContractAnnotation`, { requestId: body.requestId, success: false });
        else answers(type, body, itemId);
      };
      refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
      await settled();
      expect(read).not.toHaveBeenCalled();
      expect((await turn(metered(), "two", "claude-opus-5.5")).stream.metering).toBeNull();
      await settled();
      expect(read).not.toHaveBeenCalled();
      // In a process that the contract has never answered, nothing says that it has no count of the model: no turn goes
      // for a map, and a request that comes a minute or more after the failed ask has the contract asked again.
      resetOfficeAgentContracts();
      refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
      await turn(metered(), "three", "claude-opus-5.5");
      await fake.until(() => fake.signals(`${AGENT}OfficeAgentGetModelContractSignal`).length >= 3, "the ask that fails");
      await settled();
      refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
      await settled();
      expect(read).not.toHaveBeenCalled();
    });

    it("sends no reading turn for a model that the contract counts: on a process's first request, after turns of its own, and on the next day", async () => {
      const contract: Record<string, any> = { Opus55: used(2), "fable-id": UNPAID };
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }], contract);
      const s = metered();
      const read = vi.fn(async () => OPUS55(38, 44));
      const request = async (text: string) => {
        refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
        const { stream } = await turn(s, text, "claude-opus-5.5");
        await fake.until(() => allowancesLeft("word") !== null, "the contract's answer");
        for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r));
        return stream;
      };
      await request("one");
      // The contract's count is all that is known: that of the day, and nothing of the week.
      expect(allowancesLeft("word")).toEqual({ ClaudeOpus55QueryDailyWord: 37 });
      later(31);
      contract.Opus55 = used(3);
      expect((await request("two")).metering).toEqual({ ClaudeOpus55QueryDailyWord: 36 });
      later(24 * 60);
      contract.Opus55 = used(0);
      expect((await request("three")).metering).toEqual({ ClaudeOpus55QueryDailyWord: 39 });
      expect(read).not.toHaveBeenCalled();
    });

    it("is used up by the contract's count and the proxy's turns since, without a map", async () => {
      agent([{ pieces: ["a"] }, { pieces: ["b"] }], { Opus55: used(74, 75, "weekly"), "fable-id": UNPAID });
      const s = metered();
      const first = await turn(s, "hi", "claude-sonnet-5.5"); // its session's ask has the picker's entries
      expect(first.stream.metering).toBeNull();
      await fake.until(() => allowancesLeft("word") !== null, "the contract's answer");
      expect(allowancesLeft("word")).toEqual({ ClaudeOpus55QueryWeeklyWord: 1 });
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toBeNull();
      await turn(s, "hi", "claude-opus-5.5");
      expect(allowancesLeft("word")).toEqual({ ClaudeOpus55QueryWeeklyWord: 0 });
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toMatchObject({ window: "week", message: expect.stringContaining("the model contract's count of Word Opus 5.5") });
      expect(officeAgentUsedUp(METERED, "claude-opus-5")).toBeNull();
    });

    it("reads every allowance from the contract without a turn: the picker's entries, then a model of each allowance outside the picker", async () => {
      const state = agent([], { Opus55: used(16), Opus5: used(43, 75, "weekly"), sonnet55: used(17, 80), "fable-id": UNPAID, "sol-id": { availabilityState: "disabled_by_usage", restriction: { reason: "sol_turn_limit", limitingPeriod: "daily", allowanceType: "turn", usedAllowance: 40, totalAllowance: 40 } } });
      const entries = await readOfficeAgentContract(METERED, { getToken: async () => "entra-token" });
      // Three asks on one connection, which is closed after them: the picker's entries, `Opus5` for the allowance
      // that it shares with `Opus48`, and the ID outside the table that counts on a third.
      expect(state.contracts.map((c) => c.models.map((e: any) => e.modelId).filter((id: string) => !METERED.models.some((m) => m.listed && m.selectedModel === id)))).toEqual([[], ["Opus5"], ["sonnet55"]]);
      await fake.until(() => fake.openSockets() === 0, "the connection's close");
      expect(fake.of("SessionInitMessage")).toHaveLength(1);
      expect(state.chats).toHaveLength(0);
      expect(entries.map((e) => e.modelId)).toEqual(["sonnet-id", "Opus55", "fable-id", "sol-id", "old-sol-id", "Opus5", "sonnet55"]);
      expect(entries.find((e) => e.modelId === "Opus55")).toEqual({ modelId: "Opus55", base: "claude-opus-5.5", state: "available", credits: false, budget: "word-opus-5.5", count: { period: "daily", unit: "turns", used: 16, total: 40, left: 24 } });
      expect(entries.find((e) => e.modelId === "Opus5")).toEqual({ modelId: "Opus5", base: "claude-opus-5", state: "available", credits: false, budget: "word-opus", count: { period: "weekly", unit: "turns", used: 43, total: 75, left: 32 } });
      expect(entries.find((e) => e.modelId === "sonnet55")).toEqual({ modelId: "sonnet55", state: "available", credits: false, budget: "word-sonnet-5.5", count: { period: "daily", unit: "turns", used: 17, total: 80, left: 63 } });
      expect(entries.find((e) => e.modelId === "fable-id")).toEqual({ modelId: "fable-id", base: "claude-fable-5.2", state: "disabled_by_billing", reason: "billing_access_denied: not_entitled", credits: false });
      expect(entries.find((e) => e.modelId === "sol-id")).toMatchObject({ state: "disabled_by_usage", reason: "sol_turn_limit", count: { period: "daily", used: 40, total: 40, left: 0 } });
      expect(entries.find((e) => e.modelId === "sonnet-id")).toEqual({ modelId: "sonnet-id", base: "claude-sonnet-5.5", state: "available", credits: false });
      // The counts are kept as a turn's ask keeps them.
      expect(allowancesLeft("word")).toEqual({ ClaudeOpus55QueryDailyWord: 24, ClaudeOpusQueryWeeklyWord: 32, ClaudeSonnet55DailyWord: 63 });
    });

    it("rejects when the server answers an ask with `success: false`, and closes its connection", async () => {
      agent([]);
      const answers = fake.onSignal;
      fake.onSignal = (type, body, itemId) => {
        if (type.endsWith("GetModelContractSignal")) fake.annotate(`${AGENT}OfficeAgentGetModelContractAnnotation`, { requestId: body.requestId, success: false });
        else answers(type, body, itemId);
      };
      await expect(readOfficeAgentContract(METERED, { getToken: async () => "entra-token" })).rejects.toThrow("success: false");
      await fake.until(() => fake.openSockets() === 0, "the connection's close");
    });

    it("keeps what a later ask said of a model when an earlier ask's answer comes after it", async () => {
      const contract: Record<string, any> = { Opus55: used(2), "fable-id": UNPAID };
      agent([{ pieces: ["a"] }, { pieces: ["b"] }], contract);
      const answers = fake.onSignal;
      let held: Parameters<typeof answers> | null = null;
      fake.onSignal = (type, body, itemId) => {
        if (type.endsWith("GetModelContractSignal") && !held) held = [type, body, itemId];
        else answers(type, body, itemId);
      };
      // The first turn's ask names the picker's entries, and gets no answer for now.
      const s = metered();
      await turn(s, "one", "claude-opus-5.5");
      later(1);
      // The second one's ask, for an ID outside the picker, is answered at once: the allowance is used up by then.
      contract.Opus55 = USED_UP;
      await turn(s, "two", "Opus48");
      await fake.until(() => officeAgentRefuses(METERED, "claude-opus-5.5"), "the second ask's answer");
      // The first ask's answer comes now, as the contract was when it was asked.
      contract.Opus55 = used(2);
      answers(...held!);
      await new Promise((r) => setTimeout(r, 50));
      expect(officeAgentRefuses(METERED, "claude-opus-5.5")).toBe(true);
      expect(allowancesLeft("word")).toMatchObject({ ClaudeOpus55QueryDailyWord: 0 });
    });

    it("sends no reading turn for a model that the contract refuses", async () => {
      agent([{ pieces: ["a"] }], { Opus55: used(2), "fable-id": UNPAID, "astra-id": UNPAID });
      const read = vi.fn(async () => OPUS55(38, 44));
      await turn(metered(WITH_ASTRA), "hi", "claude-opus-5.5");
      await fake.until(() => allowancesLeft("word") !== null, "the contract's answer");
      refreshOfficeAgentAllowance(WITH_ASTRA, "gpt-6.2-astra", { read, spare: () => true });
      for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r));
      expect(read).not.toHaveBeenCalled();
    });

    it("sends no reading turn when an answer without allowances was asked for before 00:00 UTC and comes after it", async () => {
      vi.useFakeTimers({ toFake: ["Date"], now: Date.parse("2026-12-23T23:59:59Z") });
      try {
        agent([{ pieces: ["a"] }], { "fable-id": UNPAID });
        const answers = fake.onSignal;
        fake.onSignal = (type, body, itemId) => {
          if (type.endsWith("GetModelContractSignal")) vi.setSystemTime(Date.parse("2026-12-24T00:00:01Z"));
          answers(type, body, itemId);
        };
        const read = vi.fn(async () => OPUS55(40, 75));
        refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { read, spare: () => true });
        await turn(metered(), "one", "claude-opus-5.5");
        for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r));
        expect(read).not.toHaveBeenCalled();
      } finally {
        vi.useRealTimers();
      }
    });

    it("has the contract asked without a turn while it is used up, every 5 minutes at most, until the model has turns again", async () => {
      const contract: Record<string, any> = { "fable-id": UNPAID, Opus55: USED_UP };
      const state = agent([{ pieces: ["a"] }], contract);
      noteMetering(OPUS55(3, 30));
      await turn(metered(), "hi", "claude-sonnet-5.5");
      expect(allowancesLeft("word")).toEqual(OPUS55(0, 27)); // used elsewhere
      const sockets = fake.openSockets();
      /** Refresh as for a request, and return how often the contract has been asked once `answered` holds and the ask's own connection is closed. */
      const refresh = async (answered = () => true) => {
        refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { spare: () => false, getToken: async () => "entra-token" });
        await new Promise((r) => setTimeout(r, 20));
        await fake.until(() => answered() && fake.openSockets() === sockets, "the contract's answer");
        return state.contracts.length;
      };
      expect(await refresh()).toBe(1); // the turn's session asked just now
      later(4);
      expect(await refresh()).toBe(1);
      later(2);
      expect(await refresh(() => state.contracts.length === 2)).toBe(2);
      expect(officeAgentUsedUp(METERED, "claude-opus-5.5")).toMatchObject({ window: "day" });
      // The server's refusal of a turn is remembered until the reset, unless the contract has turns left before.
      noteOfficeAgentUsedUp(METERED, "claude-opus-5.5", { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "used up" });
      contract.Opus55 = used(38);
      later(6);
      expect(await refresh(() => officeAgentUsedUp(METERED, "claude-opus-5.5") === null)).toBe(3);
      expect(allowancesLeft("word")).toEqual(OPUS55(2, 29));
      later(6);
      expect(await refresh()).toBe(3); // a turn's session asks from here on
      expect(state.chats).toHaveLength(1);
    });

    it("leaves a minute after an ask of the contract that failed", async () => {
      noteOfficeAgentUsedUp(METERED, "claude-opus-5.5", { window: "day", resetsAt: new Date(Date.now() + 3_600_000), message: "used up" });
      const getToken = vi.fn(async (): Promise<string> => { throw new Error("offline"); });
      const refresh = async () => {
        refreshOfficeAgentAllowance(METERED, "claude-opus-5.5", { spare: () => false, getToken });
        await new Promise((r) => setTimeout(r, 20));
        return getToken.mock.calls.length;
      };
      expect(await refresh()).toBe(1);
      later(0.9);
      expect(await refresh()).toBe(1);
      later(0.1);
      expect(await refresh()).toBe(2);
    });

    it("has the contract asked again a minute after an ask that the server refused, or answered with success: false", async () => {
      agent([]);
      const answers = fake.onSignal;
      const CONTRACT_SIGNAL = `${AGENT}OfficeAgentGetModelContractSignal`;
      const failures = [
        () => fake.push({ H_: { T_: "AugLoop_Session_Protocol_ErrorResponse", B_: [] }, messageId: fake.received.at(-1)!.messageId, code: 500, error: "InternalError" }),
        (body: Record<string, any>) => fake.annotate(`${AGENT}OfficeAgentGetModelContractAnnotation`, { requestId: body.requestId, success: false }),
      ];
      fake.onSignal = (type, body, itemId) => {
        if (type === CONTRACT_SIGNAL && failures.length) failures.shift()!(body);
        else answers(type, body, itemId);
      };
      const s = metered();
      const asks = async () => {
        await turn(s, "hi", "claude-opus-5.5");
        return fake.signals(CONTRACT_SIGNAL).length;
      };
      expect(await asks()).toBe(1);
      later(0.9);
      expect(await asks()).toBe(1);
      later(0.1);
      expect(await asks()).toBe(2);
      later(0.9);
      expect(await asks()).toBe(2);
      later(0.1);
      expect(await asks()).toBe(3);
    });

    it("has its counts read with a turn only for a model that the contract serves without a count, when no map gives them", async () => {
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }], { Opus55: used(2) });
      const s = metered();
      const map = { ...OPUS55(38, 44), ...OPUS(40, 44) };
      const read = vi.fn(async () => { noteMetering(map); return map; });
      const refresh = async (model: string) => {
        refreshOfficeAgentAllowance(METERED, model, { read, spare: () => true });
        for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r));
        return read.mock.calls.length;
      };
      // A model without an allowance has nothing to read. The day's first request for one with an allowance that the
      // contract doesn't count has the map read, once the contract, which the request's turn asks, has answered.
      expect(await refresh("auto")).toBe(0);
      expect(await refresh("claude-opus-5.5")).toBe(0);
      expect(await refresh("claude-opus-4.8")).toBe(0);
      await turn(s, "one", "Opus48"); // the contract has no count for this one
      await fake.until(() => read.mock.calls.length > 0, "the reading turn");
      expect(await refresh("claude-opus-5.5")).toBe(1);
      expect(await refresh("claude-opus-4.8")).toBe(1);
      later(1);
      await turn(s, "two", "Opus48");
      await turn(s, "three", "claude-opus-5.5"); // and has one for this, from before the turn
      later(31);
      expect(await refresh("claude-opus-5.5")).toBe(1);
      expect(await refresh("claude-opus-4.8")).toBe(2);
    });

    it("isn't read with a turn when the contract counts the model, but hasn't been asked about it yet that day", async () => {
      agent([{ pieces: ["a"] }, { pieces: ["b"] }, { pieces: ["c"] }], { Opus55: used(2), Opus5: used(3), Opus48: used(4) });
      const s = metered();
      const read = vi.fn(async () => OPUS(36, 40));
      noteMetering(OPUS(38, 44));
      await turn(s, "one", "Opus5");
      later(31);
      refreshOfficeAgentAllowance(METERED, "claude-opus-4.8", { read, spare: () => true });
      await turn(s, "between", "sonnet-id"); // the ask for this one names the picker's entries, and not Opus48
      await turn(s, "two", "Opus48");
      await fake.until(() => allowancesLeft("word")?.ClaudeOpusQueryDailyWord === 35, "the contract's answer");
      for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r));
      expect(read).not.toHaveBeenCalled();
    });
  });

  it("stops the turn on the server when the request is aborted", async () => {
    const state = agent([{ pieces: ["partial"], completed: null }]);
    const stop = new AbortController();
    const s = session();
    const stream = await s.run("long", "auto", stop.signal);
    const iterator = stream[Symbol.asyncIterator]();
    expect(await iterator.next()).toEqual({ value: "partial", done: false });
    stop.abort();
    expect((await iterator.next()).done).toBe(true);
    expect(state.cancelled).toHaveLength(1);
    expect(stream.result).toBeNull();
    expect(stream.fullText).toBe("partial");
  });

  it("sends the turn after a stopped one once the agent says that the conversation is ready", async () => {
    const state = agent([{ pieces: ["partial"], completed: null }, { pieces: ["second"] }]);
    const stop = new AbortController();
    const s = session();
    const reply = (await s.run("one", "auto", stop.signal))[Symbol.asyncIterator]();
    await reply.next();
    stop.abort();
    expect((await reply.next()).done).toBe(true);
    const next = turn(s, "two", "auto");
    await new Promise((r) => setTimeout(r, 100));
    expect(state.chats).toHaveLength(1);
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Progress", contentType: "ConversationReady", status: "working", text: "" } });
    await fake.until(() => state.chats.length === 2, "the next turn's signal"); // within a second: without that word it waits for 3 s
    expect((await next).stream.fullText).toBe("second");
  });

  it("sends the turn after a stopped one at once when the agent had said before the stop that the conversation is ready", async () => {
    const state = agent([{ pieces: ["partial"], completed: null, late: [["ConversationReady", ""]] }, { pieces: ["second"] }]);
    const stop = new AbortController();
    const s = session();
    const reply = (await s.run("one", "auto", stop.signal))[Symbol.asyncIterator]();
    expect((await reply.next()).value).toBe("partial");
    // The client answers each annotation that it has read with a Response, so it has read ConversationReady too.
    await fake.until(() => fake.of("Response").length === fake.annotations.length, "the answers to the annotations");
    stop.abort();
    expect((await reply.next()).done).toBe(true);
    const next = turn(s, "two", "auto");
    await fake.until(() => state.chats.length === 2, "the next turn's signal"); // within a second: without that word it waits for 3 s
    expect((await next).stream.fullText).toBe("second");
  });

  it("doesn't send the turn after a stopped one at another message, nor at the ConversationReady message of another request", async () => {
    const state = agent([{ pieces: ["partial"], completed: null }, { pieces: ["second"] }]);
    const stop = new AbortController();
    const s = session();
    const reply = (await s.run("one", "auto", stop.signal))[Symbol.asyncIterator]();
    await reply.next();
    stop.abort();
    expect((await reply.next()).done).toBe(true);
    const next = turn(s, "two", "auto");
    const say = (requestId: string, content: Record<string, unknown>) => fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId, conversationId: "server-conversation-1", content });
    const ready = { messageType: "Progress", contentType: "ConversationReady", status: "working", text: "" };
    say(state.chats[0].requestId, { messageType: "Disengaged", status: "canceled", text: "" });
    say("another-request", ready);
    await new Promise((r) => setTimeout(r, 100));
    expect(state.chats).toHaveLength(1);
    say(state.chats[0].requestId, ready);
    await fake.until(() => state.chats.length === 2, "the next turn's signal"); // within a second: without that message it waits for 3 s
    expect((await next).stream.fullText).toBe("second");
  });

  it("cancels a turn that was aborted before its first annotation once that annotation has come: the server ignores an earlier cancel", async () => {
    // The agent goes on until it reads the cancel, or answers it with an apology, as a cancel at the first annotation was.
    for (const rest of [{ pieces: ["Nobody reads this."] }, { apology: { errorCode: 9, begun: true } }] satisfies FakeTurn[]) {
      const state = agent([rest]);
      // The agent begins the turn when told to.
      let begin: (() => void) | undefined;
      const original = fake.onSignal;
      fake.onSignal = (type, body, itemId) => {
        if (type === CHAT_SIGNAL) begin = () => original(type, body, itemId);
        else original(type, body, itemId);
      };
      const stop = new AbortController();
      const s = session();
      const stream = await s.run("hi", "auto", stop.signal);
      await fake.until(() => begin !== undefined, "the chat signal");
      stop.abort();
      await new Promise((r) => setTimeout(r, 50));
      begin!();
      const deltas: string[] = [];
      for await (const d of stream) deltas.push(d);
      expect(deltas).toEqual([]);
      expect(stream.result).toBeNull();
      expect(s.serverConversationId).toBe("server-conversation-1");
      await fake.until(() => state.cancelled.length === 1, "the cancel");
    }
  });

  it("doesn't send a turn that is aborted while its signal waits for a new socket, and sends the next one at once", async () => {
    const state = agent([{ pieces: ["one"] }, { pieces: ["three"] }]);
    const s = session();
    await turn(s, "first", "auto");
    fake.reconnectDelayMs = 50;
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
    const stop = new AbortController();
    const stream = await s.run("second", "auto", stop.signal);
    stop.abort();
    for await (const _ of stream) { /* drain */ }
    expect(stream.result).toBeNull();
    const third = turn(s, "third", "auto");
    await fake.until(() => state.chats.length === 2, "the next turn's signal");
    expect((await third).stream.fullText).toBe("three");
    expect(state.chats.map((c) => c.content.query)).toEqual(["first", "third"]);
    expect(state.cancelled).toEqual([]);
  });

  it("stops waiting for the first annotation of an aborted turn after the usual time, and doesn't send the turn again", async () => {
    const state = agent([{ silent: true }, { pieces: ["Never asked for."] }]);
    const stop = new AbortController();
    const stream = await session({ firstAnswerMs: 100 }).run("hi", "auto", stop.signal);
    stop.abort();
    for await (const _ of stream) { /* drain */ }
    expect(stream.result).toBeNull();
    await fake.until(() => state.cancelled.length === 1, "the cancel");
    expect(state.chats).toHaveLength(1);
  });

  it("goes to Auto when the caller names no model, whatever entry the app lists first", async () => {
    const state = agent([{ pieces: ["ok"] }]);
    const stream = await session().run("hi");
    for await (const _ of stream) { /* drain */ }
    expect(context(state.chats[0]).selectedModel).toBe("Auto");
  });

  it("opens a new session when the token of the one it has has run out", async () => {
    agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    fake.tokenSeconds = 0.05;
    const s = session();
    await turn(s, "first", "auto");
    await new Promise((r) => setTimeout(r, 60));
    await turn(s, "second", "auto");
    expect(fake.of("SessionInitMessage").map((m) => [m.socketNumber, m.sessionKey])).toEqual([[1, undefined], [2, undefined]]);
  });

  it("goes on with a conversation on another session when the one that it began in is gone: the turn names the conversation, and its caller isn't told of a loss", async () => {
    const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    const s = session();
    await turn(s, "first", "auto");
    fake.reconnect = "no session";
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2 && fake.openSockets() === 0, "the end of the session's connection");
    let told = 0;
    const next = await turn(s, "second", "auto", { onConversationLost: () => { told++; } });
    expect([next.stream.result, next.stream.fullText, next.stream.conversationLost, told]).toEqual([{ value: "Success" }, "two", false, 0]);
    expect(state.chats.map((c) => [c.content.query, c.conversationId])).toEqual([["first", ""], ["second", "server-conversation-1"]]);
    // A session init that names no key opens a session: the one between them was to connect to the first session again.
    expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, "key-1", undefined]);
  });

  it("closing the session ends a turn that hasn't begun, and doesn't send it again", async () => {
    const state = agent([{ silent: true }, { pieces: ["Never asked for."] }]);
    const s = session();
    const stream = await s.run("hi", "auto");
    await fake.until(() => state.chats.length === 1, "the chat signal");
    s.close();
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/connection closed during the turn/);
    await new Promise((r) => setTimeout(r, 50));
    expect(fake.of("SessionInitMessage")).toHaveLength(1);
    expect(state.chats).toHaveLength(1);
  });

  it("an abort ends a turn that still waits for the one before it", async () => {
    const state = agent([{ silent: true }, { pieces: ["third"] }]);
    const s = session();
    const stream = await s.run("one", "auto");
    await fake.until(() => state.chats.length === 1, "the first turn's signal");
    const second = new AbortController();
    const waiting = s.run("two", "auto", second.signal);
    const third = turn(s, "three", "auto");
    second.abort();
    await expect(waiting).rejects.toThrow(/abort/i);
    // The one after it still waits for the first to end.
    await new Promise((r) => setTimeout(r, 50));
    expect(state.chats.map((c) => c.content.query)).toEqual(["one"]);
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "m", text: "first" } });
    for await (const _ of stream) { /* drain */ }
    expect((await third).stream.fullText).toBe("third");
    expect(state.chats.map((c) => c.content.query)).toEqual(["one", "three"]);
  });

  it("says that attachments can't be passed on", async () => {
    const state = agent([{ pieces: ["ok"] }]);
    const s = session();
    const stream = await s.run("look", "auto", undefined, false, ["data:image/png;base64,AAAA"]);
    for await (const _ of stream) { /* drain */ }
    expect(state.chats[0].content.query).toMatch(/^look\n\n\(Note: an attached file could not be passed on/);
  });

  it("sends a turn again on a new session when the agent sends nothing for it", async () => {
    const state = agent([{ silent: true }, { pieces: ["Answered on the second session."] }]);
    const s = session({ firstAnswerMs: 100 });
    const { stream, deltas } = await turn(s, "hi", "auto");
    expect(deltas.join("")).toBe("Answered on the second session.");
    expect(stream.result).toEqual({ value: "Success" });
    // Two sessions, each opened from the start, and the first one's signal cancelled.
    expect(fake.of("SessionInitMessage").map((m) => [m.socketNumber, m.sessionKey])).toEqual([[1, undefined], [2, undefined]]);
    expect(state.chats).toHaveLength(2);
    expect(state.chats[0].requestId).not.toBe(state.chats[1].requestId);
    expect(state.chats.map((c) => c.content.query)).toEqual(["hi", "hi"]);
    expect(state.cancelled).toHaveLength(1);
    expect(s.turnCount).toBe(1);
    // The session goes on with the new connection.
    const next = await turn(s, "again", "auto");
    expect(next.stream.result).toEqual({ value: "Success" });
    expect(fake.of("SessionInitMessage")).toHaveLength(2);
  });

  it("sends a later turn that nothing came for again in its conversation, also for a caller that passed onConversationLost", async () => {
    const state = agent([{ pieces: ["one"] }, { silent: true }, { pieces: ["two"] }]);
    const s = session({ firstAnswerMs: 100 });
    await turn(s, "first", "auto");
    let told = 0;
    const next = await turn(s, "second", "auto", { onConversationLost: () => { told++; } });
    expect([next.stream.result, next.stream.fullText, next.stream.conversationLost, told]).toEqual([{ value: "Success" }, "two", false, 0]);
    expect(state.chats.map((c) => [c.content.query, c.conversationId])).toEqual([["first", ""], ["second", "server-conversation-1"], ["second", "server-conversation-1"]]);
    expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, undefined]);
  });

  it("sends a turn again also when its first signal was never sent: that signal waited for a new socket to a session that was gone", async () => {
    const state = agent([{ pieces: ["one"] }, { silent: true }, { pieces: ["Answered on the third session."] }]);
    const s = session({ firstAnswerMs: 150 });
    await turn(s, "first", "auto");
    // The session's socket closes, and the next turn comes while the client connects to the session again.
    fake.reconnect = "no session";
    fake.reconnectDelayMs = 100;
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
    const { stream } = await turn(s, "second", "auto");
    expect([stream.result, stream.fullText]).toEqual([{ value: "Success" }, "Answered on the third session."]);
    // Of the turn's three signals the server got two, on the two sessions that were opened for it.
    expect(state.chats.map((c) => c.content.query)).toEqual(["first", "second", "second"]);
    expect(fake.of("SessionInitMessage").map((m) => m.sessionKey === undefined)).toEqual([true, false, true, true]);
  });

  it("opens three sessions at most for a turn whose signal never leaves the client: the server closes each new session's socket at once, and the session is gone", async () => {
    const state = agent([]);
    const last = APP.client.annotations.at(-1);
    fake.closeBehind = (m) => m.annotationType === last; // the turn's signal then waits for a new socket
    fake.reconnect = "no session";
    const stream = await session().run("hi", "auto");
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/connection closed during the turn/);
    expect(state.chats).toEqual([]);
    expect(fake.of("SessionInitMessage").filter((m) => m.sessionKey === undefined)).toHaveLength(3);
  });

  it("a turn sent again waits for the turn budget first, and is recorded as a turn of its own", async () => {
    const taken = () => Math.round(100 - proxyBudgetStatus(Date.now(), { ...budgetConfig({}), dirs: [] }, false).level);
    // Silent on the first session; and, in the second case, failed by an apology on the same one.
    for (const first of [{ silent: true }, { apology: { errorCode: 3 } }] satisfies FakeTurn[]) {
      resetTurnBudget();
      const state = agent([first, { pieces: ["Answered."] }]);
      const s = session({ firstAnswerMs: 100 });
      let go!: () => void;
      const waits: number[] = [];
      const waitForBudget = () => new Promise<{ waitedMs: number }>((resolve) => { waits.push(state.chats.length); go = () => resolve({ waitedMs: 0 }); });
      const stream = await s.run("hi", "auto", undefined, false, [], waitForBudget);
      await fake.until(() => waits.length === 1, "the wait");
      await new Promise((r) => setTimeout(r, 50));
      expect(state.chats).toHaveLength(1);
      expect(taken()).toBe(1);
      go();
      for await (const _ of stream) { /* drain */ }
      expect(stream.fullText).toBe("Answered.");
      expect(state.chats).toHaveLength(2);
      expect(waits).toEqual([1]);
      expect(taken()).toBe(2);
    }
  });

  it("logs its turns as the turn budget reads them from the debug log: each one sent, one sent again too, and the account's throttle", async () => {
    const dir = mkdtempSync(join(tmpdir(), "office-agent-log-"));
    const file = join(dir, "debug.log");
    vi.stubEnv("M365_DEBUG", "1");
    vi.stubEnv("M365_LOG_FILE", file);
    vi.resetModules(); // the logger reads these when it loads
    try {
      const { OfficeAgentSession: Logged } = await import("./office-agent.js");
      agent([{ apology: { errorCode: 3 } }, { pieces: ["one"] }, { disengaged: { responseStatus: "error_user_throttled", beside: true } }]);
      const s = new Logged(APP, { getToken: async () => "entra-token", saveHistory: true });
      for (const text of ["first", "second"]) for await (const _ of await s.run(text, "auto")) { /* drain */ }
      s.close();
      expect(readLogEvents(file).map((e) => e.kind)).toEqual(["turn", "turn", "turn", "throttled"]);
    } finally {
      vi.unstubAllEnvs();
      vi.resetModules();
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("doesn't send a turn again when the turn budget holds it, and ends with the hold", async () => {
    const state = agent([{ silent: true }, { pieces: ["Never asked for."] }]);
    const hold = new TurnBudgetHold("refill", 60_000, null);
    const stream = await session({ firstAnswerMs: 100 }).run("hi", "auto", undefined, false, [], async () => { throw hold; });
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toBe(hold);
    expect(state.chats).toHaveLength(1);
  });

  it("gives a turn up when a second session's agent sends nothing for it either", async () => {
    const state = agent([{ silent: true }, { silent: true }]);
    const s = session({ firstAnswerMs: 100 });
    const stream = await s.run("hi", "auto");
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/TestApp's agent sent nothing for the turn .* on 2 sessions/);
    expect(state.chats).toHaveLength(2);
    // Each session's signal was cancelled: the first when the turn was sent again, the second when it was given up.
    await fake.until(() => state.cancelled.length === 2, "the second cancel");
  });

  it("sends the next turn on another session than one whose agent answered nothing", async () => {
    const sentOn = () => fake.of("SyncMessage").filter((m) => m.ops[0].parentPath[1] === `${AGENT}OfficeAgentSignal` && m.ops[0].H_.T_ === "AugLoop_Signals_SignalOperation").map((m) => m.socketNumber);
    // The client disconnected before the turn's first annotation, which never came.
    agent([{ silent: true }, { pieces: ["ok"] }]);
    const left = session({ firstAnswerMs: 100 });
    const stop = new AbortController();
    const stream = await left.run("hi", "auto", stop.signal);
    stop.abort();
    for await (const _ of stream) { /* drain */ }
    expect((await turn(left, "again", "auto")).stream.result).toEqual({ value: "Success" });
    expect(sentOn()).toEqual([1, 2]);
    // The turn was given up on its second session.
    agent([{ silent: true }, { silent: true }, { pieces: ["ok"] }]);
    const givenUp = session({ firstAnswerMs: 100 });
    await expect((await givenUp.run("hi", "auto"))[Symbol.asyncIterator]().next()).rejects.toThrow(/sent nothing for the turn/);
    expect((await turn(givenUp, "again", "auto")).stream.result).toEqual({ value: "Success" });
    expect(sentOn()).toEqual([1, 2, 3, 4, 5]);
  });

  it("cancels and gives up a turn that the agent began and then sent nothing more for", async () => {
    // The agent asks for the document and never writes its reply.
    const state = agent([{ pieces: ["Never sent."] }]);
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      original(type, body, itemId);
      if (type === CHAT_SIGNAL) fake.onClientResponse = () => {};
    };
    const s = session({ turnSilenceMs: 150 });
    const stream = await s.run("hi", "auto");
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/TestApp's agent sent nothing for \d+ min/);
    await fake.until(() => state.cancelled.length === 1, "the cancel");
    // Sent once, on one session: the agent had answered, so the turn was not sent again.
    expect(state.chats).toHaveLength(1);
    expect(fake.of("SessionInitMessage")).toHaveLength(1);
  });

  it("asks the contract again during a long silent turn, so that the session carries a message of the client's", async () => {
    let answer!: () => void;
    const state = agent([{ pieces: ["Late."] }]);
    // The agent asks for the document at once and writes its reply only when told to.
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      original(type, body, itemId);
      if (type !== CHAT_SIGNAL) return;
      const sendReply = fake.onClientResponse;
      fake.onClientResponse = (m) => { answer = () => sendReply(m); };
    };
    const s = session({ turnActivityMs: 80 });
    const began = Date.now();
    const stream = await s.run("hi", "claude-opus-5.5");
    await fake.until(() => answer !== undefined, "the document read");
    const before = state.contracts.length;
    await fake.until(() => state.contracts.length >= before + 3, "three more contract asks");
    expect(Date.now() - began).toBeGreaterThanOrEqual(3 * 80); // each 80 ms after the client's message before it
    answer();
    let text = "";
    for await (const d of stream) text += d;
    expect(text).toBe("Late.");
    expect(state.chats).toHaveLength(1);
    // None is asked once the turn has ended.
    const after = state.contracts.length;
    await new Promise((r) => setTimeout(r, 250));
    expect(state.contracts.length).toBe(after);
  });

  it("keeps its session open through a turn of more than 10 minutes, and lets it close 10 minutes after the turn", async () => {
    const state = agent([{ completed: null }]);
    // Without the contract's asks during the turn, which keep the session from being idle too.
    const s = session({ turnActivityMs: 3_600_000 });
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout", "setInterval", "clearInterval", "Date"] });
    try {
      const pass = async (minutes: number) => { for (let i = 0; i < minutes * 4; i++) await vi.advanceTimersByTimeAsync(15_000); };
      /** The sockets are real: let their messages arrive while hardly any time passes. */
      const arrives = async (check: () => boolean) => { for (let i = 0; i < 2_000 && !check(); i++) await vi.advanceTimersByTimeAsync(1); };
      let text = "";
      const reading = (async () => { for await (const d of await s.run("hi", "auto")) text += d; })();
      await arrives(() => state.functionResults.length > 0);
      await pass(15);
      expect(fake.openSockets()).toBe(1);
      fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "final-1", text: "Late." } });
      await arrives(() => text !== "");
      await reading;
      expect(text).toBe("Late.");
      await pass(9.5);
      expect(fake.openSockets()).toBe(1);
      await pass(1);
      await arrives(() => fake.openSockets() === 0);
      expect(fake.openSockets()).toBe(0);
    } finally {
      vi.useRealTimers();
    }
  });

  it("goes on with a begun turn when the socket closes and the session is connected to again", async () => {
    let answer!: () => void;
    const state = agent([{ pieces: ["After", " the reconnect."] }]);
    // The agent asks for the document at once and writes its reply only when told to.
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      original(type, body, itemId);
      if (type !== CHAT_SIGNAL) return;
      const sendReply = fake.onClientResponse;
      fake.onClientResponse = (m) => { answer = () => sendReply(m); };
    };
    const s = session();
    const stream = await s.run("hi", "auto");
    await fake.until(() => answer !== undefined, "the document read");
    fake.drop();
    await fake.until(() => fake.of("AnnotationActivationMessage").length === 12, "the annotations activated again");
    answer();
    let text = "";
    for await (const d of stream) text += d;
    expect(text).toBe("After the reconnect.");
    expect(stream.result).toEqual({ value: "Success" });
    // One turn, on one session: the second init names the session's key.
    expect(state.chats).toHaveLength(1);
    expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, "key-1"]);
  });

  it("doesn't take the time without a socket for the agent's silence", async () => {
    const state = agent([{ silent: true }, { pieces: ["Never asked for."] }]);
    fake.reconnectDelayMs = 500;
    const stream = await session({ firstAnswerMs: 250 }).run("hi", "auto");
    await fake.until(() => state.chats.length === 1, "the chat signal");
    fake.drop();
    await fake.until(() => fake.of("AnnotationActivationMessage").length === 2 * APP.client.annotations.length, "the annotations activated again");
    await new Promise((r) => setTimeout(r, 120)); // the wait is looked at every 62 ms
    fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status: "completed", messageId: "final-1", text: "Late." } });
    let text = "";
    for await (const d of stream) text += d;
    expect(text).toBe("Late.");
    expect(state.chats).toHaveLength(1);
  });

  it("doesn't send a turn again once the agent has answered anything for it", async () => {
    let answer: (() => void) | undefined;
    const state = agent([{ pieces: ["Slow."] }, { pieces: ["Slow too."] }]);
    // The agent asks for the document at once and writes its reply only when told to.
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      original(type, body, itemId);
      if (type !== CHAT_SIGNAL) return;
      const sendReply = fake.onClientResponse;
      fake.onClientResponse = (m) => { answer = () => sendReply(m); };
    };
    const s = session({ firstAnswerMs: 100 });
    // A conversation's first turn begins with a `Progress` annotation, and a later one with the request for the document.
    for (const reply of ["Slow.", "Slow too."]) {
      answer = undefined;
      const stream = await s.run("hi", "auto");
      await fake.until(() => answer !== undefined, "the document read");
      await new Promise((r) => setTimeout(r, 300));
      answer!();
      let text = "";
      for await (const d of stream) text += d;
      expect(text).toBe(reply);
    }
    expect(state.chats).toHaveLength(2);
    expect(fake.of("SessionInitMessage")).toHaveLength(1);
  });

  it("gives a turn that is sent again as long for its first annotation as the first time", async () => {
    const state = agent([{ silent: true }, { pieces: ["In time."] }]);
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => {
      if (type === CHAT_SIGNAL && state.chats.length === 1) setTimeout(() => original(type, body, itemId), 300);
      else original(type, body, itemId);
    };
    expect((await turn(session({ firstAnswerMs: 600 }), "hi", "auto")).stream.fullText).toBe("In time.");
    expect(state.chats).toHaveLength(2);
  });

  it("sends the next turn after one that couldn't be sent", async () => {
    agent([{ pieces: ["ok"] }]);
    let token = "";
    const s = session({ getToken: async () => { if (!token) throw new Error("no token"); return token; } });
    await expect(s.run("one", "auto")).rejects.toThrow(/no token/);
    token = "entra-token";
    expect((await turn(s, "two", "auto")).stream.fullText).toBe("ok");
  });

  it("puts the messages of one turn together, with a blank line between them", async () => {
    const state = agent([{ pieces: ["Let me look.\n"], completed: null }]);
    const stream = await session().run("hi", "auto");
    await fake.until(() => state.functionResults.length === 1, "the document read");
    for (const [status, text] of [["working", "The port"], ["working", " is 8080."], ["completed", "The port is 8080."]]) {
      fake.annotate(`${AGENT}OfficeAgentAnnotation`, { requestId: state.chats[0].requestId, conversationId: "server-conversation-1", content: { messageType: "Chat", status, messageId: "second", text } });
    }
    let text = "";
    for await (const d of stream) text += d;
    expect([text, stream.fullText]).toEqual(["Let me look.\n\nThe port is 8080.", "Let me look.\n\nThe port is 8080."]);
  });

  it("runs turns one at a time", async () => {
    const state = agent([{ pieces: ["first"] }, { pieces: ["second"] }]);
    const s = session();
    const [a, b] = await Promise.all([turn(s, "one", "auto"), turn(s, "two", "auto")]);
    expect(a.stream.fullText).toBe("first");
    expect(b.stream.fullText).toBe("second");
    // The second went only after the first had ended: it names the conversation the first opened.
    expect(state.chats[1].conversationId).toBe("server-conversation-1");
  });

  it("ends the turn with an error when the connection closes once the agent has begun it", async () => {
    const state = agent([{ pieces: [], completed: null }]);
    fake.reconnect = "no session";
    const s = session();
    const stream = await s.run("hi", "auto");
    const next = stream[Symbol.asyncIterator]().next();
    // The agent has asked for the document and has its answer: the turn is begun.
    await fake.until(() => state.functionResults.length === 1, "the document read");
    fake.drop();
    await expect(next).rejects.toThrow(/connection closed during the turn/);
    expect(state.chats).toHaveLength(1);
  });

  it("ends the turn with an error when the connection closes partway through the reply", async () => {
    agent([{ pieces: ["The first half"], completed: null }]);
    fake.reconnect = "no session";
    const s = session();
    const reply = (await s.run("hi", "auto"))[Symbol.asyncIterator]();
    expect((await reply.next()).value).toBe("The first half");
    fake.drop();
    await expect(reply.next()).rejects.toThrow(/connection closed during the turn/);
  });

  it("sends a turn again on a new session when the connection closes before the agent answered anything", async () => {
    const state = agent([{ silent: true }, { pieces: ["Answered on the second session."] }]);
    fake.reconnect = "no session";
    const s = session();
    const stream = await s.run("hi", "auto");
    await fake.until(() => state.chats.length === 1, "the chat signal");
    fake.drop();
    let text = "";
    for await (const d of stream) text += d;
    expect(text).toBe("Answered on the second session.");
    expect(stream.result).toEqual({ value: "Success" });
    expect(state.chats.map((c) => c.content.query)).toEqual(["hi", "hi"]);
    // The second session was opened from the start: its init names no session.
    expect(fake.of("SessionInitMessage").at(-1)!.sessionKey).toBeUndefined();
  });

  it("sends a turn again once when each session closes before the agent answered anything", async () => {
    const state = agent([{ silent: true }, { silent: true }, { pieces: ["Never asked for."] }]);
    fake.reconnect = "no session";
    const original = fake.onSignal;
    fake.onSignal = (type, body, itemId) => { original(type, body, itemId); if (type === CHAT_SIGNAL) setImmediate(() => fake.drop()); };
    const stream = await session().run("hi", "auto");
    await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/connection closed during the turn/);
    expect(state.chats).toHaveLength(2);
  });

  it("sends nothing on the new session when the request was aborted while it opened", async () => {
    const state = agent([{ silent: true }, { pieces: ["Never asked for."] }]);
    const stop = new AbortController();
    // The first session stays silent; the request ends while the second one opens: its socket is
    // open and its session init has arrived, and the server hasn't answered it yet.
    fake.onMessage = (m) => {
      if (m.H_?.T_?.endsWith("SessionInitMessage") && fake.of("SessionInitMessage").length === 2) stop.abort();
    };
    const s = session({ firstAnswerMs: 100 });
    const stream = await s.run("hi", "auto", stop.signal);
    for await (const _ of stream) { /* drain */ }
    expect(stop.signal.aborted).toBe(true);
    // The new session is closed at once, and the turn isn't sent on it.
    await fake.until(() => fake.openSockets() === 0, "the sockets' close");
    expect(fake.received.filter((m) => m.socketNumber === 2).map((m) => m.H_.T_)).toEqual(["AugLoop_Session_Protocol_SessionInitMessage"]);
    expect(state.chats).toHaveLength(1);
    expect(stream.result).toBeNull();
  });

  describe("the chat in the user's Copilot history", () => {
    const chatToken = `h.${Buffer.from(JSON.stringify({ oid: "oid-1", tid: "tid-1", aud: "test", iss: "test", exp: 9_999_999_999 })).toString("base64url")}.s`;
    let calls: Array<{ url: string; method: string; headers: Record<string, string>; body: any }>;
    /** What the history answers in place of having deleted every chat asked for, one for each request. */
    let answers: Array<() => Response | Promise<Response>>;
    beforeEach(() => {
      calls = [];
      answers = [];
      vi.stubGlobal("fetch", vi.fn(async (url: string, init: RequestInit = {}) => {
        init.signal?.throwIfAborted(); // as fetch does, before it sends anything
        const body = init.body ? JSON.parse(String(init.body)) : undefined;
        calls.push({ url: String(url), method: init.method ?? "GET", headers: init.headers as Record<string, string>, body });
        return (await answers.shift()?.()) ?? Response.json({ conversationIdsDeleted: body?.conversationIdsToDelete ?? [] });
      }));
    });
    afterEach(() => { vi.unstubAllGlobals(); });

    it("is deleted after the turn, as the app's history pane deletes one", async () => {
      agent([{ pieces: ["ok"] }]);
      const s = session({ saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken });
      await turn(s, "hi", "auto");
      await officeAgentChatDeletionsSettled();
      expect(calls).toHaveLength(1);
      expect(calls[0]).toMatchObject({ url: "https://substrate.office.com/m365Copilot/DeleteConversation", method: "POST" });
      expect(calls[0].body).toMatchObject({ conversationIdsToDelete: ["server-conversation-1"], source: "testapp-source" });
      expect(calls[0].headers).toMatchObject({ Authorization: `Bearer ${chatToken}`, "X-Scenario": "TestAppScenario", "X-AnchorMailbox": "Oid:oid-1@tid-1", "X-RoutingParameter-SessionKey": "oid-1" });
    });

    it("is listed in the process's file from the server's first answer until it is deleted, and a later process deletes what is left there", async () => {
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      try {
        const gone = new RuntimeLedger<string>(dir, 2147483647); // no such process
        gone.add({ session: "left-1", mode: "testapp", at: Date.now() });
        gone.add({ session: "too-old", mode: "testapp", at: Date.now() - 8 * 24 * 3_600_000 });
        gone.stop();
        expect(await trackOfficeAgentChats([APP], { dir, getChatToken: async () => chatToken })).toBe(1);
        expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["left-1"]]);
        expect(readdirSync(dir)).toEqual([]);
        // This process's own conversation: listed while its chat can be in the history, from the turn's first annotation on.
        agent([{ pieces: ["ok"] }]);
        const s = session({ saveHistory: false, deleteDelayMs: 60_000, getChatToken: async () => chatToken });
        let listedInTurn = 0;
        fake.onMessage = (m) => { if (m.H_?.T_?.endsWith("ExecutionCorrelatedClientResponse")) listedInTurn = readdirSync(dir).length; };
        await turn(s, "hi", "auto");
        expect(listedInTurn).toBe(1);
        const files = readdirSync(dir);
        expect(files).toEqual([expect.stringMatching(`^${process.pid}-`)]);
        const listed = JSON.parse(readFileSync(join(dir, files[0]), "utf8"));
        expect(listed.conversations).toEqual([expect.objectContaining({ session: "server-conversation-1", mode: "testapp" })]);
        s.close();
        await officeAgentChatDeletionsSettled();
        expect(calls.at(-1)!.body.conversationIdsToDelete).toEqual(["server-conversation-1"]);
        expect(readdirSync(dir)).toEqual([]);
      } finally {
        resetOfficeAgentChatTracking();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("stays listed, and its chat in the history, when the later process doesn't have its app on", async () => {
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      const listed = () => readdirSync(dir).flatMap((f) => JSON.parse(readFileSync(join(dir, f), "utf8")).conversations.map((c: { session: string; mode: string }) => `${c.mode}:${c.session}`));
      try {
        const gone = new RuntimeLedger<string>(dir, 2147483647); // no such process
        gone.add({ session: "left-1", mode: "testapp", at: Date.now() });
        gone.add({ session: "another-apps", mode: "otherapp", at: Date.now() });
        gone.add({ session: "another-apps-too-old", mode: "otherapp", at: Date.now() - 8 * 24 * 3_600_000 });
        gone.stop();
        expect(await trackOfficeAgentChats([APP], { dir, getChatToken: async () => chatToken })).toBe(1);
        expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["left-1"]]);
        // In this process's own file now, for a process that has the other app.
        expect(readdirSync(dir)).toEqual([expect.stringMatching(`^${process.pid}-`)]);
        expect(listed()).toEqual(["otherapp:another-apps"]);
      } finally {
        resetOfficeAgentChatTracking();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("stays in the file of the later process until the history has answered, and when the request fails", async () => {
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      const listed = () => readdirSync(dir).flatMap((f) => JSON.parse(readFileSync(join(dir, f), "utf8")).conversations.map((c: { session: string }) => c.session));
      try {
        const gone = new RuntimeLedger<string>(dir, 2147483647); // no such process
        gone.add({ session: "left-1", mode: "testapp", at: Date.now() });
        gone.stop();
        let answer!: (r: Response) => void;
        answers = [() => new Promise<Response>((resolve) => { answer = resolve; })];
        const swept = trackOfficeAgentChats([APP], { dir, getChatToken: async () => chatToken });
        await vi.waitFor(() => expect(calls).toHaveLength(1));
        expect(listed()).toEqual(["left-1"]);
        answer(new Response("", { status: 500 }));
        expect(await swept).toBe(0);
        expect(listed()).toEqual(["left-1"]);
      } finally {
        resetOfficeAgentChatTracking();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("is in the file of the later process before that process's first request, when two apps have chats left", async () => {
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      const listed = () => readdirSync(dir).flatMap((f) => JSON.parse(readFileSync(join(dir, f), "utf8")).conversations.map((c: { session: string; mode: string }) => `${c.mode}:${c.session}`));
      const OTHER: OfficeAgentApp = { ...APP, backend: "otherapp", name: "OtherApp" };
      try {
        const gone = new RuntimeLedger<string>(dir, 2147483647); // no such process
        gone.add({ session: "left-1", mode: "testapp", at: Date.now() });
        gone.add({ session: "left-2", mode: "otherapp", at: Date.now() });
        gone.stop();
        let answer!: (r: Response) => void;
        let atRequest: string[] = [];
        // What the file lists at the moment of the request for the first app's chat: a process that stopped then would leave both listed.
        answers = [() => { atRequest = listed(); return new Promise<Response>((resolve) => { answer = resolve; }); }];
        const swept = trackOfficeAgentChats([APP, OTHER], { dir, getChatToken: async () => chatToken });
        await vi.waitFor(() => expect(calls).toHaveLength(1));
        expect(calls[0].body.conversationIdsToDelete).toEqual(["left-1"]);
        expect(atRequest.sort()).toEqual(["otherapp:left-2", "testapp:left-1"]);
        answer(Response.json({ conversationIdsDeleted: ["left-1"] }));
        expect(await swept).toBe(2);
        expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["left-1"], ["left-2"]]);
        expect(readdirSync(dir)).toEqual([]);
      } finally {
        resetOfficeAgentChatTracking();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("is deleted at once when the process that left it is known to have ended, and after five minutes when its pid doesn't show that, as in a container", async () => {
      vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      const left = (pid: number, ...sessions: string[]) => {
        const ledger = new RuntimeLedger<string>(dir, pid);
        for (const session of sessions) ledger.add({ session, mode: "testapp", at: Date.now() });
        ledger.stop();
      };
      const asked = () => calls.map((c) => c.body.conversationIdsToDelete);
      try {
        left(2147483647, "left-1"); // no such process
        left(process.pid, "left-1", "left-2"); // the proxy before this one in a container
        const swept = trackOfficeAgentChats([APP], { dir, getChatToken: async () => chatToken });
        await vi.waitFor(() => expect(asked()).toEqual([["left-1"]]));
        await vi.advanceTimersByTimeAsync(5 * 60_000);
        expect(await swept).toBe(2);
        expect(asked()).toEqual([["left-1"], ["left-2"]]);
        expect(readdirSync(dir)).toEqual([]);
      } finally {
        resetOfficeAgentChatTracking();
        vi.useRealTimers();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("is left alone, and out of the file, when the session was given its conversation; one the server opens in its place is deleted", async () => {
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      try {
        await trackOfficeAgentChats([APP], { dir, getChatToken: async () => chatToken });
        const state = agent([{ pieces: ["ok"] }, { pieces: ["no history"], conversationId: "server-conversation-2" }]);
        const s = session({ saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken, conversationId: "the-users-own-chat" });
        await turn(s, "hi", "auto");
        expect(state.chats[0]).toMatchObject({ conversationId: "the-users-own-chat", isNewConversation: false });
        expect(readdirSync(dir)).toEqual([]);
        await officeAgentChatDeletionsSettled();
        expect(calls).toEqual([]);
        // The server no longer has that conversation, and opens another for the turn.
        await turn(s, "again", "auto");
        s.newConversation();
        await officeAgentChatDeletionsSettled();
        expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["server-conversation-2"]]);
        // The user's own is left alone too when a probe has named it in the signal itself.
        agent([{ pieces: ["ok"] }]);
        const probe = session({ saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken, signalFields: { conversationId: "the-users-own-chat" } });
        await turn(probe, "hi", "auto");
        expect(probe.serverConversationId).toBe("the-users-own-chat");
        await officeAgentChatDeletionsSettled();
        expect(calls).toHaveLength(1);
      } finally {
        resetOfficeAgentChatTracking();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("isn't asked for while the conversation's next turn goes on", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session({ saveHistory: false, deleteDelayMs: 60, getChatToken: async () => chatToken });
      await turn(s, "one", "auto");
      // The agent asks for the document, and writes its reply only when told to.
      let answer!: () => void;
      const original = fake.onSignal;
      fake.onSignal = (type, body, itemId) => {
        original(type, body, itemId);
        if (type !== CHAT_SIGNAL) return;
        const sendReply = fake.onClientResponse;
        fake.onClientResponse = (m) => { answer = () => sendReply(m); };
      };
      const stream = await s.run("two", "auto");
      await fake.until(() => state.chats.length === 2 && answer !== undefined, "the document read");
      await new Promise((r) => setTimeout(r, 150));
      expect(calls).toEqual([]);
      answer();
      for await (const _ of stream) { /* drain */ }
      await officeAgentChatDeletionsSettled();
      expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["server-conversation-1"]]);
    });

    it("is deleted although the conversation's next turn could not be sent", async () => {
      agent([{ pieces: ["ok"] }]);
      fake.tokenSeconds = 0.01; // the next turn needs a new session, and gets no token for it
      let token = "entra-token";
      const s = session({ saveHistory: false, deleteDelayMs: 40, getChatToken: async () => chatToken, getToken: async () => { if (!token) throw new Error("no token"); return token; } });
      await turn(s, "hi", "auto");
      token = "";
      await new Promise((r) => setTimeout(r, 15));
      await expect(s.run("again", "auto")).rejects.toThrow(/no token/);
      await officeAgentChatDeletionsSettled();
      expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["server-conversation-1"]]);
    });

    it("is deleted although the model contract refused the conversation's next turn", async () => {
      agent([{ pieces: ["ok"] }], { "fable-id": UNPAID });
      const s = session({ saveHistory: false, deleteDelayMs: 40, getChatToken: async () => chatToken });
      await turn(s, "hi", "claude-opus-5.5"); // which has the contract asked
      expect((await turn(s, "again", "claude-fable-5.2")).stream.result).toMatchObject({ value: "Forbidden" });
      await officeAgentChatDeletionsSettled();
      expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["server-conversation-1"]]);
    });

    it("is asked for with a time limit: the conversation's next turn waits for a request that is running", async () => {
      const timeout = vi.spyOn(AbortSignal, "timeout");
      try {
        await listOfficeAgentChats(APP, chatToken);
        await deleteOfficeAgentChats(APP, chatToken, ["server-conversation-1"]);
        expect(timeout.mock.calls).toEqual([[15_000], [15_000]]);
      } finally {
        timeout.mockRestore();
      }
      expect(vi.mocked(fetch).mock.calls.map(([url, init]) => [String(url).split("?")[0], init?.signal instanceof AbortSignal])).toEqual([
        ["https://substrate.office.com/m365Copilot/GetChats", true],
        ["https://substrate.office.com/m365Copilot/DeleteConversation", true],
      ]);
    });

    it("isn't asked for when the token comes after the time limit, by when the conversation's next turn goes on", async () => {
      const state = agent([{ pieces: ["ok"] }, { pieces: ["partial"], completed: null }]);
      const limits = [new AbortController()];
      const timeout = AbortSignal.timeout.bind(AbortSignal);
      const spy = vi.spyOn(AbortSignal, "timeout").mockImplementation((ms) => (ms === 15_000 ? limits.shift()?.signal : undefined) ?? timeout(ms));
      const [limit] = limits;
      try {
        let arrive!: (token: string) => void;
        const tokens = [new Promise<string>((resolve) => { arrive = resolve; })];
        const s = session({ saveHistory: false, deleteDelayMs: 1, getChatToken: () => tokens.shift() ?? Promise.resolve(chatToken) });
        await turn(s, "hi", "auto");
        await fake.until(() => tokens.length === 0, "the wait for the token");
        const stop = new AbortController();
        const next = s.run("again", "auto", stop.signal);
        limit!.abort(new Error("no answer in time"));
        const stream = await next;
        await fake.until(() => state.chats.length === 2, "the next turn");
        arrive(chatToken);
        await new Promise((r) => setTimeout(r, 30));
        expect(stream.turnState).toBeNull(); // it still goes on
        expect(calls).toEqual([]);
        stop.abort();
        for await (const _ of stream) { /* drain */ }
        await officeAgentChatDeletionsSettled();
        expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["server-conversation-1"]]);
      } finally {
        spy.mockRestore();
      }
    });

    it("doesn't delay a turn whose client disconnects while it waits for the request", async () => {
      agent([{ pieces: ["ok"] }]);
      let answer!: (r: Response) => void;
      answers = [() => new Promise<Response>((resolve) => { answer = resolve; })];
      const s = session({ saveHistory: false, deleteDelayMs: 1, getChatToken: async () => chatToken });
      await turn(s, "hi", "auto");
      await fake.until(() => calls.length === 1, "the request");
      const stop = new AbortController();
      const next = s.run("again", "auto", stop.signal);
      setTimeout(() => stop.abort(), 20); // by then the turn waits for the request
      await expect(next).rejects.toThrow(/abort/i);
      answer(Response.json({ conversationIdsDeleted: ["server-conversation-1"] }));
      await officeAgentChatDeletionsSettled();
      expect(calls).toHaveLength(1);
    });

    it("delays no turn of the next conversation, and is asked for apart from that one's chat", async () => {
      agent([{ pieces: ["ok"] }, { pieces: ["ok"], conversationId: "server-conversation-2" }, { pieces: ["ok"] }]);
      let answer!: (r: Response) => void;
      answers = [() => new Promise<Response>((resolve) => { answer = resolve; })];
      const s = session({ saveHistory: false, deleteDelayMs: 1, getChatToken: async () => chatToken });
      await turn(s, "hi", "auto");
      await fake.until(() => calls.length === 1, "the request");
      s.newConversation(); // while the history hasn't answered
      expect((await turn(s, "one", "auto")).stream.result).toEqual({ value: "Success" });
      expect((await turn(s, "two", "auto")).stream.result).toEqual({ value: "Success" });
      answer(Response.json({ conversationIdsDeleted: [] })); // it doesn't have the chat yet
      await officeAgentChatDeletionsSettled();
      const asked = calls.map((c) => c.body.conversationIdsToDelete);
      expect(asked.every((ids) => ids.length === 1), JSON.stringify(asked)).toBe(true);
      expect(asked.flat()).toContain("server-conversation-2");
      expect(asked.filter(([id]) => id === "server-conversation-1").length).toBeGreaterThan(1);
    });

    it("counts as deleted when the history's answer names it: not after an error, nor when the answer leaves it out", async () => {
      answers = [() => new Response("", { status: 500 }), () => Response.json({ conversationIdsDeleted: ["b"] })];
      await expect(deleteOfficeAgentChats(APP, chatToken, ["a"])).rejects.toThrow("HTTP 500");
      expect(await deleteOfficeAgentChats(APP, chatToken, ["a", "b"])).toEqual(["b"]);
      answers = [() => new Response("<html>"), () => Response.json({ conversationIdsDeleted: [], result: { value: "InternalError" } }), () => Response.json({ conversationIdsDeleted: [], result: { value: "Success" } })];
      await expect(deleteOfficeAgentChats(APP, chatToken, ["a"])).rejects.toThrow();
      await expect(deleteOfficeAgentChats(APP, chatToken, ["a"])).rejects.toThrow("InternalError");
      expect(await deleteOfficeAgentChats(APP, chatToken, ["a"])).toEqual([]);
    });

    it("stays under M365_SAVE_HISTORY=1, and so do the ones that an earlier process left", async () => {
      const dir = mkdtempSync(join(tmpdir(), "office-agent-chats-"));
      vi.stubEnv("M365_SAVE_HISTORY", "1");
      try {
        const gone = new RuntimeLedger<string>(dir, 2147483647); // no such process
        gone.add({ session: "left-1", mode: "testapp", at: Date.now() });
        gone.stop();
        expect(await trackOfficeAgentChats([APP], { dir, getChatToken: async () => chatToken })).toBe(0);
        agent([{ pieces: ["ok"] }]);
        const s = new OfficeAgentSession(APP, { getToken: async () => "entra-token", getChatToken: async () => chatToken, deleteDelayMs: 1 });
        sessions.push(s);
        await turn(s, "hi", "auto");
        s.close();
        await officeAgentChatDeletionsSettled();
        expect(calls).toEqual([]);
        expect(readdirSync(dir)).toHaveLength(1);
      } finally {
        vi.unstubAllEnvs();
        resetOfficeAgentChatTracking();
        rmSync(dir, { recursive: true, force: true });
      }
    });

    it("is deleted at once when the conversation ends, and stays under saveHistory", async () => {
      agent([{ pieces: ["ok"] }, { pieces: ["ok"] }]);
      const s = session({ saveHistory: false, deleteDelayMs: 60_000, getChatToken: async () => chatToken });
      await turn(s, "hi", "auto");
      s.newConversation();
      await officeAgentChatDeletionsSettled();
      expect(calls.map((c) => c.body.conversationIdsToDelete)).toEqual([["server-conversation-1"]]);
      const kept = session({ saveHistory: true });
      await turn(kept, "hi", "auto");
      kept.close();
      await officeAgentChatDeletionsSettled();
      expect(calls).toHaveLength(1);
    });
  });
});
