import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { fakeAugLoop, fakeOfficeAgent, type FakeAugLoop, type FakeTurn } from "./augloop-server.fixture.js";
import {
  OFFICE_AGENT_ANNOTATIONS,
  OFFICE_AGENT_APOLOGIES,
  OfficeAgentSession,
  adjustmentResult,
  officeAgentChatSignal,
  officeAgentEffort,
  officeAgentModelFor,
  parseThought,
  resetOfficeAgentEfforts,
  restOfMessage,
  resultOfStatus,
  type OfficeAgentApp,
  type OfficeAgentSessionOptions,
} from "./office-agent.js";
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
  context: { clientSurface: "testapp-user", interactionMode: "chat_only", clientFeatures: ["FeatureOne", "FeatureTwo"] },
  functions: { "testapp.read_document": "<empty-document/>" },
};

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

describe("signals", () => {
  const base = { query: "hello", selectedModel: "Opus55", requestId: "r1", clientConversationId: "c1" };

  it("officeAgentChatSignal: the app's own values, the model, no document, no search of the user's files", () => {
    const body = officeAgentChatSignal(APP, { ...base, conversationId: "" });
    expect(body).toMatchObject({ conversationId: "", clientConversationId: "c1", requestId: "r1", isNewConversation: true, isAgentInChatMode: true });
    expect(body.capabilities).toEqual({ skills: [], connectors: [], plugins: [], "vertical-app": [] });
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

  it("officeAgentChatSignal: a later turn names the server's conversation, and a level when there is one", () => {
    const body = officeAgentChatSignal(APP, { ...base, conversationId: "server-1", effort: "high", webSearch: false });
    expect(body).toMatchObject({ conversationId: "server-1", isNewConversation: false });
    expect(body.content.messageAnnotations[0].messageAnnotationMetadata).toMatchObject({ reasoningEffort: "high", webSearch: false });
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
});

describe("OfficeAgentSession", () => {
  let fake: FakeAugLoop;
  let sessions: OfficeAgentSession[] = [];
  const session = (options: OfficeAgentSessionOptions = {}) => {
    const s = new OfficeAgentSession(APP, { getToken: async () => "entra-token", ...options });
    sessions.push(s);
    return s;
  };
  const agent = (turns: FakeTurn[]) => fakeOfficeAgent(fake, turns);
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
    resetOfficeAgentEfforts();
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

  it("asks the account's permissions once, before the first turn", async () => {
    agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
    const s = session();
    await turn(s, "first", "claude-opus-5.5");
    await turn(s, "second", "claude-opus-5.5");
    expect(fake.signals(`${AGENT}OfficeAgentGetUserPermissionsSignal`)).toEqual([expect.objectContaining({ xMetadata: { agentId: "TestApp" } })]);
    const order = fake.of("SyncMessage").map((m) => m.ops[0].parentPath[1].replace(AGENT, ""));
    expect(order.indexOf("OfficeAgentGetUserPermissionsSignal")).toBeLessThan(order.indexOf("OfficeAgentSignal"));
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

  it("an ID the picker hasn't got is sent as it is", async () => {
    const state = agent([{ pieces: ["ok"] }]);
    await turn(session(), "hi", "NotAModel123");
    expect(context(state.chats[0]).selectedModel).toBe("NotAModel123");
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
      const s = new Logged(APP, { getToken: async () => "entra-token" });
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

  it("keeps its session open through a turn of more than 10 minutes, and lets it close 10 minutes after the turn", async () => {
    const state = agent([{ completed: null }]);
    const s = session();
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
});
