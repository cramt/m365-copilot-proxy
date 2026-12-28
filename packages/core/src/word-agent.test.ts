import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { fakeAugLoop, fakeOfficeAgent, type FakeAugLoop } from "./augloop-server.fixture.js";
import { OfficeAgentSession, officeAgentChatSignal, officeAgentContractSignal, officeAgentModelFor, resetOfficeAgentContracts } from "./office-agent.js";
import { METERED_BUDGETS, type MeteredBudget } from "./priority-access.js";
import { WORD_AGENT, WORD_CLIENT, WORD_EMPTY_DOCUMENT_HTML, WORD_FLIGHTS, WORD_MODELS } from "./word-agent.js";

const wordModelFor = (model: string) => officeAgentModelFor(WORD_AGENT, model);

describe("Word's models", () => {
  it("names each as the `chat` backend names its models, and by the ID its turns send", () => {
    expect(wordModelFor("claude-opus-5.5")).toMatchObject({ selectedModel: "Opus55", label: "Opus 5.5" });
    expect(wordModelFor("Opus55").base).toBe("claude-opus-5.5");
    expect(wordModelFor("claude-sonnet-5.5")).toMatchObject({ selectedModel: "anthropic-claude-sonnet-5-5", window: 620_000 });
    expect(wordModelFor("gpt-6.2-sol")).toMatchObject({ selectedModel: "Gpt5Slot12", effort: "medium", minEffort: "low" });
    expect(wordModelFor("gpt-6.1-sol")).toMatchObject({ selectedModel: "GPT6-sol", effort: "low", buttonLabel: "GPT-6 Sol" });
    expect(wordModelFor("auto").selectedModel).toBe("Auto");
    expect(wordModelFor("NotAModel123")).toMatchObject({ selectedModel: "NotAModel123", listed: false });
  });

  it("has four IDs the picker doesn't offer, and leaves them out of the contract's request but for their own turn", () => {
    expect(wordModelFor("claude-opus-5")).toMatchObject({ selectedModel: "Opus5", label: "Opus 5", listed: false, window: 620_000 });
    expect(wordModelFor("opus5").base).toBe("claude-opus-5");
    expect(wordModelFor("claude-opus-4.8")).toMatchObject({ selectedModel: "Opus48", label: "Opus 4.8", listed: false, window: 620_000 });
    expect(wordModelFor("Opus48").base).toBe("claude-opus-4.8");
    expect(wordModelFor("gpt-5.6")).toMatchObject({ selectedModel: "GPT56", label: "GPT-5.6", listed: false, window: 850_000 });
    expect(wordModelFor("GPT56").base).toBe("gpt-5.6");
    // This one doesn't take the level `none`.
    expect(wordModelFor("gpt-5.5")).toMatchObject({ selectedModel: "GPT55", label: "GPT-5.5", minEffort: "low", listed: false, window: 850_000 });
    expect(wordModelFor("GPT55").base).toBe("gpt-5.5");
    expect(WORD_MODELS.filter((m) => !m.listed).map((m) => m.base)).toEqual(["claude-opus-5", "claude-opus-4.8", "gpt-5.6", "gpt-5.5"]);
    // An ID the table doesn't have goes as it is.
    expect(wordModelFor("gpt61sol")).toMatchObject({ base: "gpt61sol", selectedModel: "gpt61sol", listed: false });
    const ids = (extra?: string) => officeAgentContractSignal(WORD_AGENT, "r1", extra ? wordModelFor(extra) : undefined).models.map((m: { modelId: string }) => m.modelId);
    expect(ids()).toEqual(WORD_MODELS.filter((m) => m.listed && m.selectedModel !== "Auto").map((m) => m.selectedModel));
    expect(ids()).not.toContain("Opus5");
    expect(ids("claude-opus-5")).toEqual([...ids(), "Opus5"]);
    expect(ids("gpt-5.5").at(-1)).toBe("GPT55");
  });

  it("names the allowance each entry's turns count on, and none for the ones that count on nothing", () => {
    expect(Object.fromEntries(WORD_MODELS.map((m) => [m.base, m.budget]))).toEqual({
      "claude-sonnet-5.5": "word-sonnet-5.5",
      "claude-opus-5.5": "word-opus-5.5",
      "claude-fable-5.2": undefined,
      "gpt-6.2-sol": "word-gpt-6.2-sol",
      "gpt-6.2-astra": "word-gpt-6.2-astra",
      "gpt-6.3-astra": "word-gpt-6.3-astra",
      "gpt-6.1-sol": undefined,
      auto: undefined,
      "claude-opus-5": "word-opus",
      "claude-opus-4.8": "word-opus",
      "gpt-5.6": undefined,
      "gpt-5.5": undefined,
    });
    // IDs the table doesn't have, by what the contract says of them.
    expect(wordModelFor("gpt61sol").budget).toBe("word-gpt-6.1-sol");
    expect(wordModelFor("Sonnet55").budget).toBe("word-sonnet-5.5");
    expect(wordModelFor("Opus47").budget).toBe("word-opus");
    expect(wordModelFor("NotAModel123").budget).toBeUndefined();
    // Every allowance of Word's has a model, but GPT-6.3 Supernova's, whose ID isn't known.
    const named = new Set([...WORD_MODELS.map((m) => m.budget), ...Object.values(WORD_AGENT.otherBudgets!)]);
    expect(Object.entries(METERED_BUDGETS).filter(([b, { app }]) => app === "word" && !named.has(b as MeteredBudget)).map(([b]) => b)).toEqual(["word-gpt-6.3-supernova"]);
  });

  it("sends Auto, the GPT entries and Opus 4.8's without the pane's Chat mode, and the other Claude entries in it", () => {
    expect(WORD_MODELS.filter((m) => m.chatMode === false).map((m) => m.base)).toEqual(["gpt-6.2-sol", "gpt-6.2-astra", "gpt-6.3-astra", "gpt-6.1-sol", "auto", "claude-opus-4.8", "gpt-5.6", "gpt-5.5"]);
    expect(WORD_MODELS.filter((m) => m.chatMode !== false).map((m) => m.base)).toEqual(["claude-sonnet-5.5", "claude-opus-5.5", "claude-fable-5.2", "claude-opus-5"]);
    // An ID the table doesn't have goes as the first entry on its allowance.
    expect(wordModelFor("Opus47").chatMode).toBeUndefined();
    const sol = officeAgentChatSignal(WORD_AGENT, { query: "q", selectedModel: "GPT6-sol", requestId: "r", clientConversationId: "c", conversationId: "", chatMode: wordModelFor("gpt-6.1-sol").chatMode });
    expect(sol.content.messageAnnotations[0].messageAnnotationMetadata.interactionMode).toBeUndefined();
    expect(sol.isAgentInChatMode).toBe(false);
  });

  it("has one entry per name and per ID, and marks the ones billed by credits", () => {
    expect(new Set(WORD_MODELS.map((m) => m.base)).size).toBe(WORD_MODELS.length);
    expect(new Set(WORD_MODELS.map((m) => m.selectedModel)).size).toBe(WORD_MODELS.length);
    expect(WORD_MODELS.filter((m) => m.credits).map((m) => m.base)).toEqual(["claude-fable-5.2", "gpt-6.2-astra", "gpt-6.3-astra"]);
  });
});

describe("Word's session", () => {
  it("sends the session's flights as Word's session sent them, but for the two that turn GPT-6 Sol on", () => {
    expect(WORD_FLIGHTS.every((f) => /^[A-Za-z0-9.]+::?(True|False)$/.test(f))).toBe(true);
    expect(new Set(WORD_FLIGHTS).size).toBe(WORD_FLIGHTS.length);
    const changed = WORD_FLIGHTS.filter((f, i) => WORD_CLIENT.flights[i] !== f);
    expect(changed).toEqual([
      "Microsoft.Office.WordOnline.Augloop.OfficeAgent.AgentRuntime.Gpt6SolModelAlias:False",
      "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableGpt6Sol:False",
    ]);
    expect(WORD_CLIENT.flights).toHaveLength(WORD_FLIGHTS.length);
    expect(WORD_CLIENT.flights).toContain("Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableGpt6Sol:True");
    expect(WORD_CLIENT.flights).toContain("Microsoft.Office.WordOnline.Augloop.OfficeAgent.AgentRuntime.Gpt6SolModelAlias:True");
  });

  it("names Word's editor as its client, and activates the OfficeAgent annotations", () => {
    expect(WORD_CLIENT).toMatchObject({ appName: "Word", origin: "https://word-edit.officeapps.live.com" });
    expect(WORD_CLIENT.annotations).toHaveLength(6);
    expect(WORD_CLIENT.annotations.every((a) => a.startsWith("AugLoop_OfficeAgent_"))).toBe(true);
    expect(WORD_CLIENT.apologies).toEqual(["AugLoop_OfficeAgent_OfficeAgentAnnotation"]);
  });
});

describe("Word's turns", () => {
  it("go, for an entry sent in the pane's Chat mode, as the pane sends them there: Word's surface, the read-only mode, no document and no label", () => {
    const body = officeAgentChatSignal(WORD_AGENT, { query: "hello", selectedModel: "Opus55", requestId: "r1", clientConversationId: "c1", conversationId: "" });
    expect(body.content.messageAnnotations[0].messageAnnotationMetadata).toEqual({
      app: "Word",
      selectedModel: "Opus55",
      clientSurface: "word-user",
      inferenceMode: "standard",
      webSearch: true,
      enterpriseSearch: false,
      isAgentInChatMode: true,
      interactionMode: "app_read_only",
      source: ["keyboard"],
      clientFeatures: ["ChainOfActionsSegmentV1", "ChainOfActionsSearchDetailsV1", "ReviewingChanges"],
      isConversationHandoff: false,
    });
    expect(body.capabilities).toEqual({ skills: [], connectors: [], plugins: [], "vertical-app": [] });
    expect(JSON.stringify(body)).not.toMatch(/FileUrl|xMetadata|SensitivityLabel/i);
  });

  it("ask the contract as the pane does: Word's entries, without Auto", () => {
    const contract = officeAgentContractSignal(WORD_AGENT, "r1");
    expect(contract.appName).toBe("word");
    expect(contract.models.map((m: { modelId: string }) => m.modelId)).toEqual(["anthropic-claude-sonnet-5-5", "Opus55", "ClaudeSlot13", "Gpt5Slot12", "Gpt5Slot13", "Gpt5Slot14", "GPT6-sol"]);
    expect(contract.models.find((m: { modelId: string }) => m.modelId === "GPT6-sol")).toMatchObject({ entryId: "GPT6-sol:low", displayName: "GPT-6.1 Sol", buttonLabel: "GPT-6 Sol", defaultReasoningLevel: "low" });
  });

  it("answer the agent's read of the open document with an empty one, without a document's properties", () => {
    expect(WORD_AGENT.functions).toEqual({ "word.get_active_document_html": WORD_EMPTY_DOCUMENT_HTML });
    expect(WORD_EMPTY_DOCUMENT_HTML).toMatch(/^<html><head><word-document-view page-count="1">/);
    expect(WORD_EMPTY_DOCUMENT_HTML).not.toMatch(/author|creator|lastModifiedBy|title/i);
  });

  it("name Word's history as its history pane does", () => {
    expect(WORD_AGENT.history).toEqual({ source: "word", productThreadType: "Word", scenario: "WordSidepaneWorkCopilot" });
  });

  describe("against the agent", () => {
    let fake: FakeAugLoop;
    let session: OfficeAgentSession;
    beforeEach(async () => {
      fake = await fakeAugLoop();
      process.env.M365_AUGLOOP_URL = fake.url;
      resetOfficeAgentContracts();
      session = new OfficeAgentSession(WORD_AGENT, { getToken: async () => "entra-token", saveHistory: true });
    });
    // M365_AUGLOOP_URL stays: nothing that a test leaves running may reach the real service.
    afterEach(async () => {
      session.close();
      await fake.close();
    });

    it("run on Word's session with Word's model ID and its level, and the document read gets the empty document", async () => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["Hello."] }], {}, { namespace: "word", functionName: "get_active_document_html" });
      const stream = await session.run("hi", "gpt-6.2-sol");
      let text = "";
      for await (const delta of stream) text += delta;
      expect(text).toBe("Hello.");
      expect(stream.contentOrigin).toBe("Word/Gpt5Slot12");
      expect(fake.of("SessionInitMessage")[0].clientMetadata).toMatchObject({ appName: "Word", appVersion: WORD_CLIENT.appVersion });
      expect(state.chats[0].content.messageAnnotations[0].messageAnnotationMetadata).toMatchObject({ app: "Word", selectedModel: "Gpt5Slot12", reasoningEffort: "medium" });
      expect(state.functionResults[0].content.items).toEqual([{ contentType: "text/plain", content: WORD_EMPTY_DOCUMENT_HTML }]);
      expect(fake.signals("AugLoop_OfficeAgent_OfficeAgentGetUserPermissionsSignal")[0].xMetadata).toEqual({ agentId: "Word" });
    });

    it("answer a function the table doesn't have by saying that no document is open", async () => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["ok"] }], {}, { namespace: "word", functionName: "get_selection" });
      const stream = await session.run("hi", "auto");
      for await (const _ of stream) { /* drain */ }
      expect(state.functionResults[0].content.items[0].content).toBe("There is no document open here, so word.get_selection has nothing to return.");
    });
  });
});
