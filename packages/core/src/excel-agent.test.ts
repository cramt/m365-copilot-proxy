import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { fakeAugLoop, fakeOfficeAgent, type FakeAugLoop } from "./augloop-server.fixture.js";
import { EXCEL_AGENT, EXCEL_CLIENT, EXCEL_EMPTY_WORKBOOK, EXCEL_MODELS, EXCEL_NO_FINANCE_TOOLS, EXCEL_NO_WORKBOOK, excelScriptResult } from "./excel-agent.js";
import { EXCEL_FLIGHTS } from "./excel-flights.js";
import { OfficeAgentSession, officeAgentChatSignal, officeAgentContractSignal, officeAgentEffort, officeAgentModelFor, resetOfficeAgentContracts } from "./office-agent.js";
import { METERED_BUDGETS, type MeteredBudget } from "./priority-access.js";

const excelModelFor = (model: string) => officeAgentModelFor(EXCEL_AGENT, model);

/** The start and the end of the script that describes the workbook, as the agent sent it on 2026-12-27. */
const SNAPSHOT_SCRIPT = "await Excel.run(async (context) => {\n  const MaxRows = 1000;\n  const snapshot = { sheets: [] };\n  snapshot.rulesCandidateCount = 0;\n\n  return JSON.stringify(snapshot);\n});";
/** A script as the model writes one to change cells. */
const EDIT_SCRIPT = "await Excel.run(async (context) => {\n  const sheet = context.workbook.worksheets.getItem('Sheet1');\n  sheet.getRange('A1:A5').values = [[1], [2], [3], [4], [5]];\n  await context.sync();\n});";
const args = (script: string) => JSON.stringify({ script, allowUnsafeApis: false, rollbackOnError: false });
const scriptResponse = (argumentsJson: string) => {
  const result = excelScriptResult(argumentsJson);
  if (typeof result === "string") throw new Error("a text, where JSON was expected");
  expect(result.contentType).toBe("application/json");
  return JSON.parse(result.content).scriptResponse;
};

describe("Excel's models", () => {
  it("names each as the `chat` backend names its models, and by the ID its turns send", () => {
    expect(excelModelFor("claude-opus-5.5")).toMatchObject({ selectedModel: "ClaudeSlot6", label: "Opus 5.5", listed: true });
    expect(excelModelFor("ClaudeSlot6").base).toBe("claude-opus-5.5");
    expect(excelModelFor("claude-sonnet-5.5")).toMatchObject({ selectedModel: "ClaudeSlot7", label: "Sonnet 5.5" });
    expect(excelModelFor("gpt-6.2-sol")).toMatchObject({ selectedModel: "Gpt5Slot9", label: "GPT-6.2 Sol" });
    expect(excelModelFor("claude-fable-5.1")).toMatchObject({ selectedModel: "ClaudeSlot8", credits: true });
    expect(excelModelFor("claude-fable-5.2")).toMatchObject({ selectedModel: "ClaudeSlot9", credits: true });
    expect(excelModelFor("auto").selectedModel).toBe("Auto");
    expect(excelModelFor("NotAModel123")).toMatchObject({ selectedModel: "NotAModel123", listed: false });
  });

  it("has four IDs the picker doesn't offer, and leaves them out of the contract's request but for their own turn", () => {
    expect(excelModelFor("gpt-6.1-sol")).toMatchObject({ selectedModel: "Gpt5Slot6", label: "GPT-6.1 Sol", listed: false });
    expect(excelModelFor("claude-opus-5")).toMatchObject({ selectedModel: "Opus5", label: "Opus 5", listed: false });
    expect(excelModelFor("gpt-5.6")).toMatchObject({ selectedModel: "GPT56", label: "GPT-5.6", listed: false });
    expect(excelModelFor("gpt-5.5")).toMatchObject({ selectedModel: "GPT55", label: "GPT-5.5", listed: false });
    expect(EXCEL_MODELS.filter((m) => !m.listed).map((m) => m.base)).toEqual(["gpt-6.1-sol", "claude-opus-5", "gpt-5.6", "gpt-5.5"]);
    const ids = (extra?: string) => officeAgentContractSignal(EXCEL_AGENT, "r1", extra ? excelModelFor(extra) : undefined).models.map((m: { modelId: string }) => m.modelId);
    expect(ids()).toEqual(["ClaudeSlot8", "ClaudeSlot9", "ClaudeSlot7", "ClaudeSlot6", "Gpt5Slot9"]);
    expect(ids("gpt-6.1-sol")).toEqual([...ids(), "Gpt5Slot6"]);
    expect(ids("claude-opus-5").at(-1)).toBe("Opus5");
  });

  it("names the allowance each entry's turns count on, and four of them by the keys that the session's flights name", () => {
    expect(Object.fromEntries(EXCEL_MODELS.map((m) => [m.base, m.budget]))).toEqual({
      "claude-fable-5.1": undefined,
      "claude-fable-5.2": undefined,
      "claude-sonnet-5.5": "excel-sonnet-5.5",
      "claude-opus-5.5": "excel-opus-5.5",
      "gpt-6.2-sol": "excel-gpt-6.2-sol",
      auto: undefined,
      "gpt-6.1-sol": "excel-gpt-6.1-sol",
      "claude-opus-5": "excel-opus",
      "gpt-5.6": undefined,
      "gpt-5.5": undefined,
    });
    // Each of Excel's allowances has a model, and Chathub's metering map has none of them.
    const excel = Object.entries(METERED_BUDGETS).filter(([, { app }]) => app === "excel");
    expect(excel.map(([b]) => b).sort()).toEqual(EXCEL_MODELS.flatMap((m) => m.budget ?? []).sort());
    for (const [budget, { daily, weekly, inMap }] of excel) {
      expect(inMap).toBe(false);
      // The session's flights name the keys of every allowance but the one that `Opus5` counts on.
      const { selectedModel } = EXCEL_MODELS.find((m) => m.budget === (budget as MeteredBudget))!;
      const named = EXCEL_FLIGHTS.includes(`Microsoft.Office.Excel.AugLoop.DailyMeteringUnit.${selectedModel}:${daily}`);
      expect(named).toBe(budget !== "excel-opus");
      expect(EXCEL_FLIGHTS.includes(`Microsoft.Office.Excel.AugLoop.WeeklyMeteringUnit.${selectedModel}:${weekly}`)).toBe(named);
    }
  });

  it("counts an ID outside the table on the allowance of the entry whose count the contract gave it", () => {
    expect(excelModelFor("Opus55").budget).toBe("excel-opus-5.5");
    expect(excelModelFor("anthropic-claude-sonnet-5-5").budget).toBe("excel-sonnet-5.5");
    expect(excelModelFor("gpt61sol").budget).toBe("excel-gpt-6.1-sol");
    for (const id of ["Opus48", "Opus45", "ClaudeOpus46", "ClaudeSlot1", "ClaudeSlot14"]) expect(excelModelFor(id).budget).toBe("excel-opus");
    for (const id of ["ClaudeSlot3", "ClaudeSlot5", "Gpt5Slot2", "GPT6-sol", "NotAModel123"]) expect(excelModelFor(id).budget).toBeUndefined();
  });

  it("gives each entry the turn size that it answered without the Chat mode, and none to the entries billed by credits", () => {
    expect(Object.fromEntries(EXCEL_MODELS.map((m) => [m.base, m.window]))).toEqual({
      "claude-fable-5.1": undefined,
      "claude-fable-5.2": undefined,
      "claude-sonnet-5.5": 620_000,
      "claude-opus-5.5": 620_000,
      "gpt-6.2-sol": 850_000,
      auto: 620_000,
      "gpt-6.1-sol": 850_000,
      "claude-opus-5": 620_000,
      "gpt-5.6": 850_000,
      "gpt-5.5": 850_000,
    });
  });

  it("sends the level `none` of three GPT entries as `low`, and no level of its own for any entry", () => {
    expect(EXCEL_MODELS.filter((m) => m.effort).map((m) => m.base)).toEqual([]);
    expect(EXCEL_MODELS.filter((m) => m.minEffort).map((m) => [m.base, m.minEffort])).toEqual([["gpt-6.2-sol", "low"], ["gpt-6.1-sol", "low"], ["gpt-5.5", "low"]]);
    expect(officeAgentEffort(excelModelFor("gpt-6.2-sol"), "none")).toBe("low");
    expect(officeAgentEffort(excelModelFor("gpt-6.2-sol"), undefined)).toBeUndefined();
    expect(officeAgentEffort(excelModelFor("gpt-5.6"), "none")).toBe("none");
  });

  it("has one entry per name and per ID, and marks the ones billed by credits", () => {
    expect(new Set(EXCEL_MODELS.map((m) => m.base)).size).toBe(EXCEL_MODELS.length);
    expect(new Set(EXCEL_MODELS.map((m) => m.selectedModel)).size).toBe(EXCEL_MODELS.length);
    expect(EXCEL_MODELS.filter((m) => m.credits).map((m) => m.base)).toEqual(["claude-fable-5.1", "claude-fable-5.2"]);
  });
});

describe("Excel's session", () => {
  it("sends the flights of Excel's session whose names have an AugLoop part, each once", () => {
    expect(EXCEL_FLIGHTS).toHaveLength(418);
    expect(new Set(EXCEL_FLIGHTS).size).toBe(EXCEL_FLIGHTS.length);
    expect(EXCEL_FLIGHTS.every((f) => /^[A-Za-z0-9.]+\.Aug[Ll]oop\.[^:;]+:[^;]*$/.test(f))).toBe(true);
    expect(EXCEL_CLIENT.flights).toBe(EXCEL_FLIGHTS);
  });

  it("has the flights that name each picker entry's model, and the one that the contract's billing answers depend on", () => {
    for (const [id, model] of [["ClaudeSlot6", "custom-substrate-anthropic-claude-opus-5-5"], ["ClaudeSlot7", "custom-substrate-anthropic-claude-sonnet-5-5"], ["ClaudeSlot8", "custom-substrate-anthropic-claude-fable-5-1"], ["ClaudeSlot9", "custom-substrate-anthropic-claude-fable-5-2"]]) {
      expect(EXCEL_FLIGHTS).toContain(`Microsoft.Office.Excel.FA000000124.AugLoop.OfficeAgent.OfficeAgent.${id}ModelId:${model}`);
    }
    expect(EXCEL_FLIGHTS).toContain("Microsoft.Office.Excel.AugLoop.OfficeAgent.OfficeAgent.Gpt5Slot9ModelId:custom-substrate-gpt-6.2-sol");
    expect(EXCEL_FLIGHTS).toContain("Microsoft.Office.Excel.AugLoop.OfficeAgent.OfficeAgent.Gpt5Slot6ModelId:custom-substrate-gpt-61-sol");
    expect(EXCEL_FLIGHTS).toContain("Microsoft.Office.AugLoop.EnableDayBreakConsumption:True");
    expect(EXCEL_FLIGHTS).toContain("Microsoft.Office.Excel.AugLoop.EnableModelMetering:True");
  });

  it("names Excel's editor as its client, and activates the OfficeAgent annotations", () => {
    expect(EXCEL_CLIENT).toMatchObject({ appName: "Excel", origin: "https://excel.officeapps.live.com" });
    expect(EXCEL_CLIENT.annotations).toHaveLength(6);
    expect(EXCEL_CLIENT.annotations.every((a) => a.startsWith("AugLoop_OfficeAgent_"))).toBe(true);
    expect(EXCEL_CLIENT.apologies).toEqual(["AugLoop_OfficeAgent_OfficeAgentAnnotation"]);
  });
});

describe("Excel's turns", () => {
  it("go, in the pane's Chat mode, with what the pane sends there (Excel's surface, the read-only mode, its metadata without a workbook, no document) and the workflow's `isConversationHandoff`, which Excel's pane leaves out", () => {
    const body = officeAgentChatSignal(EXCEL_AGENT, { query: "hello", selectedModel: "ClaudeSlot6", requestId: "r1", clientConversationId: "c1", conversationId: "" });
    expect(body.content.messageAnnotations[0].messageAnnotationMetadata).toEqual({
      app: "Excel",
      selectedModel: "ClaudeSlot6",
      clientSurface: "copilot-sdx",
      inferenceMode: "standard",
      webSearch: true,
      enterpriseSearch: false,
      isAgentInChatMode: true,
      interactionMode: "app_read_only",
      source: ["keyboard"],
      clientFeatures: ["ChainOfActionsSegmentV1", "ChainOfActionsSearchDetailsV1", "ReviewingChanges"],
      isConversationHandoff: false,
    });
    expect(body.capabilities).toEqual({ skills: [], connectors: [], plugins: [] });
    expect(body.content.includeCustomSkills).toBe(false);
    expect(body.appMetadata).toEqual({ excel: { installedAddIns: [], registeredFormulas: [], changeHistoryEnabled: true, skillsMenuLabel: "Manage plugins & skills", financeAgentClientTools: { tools: [] } } });
    expect(JSON.stringify(body)).not.toMatch(/FileUrl|xMetadata|SensitivityLabel|activeDocumentMetadata|provisionedFileMetadata|webUrl/i);
  });

  it("are sent without the pane's Chat mode on every entry, and on an ID that the table doesn't have", () => {
    expect(EXCEL_MODELS.filter((m) => m.chatMode !== false)).toEqual([]);
    for (const id of ["NotAModel123", "Opus48", "anthropic-claude-sonnet-5-5"]) expect(excelModelFor(id).chatMode).toBe(false);
    const body = officeAgentChatSignal(EXCEL_AGENT, { query: "hello", selectedModel: "ClaudeSlot6", requestId: "r1", clientConversationId: "c1", conversationId: "", chatMode: false });
    const context = body.content.messageAnnotations[0].messageAnnotationMetadata;
    expect(context.isAgentInChatMode).toBe(false);
    expect("interactionMode" in context).toBe(false);
    expect(body.isAgentInChatMode).toBe(false);
    // The list of finance tools goes in either mode: without it the agent asked the client for one.
    expect(body.appMetadata.excel.financeAgentClientTools).toEqual({ tools: [] });
  });

  it("ask the contract about the pane's entries as the pane names them: by their model IDs, without Auto (the pane's ask named its conversation too)", () => {
    const contract = officeAgentContractSignal(EXCEL_AGENT, "r1");
    expect(contract.appName).toBe("excel");
    expect(contract.models).toHaveLength(5);
    expect(contract.models[2]).toEqual({ modelId: "ClaudeSlot7", displayName: "Sonnet 5.5", buttonLabel: "Sonnet 5.5", family: "Claude", availabilityState: "available", isDefault: false });
    expect(contract.models.some((m: object) => "entryId" in m || "defaultReasoningLevel" in m)).toBe(false);
  });

  it("answer the script that describes the workbook with an empty workbook", () => {
    expect(scriptResponse(args(SNAPSHOT_SCRIPT))).toEqual({ result: JSON.stringify(EXCEL_EMPTY_WORKBOOK), resultType: "success" });
    expect(JSON.parse(scriptResponse(args(SNAPSHOT_SCRIPT)).result)).toEqual({
      activeCell: "Sheet1!A1",
      selectedRanges: "Sheet1!A1",
      activeSheet: "Sheet1",
      sheets: [{ name: "Sheet1", tables: [], charts: [] }],
      dashboardCount: 0,
      dashboards: [],
      rulesCandidateCount: 0,
    });
  });

  it("answer any other script with a failed run that says that no workbook is open, and run none", () => {
    expect(scriptResponse(args(EDIT_SCRIPT))).toEqual({ result: EXCEL_NO_WORKBOOK, resultType: "error" });
    expect(EXCEL_NO_WORKBOOK).toMatch(/no workbook is open/);
    // Arguments without a script get the same answer.
    expect(scriptResponse("{}")).toEqual({ result: EXCEL_NO_WORKBOOK, resultType: "error" });
    expect(scriptResponse("not JSON")).toEqual({ result: EXCEL_NO_WORKBOOK, resultType: "error" });
    expect(scriptResponse(JSON.stringify({ script: 5 }))).toEqual({ result: EXCEL_NO_WORKBOOK, resultType: "error" });
    // A script that has the description's last statement elsewhere is a script that the model wrote.
    expect(scriptResponse(args("await Excel.run(async (context) => {\n  if (!context) return JSON.stringify(snapshot);\n  sheet.getRange('A1').values = [[1]];\n  await context.sync();\n});")).resultType).toBe("error");
  });

  it("have an answer for the two functions that the agent was seen to ask for", () => {
    expect(Object.keys(EXCEL_AGENT.functions).sort()).toEqual(["excel.executeScript", "finance_agent_client.discover_capabilities"]);
    expect(EXCEL_AGENT.functions["excel.executeScript"]).toBe(excelScriptResult);
    expect(EXCEL_AGENT.functions["finance_agent_client.discover_capabilities"]).toBe(EXCEL_NO_FINANCE_TOOLS);
  });

  it("name Excel's history as its history pane does", () => {
    expect(EXCEL_AGENT.history).toEqual({ source: "excel", productThreadType: "Excel", scenario: "ExcelSidepaneWorkCopilot" });
  });

  describe("against the agent", () => {
    let fake: FakeAugLoop;
    let session: OfficeAgentSession;
    beforeEach(async () => {
      fake = await fakeAugLoop();
      process.env.M365_AUGLOOP_URL = fake.url;
      resetOfficeAgentContracts();
      session = new OfficeAgentSession(EXCEL_AGENT, { getToken: async () => "entra-token", saveHistory: true });
    });
    // M365_AUGLOOP_URL stays: nothing that a test leaves running may reach the real service.
    afterEach(async () => {
      session.close();
      await fake.close();
    });

    it("run on Excel's session with Excel's model ID, and the workbook's description gets the empty workbook, as JSON", async () => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["Hello."] }], {}, { namespace: "excel", functionName: "executeScript", argumentsJson: args(SNAPSHOT_SCRIPT) });
      const stream = await session.run("hi", "gpt-6.2-sol");
      let text = "";
      for await (const delta of stream) text += delta;
      expect(text).toBe("Hello.");
      expect(stream.contentOrigin).toBe("Excel/Gpt5Slot9");
      expect(fake.of("SessionInitMessage")[0].clientMetadata).toMatchObject({ appName: "Excel", appVersion: EXCEL_CLIENT.appVersion });
      const context = state.chats[0].content.messageAnnotations[0].messageAnnotationMetadata;
      expect(context).toMatchObject({ app: "Excel", selectedModel: "Gpt5Slot9" });
      expect("reasoningEffort" in context).toBe(false);
      expect(state.functionResults[0].content.items).toEqual([{ contentType: "application/json", content: JSON.stringify({ scriptResponse: { result: JSON.stringify(EXCEL_EMPTY_WORKBOOK), resultType: "success" } }) }]);
      expect(fake.signals("AugLoop_OfficeAgent_OfficeAgentGetUserPermissionsSignal")[0].xMetadata).toEqual({ agentId: "Excel" });
      expect(state.contracts[0]).toMatchObject({ appName: "excel" });
    });

    it("answer a script that the model wrote with the failed run, and the turn goes on to its reply", async () => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["I couldn't update the workbook."] }], {}, { namespace: "excel", functionName: "executeScript", argumentsJson: args(EDIT_SCRIPT) });
      const stream = await session.run("fill A1 to A5", "auto");
      let text = "";
      for await (const delta of stream) text += delta;
      expect(text).toBe("I couldn't update the workbook.");
      expect(state.functionResults[0].content.items).toEqual([{ contentType: "application/json", content: JSON.stringify({ scriptResponse: { result: EXCEL_NO_WORKBOOK, resultType: "error" } }) }]);
    });

    it("answer the agent's ask for the client's finance tools with none", async () => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["ok"] }], {}, { namespace: "finance_agent_client", functionName: "discover_capabilities" });
      const stream = await session.run("hi", "auto");
      for await (const _ of stream) { /* drain */ }
      expect(state.functionResults[0].content.items).toEqual([{ contentType: "application/json", content: '{"tools":[]}' }]);
      // The same list goes with every turn.
      expect(state.chats[0].appMetadata.excel.financeAgentClientTools).toEqual({ tools: [] });
    });

    it("answer a function the table doesn't have by saying that no document is open", async () => {
      const state = fakeOfficeAgent(fake, [{ pieces: ["ok"] }], {}, { namespace: "excel", functionName: "setRevisionFoils" });
      const stream = await session.run("hi", "auto");
      for await (const _ of stream) { /* drain */ }
      expect(state.functionResults[0].content.items).toEqual([{ contentType: "text/plain", content: "There is no document open here, so excel.setRevisionFoils has nothing to return." }]);
    });
  });
});
