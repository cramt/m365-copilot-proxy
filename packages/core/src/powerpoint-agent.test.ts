import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, posix } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { FAKE_POWERPOINT_PHRASES, fakeAugLoop, fakePowerPointAgent, type FakeAugLoop, type FakePowerPointTurn } from "./augloop-server.fixture.js";
import { EXCEL_AGENT } from "./excel-agent.js";
import { allowancesLeft, resetMetering } from "./metering.js";
import {
  OFFICE_AGENT_MODEL_ADJUSTED,
  OFFICE_AGENT_WORKFLOW,
  OfficeAgentSession,
  officeAgentChatDeletionsSettled,
  officeAgentContractSignal,
  officeAgentHistoryList,
  officeAgentModelFor,
  officeAgentRefuses,
  officeAgentUsedUp,
  officeAgentWorkflowOf,
  readOfficeAgentContract,
  resetOfficeAgentContracts,
  resetOfficeAgentEfforts,
  resultOfStatus,
  type OfficeAgentApp,
  type OfficeAgentSessionOptions,
  type OfficeAgentWorkflow,
} from "./office-agent.js";
import {
  POWERPOINT_AGENT,
  POWERPOINT_BLANK_PARTS,
  POWERPOINT_CLIENT,
  POWERPOINT_MODELS,
  POWERPOINT_WORKFLOW,
  crc32,
  powerPointChatSignal,
  powerPointHistoryDocumentId,
  powerPointPartKey,
  powerPointQuestionsText,
  resultOfPowerPointStatus,
} from "./powerpoint-agent.js";
import { POWERPOINT_FLIGHTS } from "./powerpoint-flights.js";
import { METERED_BUDGETS, resetPriorityAccessState } from "./priority-access.js";
import { parseEvents } from "./turn-budget.js";
import { WORD_AGENT } from "./word-agent.js";

const POWERPOINT = "AugLoop_PptAgentExperimental_PptAgentExperimental";
const CHAT_SIGNAL = `${POWERPOINT}Signal`;
const OUTPUT = `${POWERPOINT}OutputAnnotation`;
const EDIT = `${POWERPOINT}OutputAnnotationV1`;
const PERMISSION_SIGNAL = `${POWERPOINT}CheckPermissionSignal`;
const CONTRACT_SIGNAL = `${POWERPOINT}GetModelContractSignal`;
const CONTRACT = `${POWERPOINT}GetModelContractAnnotation`;
const PLAIN_SIGNAL = ["AugLoop_Signals_Signal"];
/** The mark that begins each step of the agent's chain of thought. */
const STEP = "<|im_sep|>";

const powerPointModelFor = (model: string) => officeAgentModelFor(POWERPOINT_AGENT, model);
/** The keys of the blank presentation's parts, in the order of the parts. */
const PART_KEYS = POWERPOINT_BLANK_PARTS.map((part) => part.key);
const textOf = (part: { bytes: Uint8Array }) => Buffer.from(part.bytes).toString("utf8");
/** Every key of an object and of the objects in it. */
const keysIn = (value: unknown): string[] =>
  value && typeof value === "object" ? Object.entries(value).flatMap(([key, inner]) => [...(Array.isArray(value) ? [] : [key]), ...keysIn(inner)]) : [];

/** A question as the agent asked one: whether to keep the open presentation's style, with two options. */
const STYLE_QUESTION = {
  id: "question-1",
  questionText: "Should the new slides keep the style of the open presentation?",
  options: [
    { label: "Keep the style", description: "Use the theme that the presentation has.", value: "keep", recommended: true },
    { label: "A new style", description: "Choose colors and fonts anew.", value: "new" },
  ],
  multiSelect: false,
  type: "select",
};
const STYLE_QUESTION_TEXT = "Should the new slides keep the style of the open presentation?\n- Keep the style (recommended): Use the theme that the presentation has.\n- A new style: Choose colors and fonts anew.";

describe("PowerPoint's models", () => {
  it("names each as the `chat` backend names its models, and by the ID its turns send", () => {
    expect(POWERPOINT_MODELS.map((m) => [m.base, m.selectedModel])).toEqual([
      ["claude-sonnet-5.5", "Sonnet55"],
      ["claude-sonnet-5.6", "Sonnet56"],
      ["claude-opus-5.5", "Opus55Med"],
      ["gpt-6.2-sol", "Gpt62Sol"],
      ["auto", "Auto"],
      ["gpt-6.2-astra", "Gpt62"],
      ["gpt-6.3-astra", "Gpt63"],
    ]);
    expect(powerPointModelFor("claude-opus-5.5")).toMatchObject({ selectedModel: "Opus55Med", label: "Opus 5.5" });
    expect(powerPointModelFor("Opus55Med").base).toBe("claude-opus-5.5");
    expect(powerPointModelFor("auto").selectedModel).toBe("Auto");
    // An ID that the table doesn't have goes as it is, in the mode of Auto's turns.
    expect(powerPointModelFor("NotAModel123")).toMatchObject({ base: "NotAModel123", selectedModel: "NotAModel123", listed: false, chatMode: false });
  });

  it("has one entry per name and per ID, and offers none of the two entries billed by credits", () => {
    expect(new Set(POWERPOINT_MODELS.map((m) => m.base)).size).toBe(POWERPOINT_MODELS.length);
    expect(new Set(POWERPOINT_MODELS.map((m) => m.selectedModel)).size).toBe(POWERPOINT_MODELS.length);
    const billed = POWERPOINT_MODELS.filter((m) => m.credits);
    expect(billed).toHaveLength(2);
    expect(billed.filter((m) => m.listed)).toEqual([]);
  });

  it("asks the contract about the picker's entries by their model IDs alone, without Auto, and about a turn's own entry that the picker hasn't got", () => {
    const listed = POWERPOINT_MODELS.filter((m) => m.listed && m.selectedModel !== "Auto");
    const contract = officeAgentContractSignal(POWERPOINT_AGENT, "r1");
    expect(contract).toMatchObject({ appName: "powerpoint", requestId: "r1" });
    expect(contract.models).toEqual(listed.map((m) => ({ modelId: m.selectedModel, displayName: m.label, buttonLabel: m.label, family: m.family, availabilityState: "available", isDefault: false })));
    expect(contract.models.some((m: object) => "entryId" in m || "defaultReasoningLevel" in m)).toBe(false);
    const [billed] = POWERPOINT_MODELS.filter((m) => m.credits);
    const own = officeAgentContractSignal(POWERPOINT_AGENT, "r2", billed);
    expect(own.models.map((m: { modelId: string }) => m.modelId)).toEqual([...listed.map((m) => m.selectedModel), billed!.selectedModel]);
  });

  it("names the allowance that the turns of two entries count on, by keys of the proxy: no flight of the session names a metering unit", () => {
    expect(Object.fromEntries(POWERPOINT_MODELS.map((m) => [m.base, m.budget]))).toEqual({
      "claude-sonnet-5.5": "powerpoint-sonnet-5.5",
      "claude-sonnet-5.6": undefined,
      "claude-opus-5.5": "powerpoint-opus-5.5",
      "gpt-6.2-sol": undefined,
      auto: undefined,
      "gpt-6.2-astra": undefined,
      "gpt-6.3-astra": undefined,
    });
    // Each of PowerPoint's allowances has a model, and the metering map that a turn on the `chat` backend brings has no key of one.
    const allowances = Object.entries(METERED_BUDGETS).filter(([, { app }]) => app === "ppt");
    expect(allowances.map(([budget]) => budget).sort()).toEqual(POWERPOINT_MODELS.flatMap((m) => m.budget ?? []).sort());
    for (const [budget, { daily, weekly, usageKey, inMap }] of allowances) {
      expect(inMap, budget).toBe(false);
      expect([daily.endsWith("DailyPowerPoint"), weekly.endsWith("WeeklyPowerPoint"), usageKey.startsWith("powerpoint_")], budget).toEqual([true, true, true]);
    }
    expect(POWERPOINT_FLIGHTS.filter((flight) => flight.includes("MeteringUnit"))).toEqual([]);
    // An ID that the table doesn't have counts on no allowance.
    expect(powerPointModelFor("NotAModel123").budget).toBeUndefined();
  });
});

describe("PowerPoint's session", () => {
  it("is opened under the name and the origin of PowerPoint for the web, with 754 flights", () => {
    expect(POWERPOINT_CLIENT).toMatchObject({ appName: "PowerPoint", origin: "https://powerpoint.officeapps.live.com" });
    expect(POWERPOINT_FLIGHTS).toHaveLength(754);
  });

  it("sends each flight once, the two among them that are named after the server's conversation ID and the chat's reference in the history", () => {
    // A flight is `name:value`, and the session init joins them with `;`.
    const names = POWERPOINT_FLIGHTS.map((flight) => flight.split(":")[0]);
    expect(new Set(names).size).toBe(names.length);
    expect(POWERPOINT_FLIGHTS.filter((flight) => flight.includes(";"))).toEqual([]);
    expect(POWERPOINT_FLIGHTS).toContain("Microsoft.Office.PowerPointOnline.Augloop.EnablePptAgentV2ConversationPrefix:True");
    expect(POWERPOINT_FLIGHTS).toContain("Microsoft.Office.PowerPointOnline.Augloop.EnableServerConversationId:True");
    expect(POWERPOINT_CLIENT.flights).toBe(POWERPOINT_FLIGHTS);
  });

  it("has no flight whose value is an identifier or an address", () => {
    expect(POWERPOINT_FLIGHTS.filter((flight) => /[0-9a-f]{8}-?[0-9a-f]{4}|@|https?:/i.test(flight.slice(flight.indexOf(":") + 1)))).toEqual([]);
  });

  it("runs on its own workflow, which keeps a conversation in its session; Word's pane and Excel's pane run on the OfficeAgent workflow", () => {
    expect(officeAgentWorkflowOf(POWERPOINT_AGENT)).toBe(POWERPOINT_WORKFLOW);
    expect(officeAgentWorkflowOf(WORD_AGENT)).toBe(OFFICE_AGENT_WORKFLOW);
    expect(officeAgentWorkflowOf(EXCEL_AGENT)).toBe(OFFICE_AGENT_WORKFLOW);
    expect(POWERPOINT_WORKFLOW.conversationInSession).toBe(true);
    expect(OFFICE_AGENT_WORKFLOW.conversationInSession).toBeUndefined();
    expect(POWERPOINT_WORKFLOW.signal).toEqual({ type: CHAT_SIGNAL, bases: ["AugLoop_Core_TaskSignal", ...PLAIN_SIGNAL], itemIsRequest: true });
    expect(POWERPOINT_WORKFLOW.contract).toEqual({ type: CONTRACT_SIGNAL, bases: PLAIN_SIGNAL, annotation: CONTRACT });
  });

  it("has a workflow that names the question to put after a message's tool outputs; the OfficeAgent workflow names none", () => {
    expect(POWERPOINT_WORKFLOW.afterOutputs).toBe("That's the result. What's the next step, or is the task complete?");
    expect(OFFICE_AGENT_WORKFLOW.afterOutputs).toBeUndefined();
  });

  it("activates every annotation type that its turns, its model contract and its permission check are answered with", () => {
    const activated = POWERPOINT_CLIENT.annotations;
    for (const type of [OUTPUT, EDIT, OFFICE_AGENT_MODEL_ADJUSTED]) {
      expect(POWERPOINT_WORKFLOW.reads(type), type).toBe(true);
      expect(activated, type).toContain(type);
    }
    for (const type of [CONTRACT, `${POWERPOINT}UserAllowedAnnotation`, `${POWERPOINT}ForbiddenAnnotation`]) expect(activated, type).toContain(type);
    // A turn's failure comes as an apology in place of the annotation that carries its outputs.
    expect(POWERPOINT_CLIENT.apologies).toEqual([OUTPUT]);
    // A turn reads no annotation of the OfficeAgent workflow but the one about another model.
    expect(POWERPOINT_WORKFLOW.reads("AugLoop_OfficeAgent_OfficeAgentAnnotation")).toBe(false);
  });
});

describe("the blank presentation", () => {
  /**
   * Whether a part is well-formed XML, by a check that these parts need: the XML
   * declaration, then one element whose tags nest, with quoted attributes and
   * nothing between the tags, and every prefix that a name has declared.
   */
  const wellFormed = (xml: string): boolean => {
    const body = xml.replace(/^<\?xml version="1\.0" encoding="UTF-8" standalone="yes"\?>\n/, "");
    if (body === xml) return false;
    const declared = new Set([...body.matchAll(/\sxmlns:([A-Za-z]+)="/g)].map((m) => m[1]));
    const tag = /<(\/?)((?:([A-Za-z]+):)?[A-Za-z_][\w.-]*)((?:\s+[A-Za-z_][\w.:-]*="[^"<&]*")*)\s*(\/?)>/y;
    const open: string[] = [];
    let roots = 0;
    for (let at = 0; at < body.length; at = tag.lastIndex) {
      tag.lastIndex = at;
      const m = tag.exec(body);
      if (!m) return false;
      const [, closes, name, prefix, attributes, empty] = m;
      if (prefix && !declared.has(prefix)) return false;
      for (const [, attributePrefix] of attributes!.matchAll(/\s([A-Za-z]+):[\w.-]+=/g)) if (attributePrefix !== "xmlns" && !declared.has(attributePrefix)) return false;
      if (closes) {
        if (empty || attributes || open.pop() !== name) return false;
      } else {
        if (open.length === 0 && ++roots > 1) return false;
        if (!empty) open.push(name!);
      }
    }
    return open.length === 0 && roots === 1;
  };

  it("has 11 parts of 7,560 bytes in all, and no two of them have the same name or the same key", () => {
    expect(POWERPOINT_BLANK_PARTS).toHaveLength(11);
    expect(POWERPOINT_BLANK_PARTS.reduce((bytes, part) => bytes + part.bytes.length, 0)).toBe(7_560);
    expect(new Set(POWERPOINT_BLANK_PARTS.map((part) => part.name)).size).toBe(11);
    expect(new Set(PART_KEYS).size).toBe(11);
    const names = POWERPOINT_BLANK_PARTS.map((part) => part.name);
    expect(names).toContain("[Content_Types].xml");
    expect(names).toContain("_rels/.rels");
  });

  it("crc32 is the CRC-32 of a zip entry, and a part's key is that, the part's size twice, and 0 for a part that isn't compressed", () => {
    expect(crc32(new Uint8Array(Buffer.from("123456789", "ascii")))).toBe(0xcbf43926);
    expect(crc32(new Uint8Array(0))).toBe(0);
    expect(powerPointPartKey(new Uint8Array(Buffer.from("123456789", "ascii")))).toBe(`${0xcbf43926};9;9;0`);
    for (const part of POWERPOINT_BLANK_PARTS) {
      expect(part.key, part.name).toBe(`${crc32(part.bytes)};${part.bytes.length};${part.bytes.length};0`);
      expect(part.key, part.name).toBe(powerPointPartKey(part.bytes));
    }
  });

  it("has well-formed XML in each part", () => {
    for (const part of POWERPOINT_BLANK_PARTS) expect(wellFormed(textOf(part)), part.name).toBe(true);
    // The check itself: a tag that isn't closed, one closed in the wrong place, a prefix that isn't declared, a second root, a text.
    const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    expect(wellFormed(`${declaration}<a><b/></a>`)).toBe(true);
    for (const broken of ["<a><b></a>", "<a><b></a></b>", '<p:a xmlns:r="urn:r"/>', '<a r:id="1"/>', "<a/><b/>", "<a>text</a>"]) expect(wellFormed(`${declaration}${broken}`), broken).toBe(false);
  });

  it("has every part that a relationship names, and every part whose type the content types name", () => {
    const names = POWERPOINT_BLANK_PARTS.map((part) => part.name);
    const relationships = POWERPOINT_BLANK_PARTS.filter((part) => part.name.endsWith(".rels"));
    expect(relationships.map((part) => part.name)).toContain("_rels/.rels");
    /** `<folder>/_rels/<name>.rels` has the relationships of the part `<folder>/<name>`, and a target is relative to `<folder>`. */
    const folderOf = (part: { name: string }) => posix.dirname(posix.dirname(part.name));
    const targetsOf = (part: { name: string; bytes: Uint8Array }) => [...textOf(part).matchAll(/\sTarget="([^"]+)"/g)].map((m) => posix.normalize(posix.join(folderOf(part), m[1]!)));
    for (const part of relationships) {
      if (part.name !== "_rels/.rels") expect(names, part.name).toContain(posix.join(folderOf(part), posix.basename(part.name, ".rels")));
      const targets = targetsOf(part);
      expect(targets.length, part.name).toBeGreaterThan(0);
      for (const target of targets) expect(names, `${part.name} names ${target}`).toContain(target);
      // No two relationships of a part have the same ID.
      const ids = [...textOf(part).matchAll(/\sId="([^"]+)"/g)].map((m) => m[1]);
      expect(new Set(ids).size, part.name).toBe(targets.length);
    }
    // Every part but the relationships and the content types is the target of a relationship.
    const targeted = new Set(relationships.flatMap(targetsOf));
    expect(names.filter((name) => !name.endsWith(".rels") && name !== "[Content_Types].xml" && !targeted.has(name))).toEqual([]);
    const types = textOf(POWERPOINT_BLANK_PARTS.find((part) => part.name === "[Content_Types].xml")!);
    const typed = [...types.matchAll(/<Override PartName="\/([^"]+)"/g)].map((m) => m[1]);
    expect(typed.sort()).toEqual(names.filter((name) => name.startsWith("ppt/") && !name.endsWith(".rels")).sort());
    expect(types).toContain('<Default Extension="rels"');
  });

  it("names nobody: it has no document properties", () => {
    expect(POWERPOINT_BLANK_PARTS.filter((part) => part.name.startsWith("docProps/"))).toEqual([]);
    for (const part of POWERPOINT_BLANK_PARTS) expect(textOf(part), part.name).not.toMatch(/creator|lastModifiedBy|author/i);
  });
});

describe("a conversation's ID in the user's Copilot history", () => {
  it("powerPointHistoryDocumentId: 64 hex digits, the same for one conversation and another for each other one", () => {
    const id = powerPointHistoryDocumentId("conversation-1");
    expect(id).toMatch(/^[0-9a-f]{64}$/);
    // The SHA-256 of the proxy's name and its ID for the conversation.
    expect(id).toBe(createHash("sha256").update("m365-copilot-proxy:conversation-1", "utf8").digest("hex"));
    expect(powerPointHistoryDocumentId("conversation-1")).toBe(id);
    const ids = ["conversation-1", "conversation-2", "Conversation-1", "", "conversation-1 "].map(powerPointHistoryDocumentId);
    expect(ids.every((other) => /^[0-9a-f]{64}$/.test(other))).toBe(true);
    expect(new Set(ids).size).toBe(5);
  });
});

describe("PowerPoint's chat signal", () => {
  const base = { query: "hello", agentModelType: "Opus55Med", queryId: "q1", clientConversationId: "c1" };

  it("powerPointChatSignal: the request, the model, the blank presentation's parts, no document and no search of the user's files", () => {
    const body = powerPointChatSignal({ ...base, conversationId: "" });
    expect(body).toMatchObject({ queryId: "q1", query: "hello", agentModelType: "Opus55Med", allowResume: false });
    expect(body.conversation).toEqual({ conversationId: "", messages: [] });
    expect(body.partData).toEqual(POWERPOINT_BLANK_PARTS.map(({ key, name }) => ({ key, name })));
    // The presentation is one that nothing can change: read-only, without a URL, a name or a sensitivity label.
    expect(body.documentConfig).toEqual({ documentId: "", documentName: "", documentType: "", documentUrl: "", isReadOnly: true, chatHistoryDocumentId: powerPointHistoryDocumentId("c1") });
    expect(keysIn(body)).not.toContain("sensitivityLabel");
    expect(body.featureOverrides).toMatchObject({ WebSearchEnabled: true, EnterpriseSearchEnabled: false });
    expect(body.documentState).toMatchObject({ slideCount: 1 });
    expect("effort" in body).toBe(false);
    // None of the tenant's plugins, nothing of the pane's own session, and no turn that goes on at the cost of Copilot credits.
    expect(body.capabilities).toEqual({ skills: [], plugins: [] });
    expect(body.clientCapabilities).toEqual({ supportsCreditContinuation: false, deferredSensitivityLabelUpgrade: false });
    expect(keysIn(body)).not.toContain("connectorFetchApproval");
  });

  it("powerPointChatSignal: a later turn names the server's conversation, a level when the turn has one, and the web search as the session has it", () => {
    const body = powerPointChatSignal({ ...base, conversationId: "server-1", effort: "high", webSearch: false });
    expect(body.conversation).toEqual({ conversationId: "server-1", messages: [] });
    expect(body.effort).toBe("high");
    expect(body.featureOverrides).toMatchObject({ WebSearchEnabled: false, EnterpriseSearchEnabled: false });
    expect(body.documentConfig.chatHistoryDocumentId).toBe(powerPointHistoryDocumentId("c1"));
    expect(powerPointChatSignal({ ...base, conversationId: "", clientConversationId: "c2" }).documentConfig.chatHistoryDocumentId).not.toBe(body.documentConfig.chatHistoryDocumentId);
  });

  it("powerPointChatSignal: every entry's turns are sent without the pane's Chat mode", () => {
    for (const m of POWERPOINT_MODELS) expect(powerPointChatSignal({ ...base, agentModelType: m.selectedModel, conversationId: "", chatMode: m.chatMode }).isAgentInChatMode, m.base).toBe(false);
    expect(powerPointChatSignal({ ...base, conversationId: "", chatMode: powerPointModelFor("NotAModel123").chatMode }).isAgentInChatMode).toBe(false);
    // The pane's Chat mode, for an entry that would be sent in it.
    expect(powerPointChatSignal({ ...base, conversationId: "" }).isAgentInChatMode).toBe(true);
  });

  it("powerPointChatSignal: every field of a conversation's first turn, without the pane's Chat mode", () => {
    expect(powerPointChatSignal({ ...base, conversationId: "", chatMode: false })).toEqual({
      clientConfig: { clientName: "Aurora", clientUILocale: "en-US" },
      queryId: "q1",
      query: "hello",
      allowResume: false,
      conversation: { conversationId: "", messages: [] },
      featureOverrides: { WebSearchEnabled: true, EnterpriseSearchEnabled: false, SingleLineCOTEnabled: true },
      agentModelType: "Opus55Med",
      partData: POWERPOINT_BLANK_PARTS.map(({ key, name }) => ({ key, name })),
      documentState: { isDocDirty: false, isCreateNewFromBlank: false, isCreateNew: false, isIrm: false, slideCount: 1, hasSection: false, themeId: "" },
      documentConfig: { documentId: "", documentName: "", documentType: "", documentUrl: "", isReadOnly: true, chatHistoryDocumentId: powerPointHistoryDocumentId("c1") },
      connections: [],
      capabilities: { skills: [], plugins: [] },
      imageGenerationConfig: {},
      taskOperationParams: { scenario: "PptAgentExperimental", ttlInS: 172_800 },
      isAgentInChatMode: false,
      clientCapabilities: { supportsCreditContinuation: false, deferredSensitivityLabelUpgrade: false },
    });
  });
});

describe("resultOfPowerPointStatus", () => {
  it("an answered turn is Success, and a refusal by a policy Disengaged with the status as its error code", () => {
    expect(resultOfPowerPointStatus("complete")).toEqual({ value: "Success" });
    for (const status of ["error_dlp_blocked_sensitive_content", "error_dlp_blocked_", "error_rai_policy", "error_llm_content_filter", "error_llm_usage_policy_block"]) {
      expect(resultOfPowerPointStatus(status), status).toEqual({ value: "Disengaged", errorCode: status });
    }
  });

  it("every status but the agent's own refusals by policy gives the result that it gives on the OfficeAgent workflow", () => {
    const statuses = ["error_internal_error", "error_query_canceled", "error_missing_presentation_version", "error_missing_part_datas", "error_all_tools_failed", "error_user_throttled", "error_metering_consumer_credits_exhausted", "error_rai_policy_violation", "error_llm_content_filter_2", ""];
    for (const status of statuses) expect(resultOfPowerPointStatus(status), status).toEqual(resultOfStatus(POWERPOINT_AGENT, status));
    expect(resultOfPowerPointStatus("error_internal_error")).toEqual({ value: "InternalError", errorCode: "error_internal_error" });
    expect(resultOfPowerPointStatus("error_user_throttled")).toEqual({ value: "Throttled", errorCode: "error_user_throttled", message: "PowerPoint's agent answered error_user_throttled." });
    expect(resultOfPowerPointStatus("error_metering_consumer_credits_exhausted")).toMatchObject({ value: "Forbidden", errorCode: "error_metering_consumer_credits_exhausted" });
    expect(resultOfPowerPointStatus("error_rai_policy_violation")).toEqual({ value: "Disengaged", errorCode: "error_rai_policy_violation" });
    expect(resultOfPowerPointStatus("")).toEqual({ value: "InternalError", errorCode: "no_status" });
  });
});

describe("the agent's questions to the user", () => {
  it("powerPointQuestionsText: a question on a line, then a line for each option: its label, whether it is recommended, and its description", () => {
    expect(powerPointQuestionsText({ questions: [STYLE_QUESTION] })).toBe(STYLE_QUESTION_TEXT);
  });

  it("powerPointQuestionsText: an empty line between two questions; an option without a description is its label, and one without a label is left out", () => {
    const count = {
      id: "question-2",
      questionText: "How many slides?",
      options: [{ label: "Five", value: "5" }, { description: "An option without a label.", value: "none" }, { label: "Ten", description: "", value: "10", recommended: false }],
    };
    expect(powerPointQuestionsText({ questions: [STYLE_QUESTION, count] })).toBe(`${STYLE_QUESTION_TEXT}\n\nHow many slides?\n- Five\n- Ten`);
    // A question without options is its text.
    expect(powerPointQuestionsText({ questions: [{ id: "question-3", questionText: "Which audience is it for?" }] })).toBe("Which audience is it for?");
  });

  it("powerPointQuestionsText: nothing where there is no question", () => {
    expect(powerPointQuestionsText(undefined as never)).toBe("");
    expect(powerPointQuestionsText({})).toBe("");
    expect(powerPointQuestionsText({ questions: [] })).toBe("");
  });
});

describe("the agent's remark that no change to the presentation was asked for", () => {
  const isRemark = (reply: string) => POWERPOINT_WORKFLOW.documentRemark!(reply);
  // Replies that came in place of an answer on turns that the server served as `Gpt62Sol` (2026-12-28 and 29), but for
  // two strings written in the wordings of such replies: the 16th and the 20th. The 8th has a straight apostrophe in
  // place of the reply's typographic one.
  const REMARKS = [
    "No PowerPoint edit was specified, so I left the presentation unchanged. Please specify which slide to edit and what to change.",
    "The only edit specified was to `config.json`. I left the PowerPoint unchanged. Please specify what you\u2019d like changed in the presentation.",
    "No PowerPoint edit was specified. Please tell me which slide to update and what you\u2019d like changed.",
    "The only change specified was to `config.json`. No PowerPoint edit was requested, so I left the presentation unchanged. Please specify the slide and what you\u2019d like changed.",
    "No PowerPoint edit was specified, so I left the presentation unchanged. The `calc.py` fix was sent to your harness, but I haven\u2019t received the result of `python3 check.py` yet.",
    "The only request was to create `greeting.txt`. No PowerPoint change was specified, so I left the presentation unchanged.",
    "Your original request was to create and run `fizzbuzz.py`. It didn\u2019t specify a PowerPoint change, so I left the presentation untouched.",
    "The original request was to create and run `count.sh`. It didn't specify a PowerPoint change, so I left the presentation unchanged.",
    "The earlier request was for a Python script. What would you like me to change in the PowerPoint?",
    "The earlier request was to fix `calc.py`. No PowerPoint change was specified, so I haven\u2019t modified the presentation. Please tell me which slide to edit and what to change.",
    "The only requested change was to `config.json`; no PowerPoint edit was specified.",
    "Your earlier request was to change `settings.txt`, not the presentation. Please specify the slide and the PowerPoint change you want.",
    "The only edit specified was to `config.json`. Please tell me what you\u2019d like changed in the PowerPoint.",
    "The earlier request was to edit `value.txt`, not the presentation. Please specify what you\u2019d like changed in PowerPoint.",
    "I left PowerPoint unchanged. The earlier request was to edit `config.json`, and the open slide is blank, with no port value to update. [^1:slide_1^]",
    "The earlier request was to change `value.txt`. No PowerPoint edit was made.",
    "Your original request was to create and run `count.sh`. No PowerPoint change was specified, so I left the presentation unchanged.",
    "No PowerPoint edit was specified, and the open presentation is read-only. Please open an editable copy and tell me what you\u2019d like changed.",
    "The only task specified so far is fixing `calc.py`. No PowerPoint change was described, so I left the presentation unchanged. Please specify what you\u2019d like changed.",
    "No PowerPoint change was described.",
    "The earlier request only changed `value.txt`. Please specify which slide to edit and what should change.",
    "The earlier request only changed `value.txt`. Please specify what you\u2019d like changed in the PowerPoint presentation.",
  ];

  it.each(REMARKS)("is %j", (reply) => {
    expect(isRemark(reply)).toBe(true);
  });

  it("is no reply that answers the message: a tool block, a sentence about the task, a refusal, an answer about the presentation", () => {
    for (const reply of [
      "```bash\ncat calc.py\n```",
      "`calc.py` now adds instead of subtracting, and `python3 check.py` printed `OK`.",
      "I can\u2019t access your local `notes/` directory from here, so I can\u2019t retrieve the code.",
      "The presentation has one slide, and it is blank.",
      "I can\u2019t insert the table into the read-only presentation, but here it is:\n\n| a | b |\n|---|---|\n| 1 | 2 |",
      "",
    ]) expect(isRemark(reply), reply).toBe(false);
  });

  it("is no answer to a client's own task that names slides, a deck, a presentation layer or PowerPoint changes", () => {
    for (const reply of [
      "The bug was in the data layer, not the presentation layer; `pytest` passes now.",
      "All tests pass. I haven\u2019t modified the slides directory.",
      "Please specify the slide deck\u2019s path.",
      "I updated the title and left the slides as they were.",
      "No slide changes were needed: `build.py` already numbers them.",
      "The script reads `deck.pptx`, not the PowerPoint template.",
      "I haven\u2019t changed the presentation logic in `view.ts`, only the model.",
      "Tell me the slide number and I\u2019ll look at its notes.",
      "Tell me which slide to change next.",
      "Please specify which slide to update.",
      "What would you like me to change in the presentation layer?",
      "Tell me what you\u2019d like changed in the presentation logic.",
      // A script, a step or a build of the client left a presentation as it was: not the agent.
      "`save()` is never called, which is why the script left the PowerPoint unchanged.",
      "The export step failed and left the presentation untouched.",
      "`render()` returned early, so the build left the PowerPoint presentation unchanged.",
      // A client's own task, in the plural and with another subject than the agent.
      "No PowerPoint changes were requested in the ticket, so the diff touches only `api.ts`.",
      "The two commits haven't changed the presentation, only the parser.",
      // A script of the client changed no PowerPoint file, or the client's task is about no such change.
      "`make_deck.py` exits before `prs.save()`, so no PowerPoint changes were made.",
      "The issue doesn't involve any PowerPoint changes; the bug is in the CSV parser.",
      "The ticket did not ask for any PowerPoint changes, so the diff touches only `api.ts`.",
    ]) expect(isRemark(reply), reply).toBe(false);
  });

  it("is a sentence that says that the agent left the presentation as it was, in each form of its verb", () => {
    for (const reply of ["I left the presentation unchanged.", "I\u2019ve left the PowerPoint untouched.", "I've left PowerPoint unchanged.", "I have left the PowerPoint presentation unchanged."]) expect(isRemark(reply), reply).toBe(true);
  });

  it("is a question or a request for what to change in the presentation, with each of three verbs in both of its forms", () => {
    for (const verb of ["change", "edit", "update"]) expect(isRemark(`What would you like me to ${verb} in the presentation?`), verb).toBe(true);
    for (const verb of ["changed", "edited", "updated"]) expect(isRemark(`Please tell me what you\u2019d like ${verb} in the presentation.`), verb).toBe(true);
    expect(isRemark("Please tell me what you\u2019d like editd in the presentation.")).toBe(false);
  });

  it("is a reply with one of two wordings alone, each of which comes beside another wording in the replies above", () => {
    for (const reply of ["The original request was to create `count.sh`. It didn't specify a PowerPoint change.", "The original request was about `calc.py`, so I haven\u2019t modified the presentation."]) expect(isRemark(reply), reply).toBe(true);
  });

  it("is no reply longer than 600 characters, which has an answer besides the remark", () => {
    const answer = `${"The function reads the file line by line and adds up the numbers. ".repeat(10)}\n\nNo PowerPoint edit was specified, so I left the presentation unchanged.`;
    expect(answer.length).toBeGreaterThan(600);
    expect(isRemark(answer)).toBe(false);
    expect(isRemark(`  ${REMARKS[0]}  `)).toBe(true);
    // A reply of 600 characters that ends with the remark is taken for it, and one of 601 isn't.
    const end = " No PowerPoint edit was specified.";
    expect([600, 601].map((length) => isRemark("x".repeat(length - end.length) + end))).toEqual([true, false]);
  });

  it("is looked for by PowerPoint's workflow alone: the OfficeAgent workflow of Word's pane and Excel's pane has no `documentRemark`", () => {
    expect(OFFICE_AGENT_WORKFLOW.documentRemark).toBeUndefined();
    expect(officeAgentWorkflowOf(WORD_AGENT).documentRemark).toBeUndefined();
    expect(officeAgentWorkflowOf(EXCEL_AGENT).documentRemark).toBeUndefined();
  });
});

describe("PowerPoint's turns, against the agent", () => {
  let fake: FakeAugLoop;
  let sessions: OfficeAgentSession[] = [];
  const session = (options: OfficeAgentSessionOptions = {}) => {
    const s = new OfficeAgentSession(POWERPOINT_AGENT, { getToken: async () => "entra-token", saveHistory: true, ...options });
    sessions.push(s);
    return s;
  };
  const agent = (turns: FakePowerPointTurn[], contract: Record<string, any> = {}, forbidden?: Record<string, any>) => fakePowerPointAgent(fake, turns, contract, forbidden);
  /** Run one turn to its end: the deltas streamed, and the stream. */
  const turn = async (s: OfficeAgentSession, text: string, model: string, options: Parameters<OfficeAgentSession["run"]>[6] = {}, signal?: AbortSignal) => {
    const stream = await s.run(text, model, signal, false, [], undefined, options);
    const deltas: string[] = [];
    for await (const d of stream) deltas.push(d);
    return { stream, deltas };
  };
  /** The chat signals sent, as the operations that carried them. */
  const chatOperations = () => fake.of("SyncMessage").flatMap((m) => m.ops).filter((op: any) => op.parentPath[1] === CHAT_SIGNAL && op.H_.T_ === "AugLoop_Signals_SignalOperation");
  /** Close the session's socket, and have the fake refuse to resume the session: the session's connection closes. */
  const endSession = async () => {
    fake.reconnect = "no session";
    const inits = fake.of("SessionInitMessage").length;
    fake.drop();
    await fake.until(() => fake.of("SessionInitMessage").length === inits + 1 && fake.openSockets() === 0, "the end of the session's connection");
  };
  /** Under fake timers: advance the clock, 10 ms at a time, until `check` holds or `limit` ms have passed. What the sockets carry arrives meanwhile. */
  const passUntil = async (check: () => boolean, limit = 20_000) => {
    for (let passed = 0; !check() && passed < limit; passed += 10) await vi.advanceTimersByTimeAsync(10);
  };
  /** From here on the test moves the clock and runs every timer. The sockets are real. */
  const fakeTimers = () => { vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout", "setInterval", "clearInterval", "Date"] }); };
  /** Under fake timers: let this many seconds pass, `step` seconds at a time. */
  const seconds = async (n: number, step = 1) => { for (let passed = 0; passed < n; passed += step) await vi.advanceTimersByTimeAsync(step * 1_000); };
  /** Under fake timers: let this many minutes pass, 15 s at a time. */
  const minutes = (n: number) => seconds(n * 60, 15);
  /** Under fake timers: let what the sockets carry arrive until `check` holds, while hardly any time passes. */
  const arrives = async (check: () => boolean) => { for (let i = 0; i < 2_000 && !check(); i++) await vi.advanceTimersByTimeAsync(1); };
  /** Whether the client has read every annotation that the fake sent: it answers each with a Response. */
  const read = () => fake.of("Response").length === fake.annotations.length;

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
    vi.useRealTimers();
    for (const s of sessions) s.close();
    sessions = [];
    await fake.close();
  });

  describe("the presentation", () => {
    it("is put into the session's store before the session's first turn goes, once: a later turn on the session uploads nothing", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      expect((await turn(s, "first", "auto")).stream.result).toEqual({ value: "Success" });
      expect(fake.uploads).toHaveLength(1);
      const [upload] = fake.uploads;
      expect([upload.method, upload.path, upload.sessionKey, upload.answered, upload.wellFormed]).toEqual(["POST", "/files", "key-1", 200, true]);
      expect(upload.headers).toMatchObject({ authorization: "Bearer entra-token", "x-origin": "ORIGIN-1", "x-total-length": "7560" });
      expect(upload.parts.map((part) => part.headers["x-key"])).toEqual(PART_KEYS);
      for (const [i, part] of POWERPOINT_BLANK_PARTS.entries()) expect(upload.parts[i]!.bytes.equals(part.bytes), part.name).toBe(true);
      // The store had every part when the turn's signal came.
      expect(state.stored[0]).toEqual(PART_KEYS);
      expect((await turn(s, "second", "auto")).stream.result).toEqual({ value: "Success" });
      expect(fake.uploads).toHaveLength(1);
      expect(fake.of("SessionInitMessage")).toHaveLength(1);
      expect(state.chats).toHaveLength(2);
    });

    it("is what a turn names: a turn that names a part that the session's store doesn't have fails, and so does one that names none", async () => {
      const state = agent([]);
      const missing = await turn(session({ signalFields: { partData: [{ key: "1;2;2;0", name: "ppt/presentation.xml" }] } }), "hi", "auto");
      expect(missing.stream.result).toEqual({ value: "InternalError", errorCode: "error_missing_part_datas" });
      const none = await turn(session({ signalFields: { partData: [] } }), "hi", "auto");
      expect(none.stream.result).toEqual({ value: "InternalError", errorCode: "error_missing_presentation_version" });
      // Each session's store had the blank presentation's parts, and a turn that names those is answered.
      expect(state.stored).toEqual([PART_KEYS, PART_KEYS]);
      expect((await turn(session(), "hi", "auto")).stream.result).toEqual({ value: "Success" });
    });

    it("is put into the store of a new session after a turn that the agent failed for a part that the session's store didn't have: that session's connection is closed", async () => {
      const state = agent([{ pieces: ["one"] }, {}, { pieces: ["Answered on a new session."] }]);
      const s = session();
      await turn(s, "first", "auto");
      // The store of the conversation's session loses the parts.
      fake.stores.get("key-1")!.clear();
      const failed = await turn(s, "second", "auto");
      expect(failed.stream.result).toEqual({ value: "InternalError", errorCode: "error_missing_part_datas" });
      await fake.until(() => fake.openSockets() === 0, "the close of the session's socket");
      // Its caller sends the turn again in a new conversation, which a new session takes.
      s.newConversation();
      const again = await turn(s, "the history, and second", "auto");
      expect(again.stream.result).toEqual({ value: "Success" });
      expect(again.stream.fullText).toBe("Answered on a new session.");
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-2"]);
      expect(fake.uploads.map((upload) => upload.sessionKey)).toEqual(["key-1", "key-2"]);
      expect(state.stored[2]).toEqual(PART_KEYS);
    });
  });

  describe("the chat signal", () => {
    it("goes as PowerPoint's pane sends it: its item has the ID of its request, and its body has the entry's ID, the parts, no document, and a conversation that the server keeps", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }, { pieces: ["three"] }]);
      const s = session();
      await turn(s, "first", "claude-opus-5.5");
      await turn(s, "second", "auto", { reasoningEffort: "high" });
      const [first, second] = state.chats;
      expect(fake.of("SessionInitMessage")[0].clientMetadata).toMatchObject({ appName: "PowerPoint", appVersion: POWERPOINT_CLIENT.appVersion });
      expect(chatOperations().map((op: any) => op.items.map((item: any) => item.id))).toEqual([[first.queryId], [second.queryId]]);
      expect(state.items).toEqual([first.queryId, second.queryId]);
      expect(first.queryId).not.toBe(second.queryId);
      expect(first.H_).toEqual({ T_: CHAT_SIGNAL, B_: ["AugLoop_Core_TaskSignal", ...PLAIN_SIGNAL] });
      expect([first.query, first.agentModelType, second.query, second.agentModelType]).toEqual(["first", "Opus55Med", "second", "Auto"]);
      // The first turn of a conversation names none, and a later one the conversation that the server named. Neither carries earlier messages.
      expect(first.conversation).toEqual({ conversationId: "", messages: [] });
      expect(second.conversation).toEqual({ conversationId: "ppt-conversation-1", messages: [] });
      expect(s.serverConversationId).toBe("ppt-conversation-1");
      for (const chat of [first, second]) {
        expect(chat.partData).toEqual(POWERPOINT_BLANK_PARTS.map(({ key, name }) => ({ key, name })));
        expect(chat.documentConfig).toMatchObject({ documentUrl: "", isReadOnly: true });
        expect(chat.documentConfig.chatHistoryDocumentId).toMatch(/^[0-9a-f]{64}$/);
        expect(keysIn(chat)).not.toContain("sensitivityLabel");
        expect(chat.featureOverrides).toMatchObject({ EnterpriseSearchEnabled: false, WebSearchEnabled: true });
        expect(chat.isAgentInChatMode).toBe(false);
      }
      // A level only where the turn asks for one.
      expect("effort" in first).toBe(false);
      expect(second.effort).toBe("high");
      // One ID in the history for the turns of a conversation, and another for the next conversation, which the same session takes.
      expect(second.documentConfig.chatHistoryDocumentId).toBe(first.documentConfig.chatHistoryDocumentId);
      s.newConversation();
      let lost = false;
      await turn(s, "third", "auto", { onConversationLost: () => { lost = true; } });
      expect(state.chats[2].conversation).toEqual({ conversationId: "", messages: [] });
      expect(state.chats[2].documentConfig.chatHistoryDocumentId).not.toBe(first.documentConfig.chatHistoryDocumentId);
      expect([lost, fake.uploads.length, fake.of("SessionInitMessage").length]).toEqual([false, 1, 1]);
    });

    it("has the web search as the session's option says", async () => {
      const state = agent([{ pieces: ["a"] }, { pieces: ["b"] }]);
      await turn(session({ webSearch: false }), "one", "auto");
      await turn(session({ webSearch: true }), "two", "auto");
      expect(state.chats.map((chat) => [chat.featureOverrides.WebSearchEnabled, chat.featureOverrides.EnterpriseSearchEnabled])).toEqual([[false, false], [true, false]]);
    });

    it("carries each entry's ID, and no entry's turn goes in the pane's Chat mode", async () => {
      const state = agent(POWERPOINT_MODELS.map(() => ({ pieces: ["ok"] })));
      const s = session();
      for (const m of POWERPOINT_MODELS) expect((await turn(s, "hi", m.base)).stream.result, m.base).toEqual({ value: "Success" });
      expect(state.chats.map((chat) => [chat.agentModelType, chat.isAgentInChatMode])).toEqual(POWERPOINT_MODELS.map((m) => [m.selectedModel, false]));
    });

    it("carries the request's reasoning level: the level `none` goes as `low` on the picker's four entries that name a model, and as `none` on Auto", async () => {
      // The server ran a turn that such an entry sent with `none` at the entry's own level (observed), so `low` is the lowest level that these send.
      const MODELS = ["claude-sonnet-5.5", "claude-sonnet-5.6", "claude-opus-5.5", "gpt-6.2-sol"];
      expect(POWERPOINT_MODELS.filter((m) => m.minEffort === "low").map((m) => m.base)).toEqual(MODELS);
      expect(powerPointModelFor("auto").minEffort).toBeUndefined();
      const state = agent(Array.from({ length: MODELS.length + 3 }, () => ({ pieces: ["ok"] })));
      const s = session();
      for (const model of [...MODELS, "auto"]) expect((await turn(s, "hi", model, { reasoningEffort: "none" })).stream.result, model).toEqual({ value: "Success" });
      expect(state.chats.map((chat) => [chat.agentModelType, chat.effort])).toEqual([["Sonnet55", "low"], ["Sonnet56", "low"], ["Opus55Med", "low"], ["Gpt62Sol", "low"], ["Auto", "none"]]);
      // A level that is not below the entry's lowest goes as the request has it.
      await turn(s, "hi", "claude-opus-5.5", { reasoningEffort: "low" });
      await turn(s, "hi", "claude-opus-5.5", { reasoningEffort: "medium" });
      expect(state.chats.slice(5).map((chat) => chat.effort)).toEqual(["low", "medium"]);
    });
  });

  describe("the answer", () => {
    it("streams the reply's chunks as they come, and takes nothing a second time from the last output, which has the whole reply again", async () => {
      agent([{ pieces: ["Hello", " there", "."] }]);
      const { stream, deltas } = await turn(session(), "hi", "auto");
      expect(deltas).toEqual(["Hello", " there", "."]);
      expect(stream.fullText).toBe("Hello there.");
      expect(stream.result).toEqual({ value: "Success" });
      expect(stream.turnState).toBe("Completed");
      expect(stream.conversationLost).toBe(false);
    });

    it("takes the end of a reply from the last output when the chunks came without it", async () => {
      // As observed: the chunks of a reply that ends with a code fence came without the fence's three characters.
      agent([{ pieces: ["```bash\nls\n"], answer: "```bash\nls\n```" }]);
      const { stream, deltas } = await turn(session(), "list the files", "auto");
      expect(deltas).toHaveLength(2);
      expect(deltas.join("")).toBe("```bash\nls\n```");
      expect(stream.fullText).toBe("```bash\nls\n```");
      expect(stream.result).toEqual({ value: "Success" });
    });

    it("takes the last output's text for the reply when the chunks that came aren't its beginning, and streams nothing more", async () => {
      // Not observed. The chunks lack the fence that the final text opens with.
      agent([{ pieces: ["ls -la\n"], answer: "```\nls -la\n```" }]);
      const { stream, deltas } = await turn(session(), "list the files", "auto");
      expect(stream.fullText).toBe("```\nls -la\n```");
      expect(deltas).toEqual(["ls -la"]);
      expect(stream.result).toEqual({ value: "Success" });
    });

    it("takes a reply that no chunk carried from the last output, in one piece", async () => {
      agent([{ answer: "Only the last output has this." }]);
      const { stream, deltas } = await turn(session(), "hi", "auto");
      expect(deltas).toEqual(["Only the last output has this."]);
      expect(stream.fullText).toBe("Only the last output has this.");
      expect(stream.result).toEqual({ value: "Success" });
    });

    it("gives the agent's question to the user as the turn's text when the reply is empty", async () => {
      const state = agent([{ questions: { questions: [STYLE_QUESTION] } }]);
      const { stream, deltas } = await turn(session(), "create a presentation about birds", "auto");
      expect(stream.result).toEqual({ value: "Success" });
      expect(deltas).toEqual([STYLE_QUESTION_TEXT]);
      expect(stream.fullText).toBe(STYLE_QUESTION_TEXT);
      await fake.until(() => state.taskUpdates.length === 1, "the task update");
    });

    it("puts the agent's question after the reply, with an empty line between them", async () => {
      agent([{ pieces: ["I can make", " the slides."], questions: { questions: [STYLE_QUESTION] } }, { answer: "A reply that no chunk carried.\n", questions: { questions: [STYLE_QUESTION] } }]);
      const s = session();
      const streamed = await turn(s, "create a presentation about birds", "auto");
      expect(streamed.stream.result).toEqual({ value: "Success" });
      expect(streamed.stream.fullText).toBe(`I can make the slides.\n\n${STYLE_QUESTION_TEXT}`);
      expect(streamed.deltas.join("")).toBe(`I can make the slides.\n\n${STYLE_QUESTION_TEXT}`);
      expect(streamed.deltas.slice(0, 2)).toEqual(["I can make", " the slides."]);
      const whole = await turn(s, "and one about fish", "auto");
      expect(whole.stream.fullText).toBe(`A reply that no chunk carried.\n\n${STYLE_QUESTION_TEXT}`);
      expect(whole.deltas.join("")).toBe(`A reply that no chunk carried.\n\n${STYLE_QUESTION_TEXT}`);
    });

    it("passes on the model's steps of the chain of thought, each once, and leaves out the server's fixed ones", async () => {
      agent([{
        chunks: [
          // A fixed step that isn't among the phrases of the turn's first chunk, and a step that the model wrote.
          ["thoughts_hardcoded", `${STEP}**Checking the theme**`],
          ["thoughts_generated", `${STEP}**Reading the request** The user asks for one word.`],
        ],
        pieces: ["pong"],
        // The whole chain again: the two fixed steps, the model's step, every phrase that the first chunk names (no chunk carried the others), and a step that no chunk carried.
        thoughts: [
          `${STEP}**Working through it**`,
          `${STEP}**Checking the theme**`,
          `${STEP}**Reading the request** The user asks for one word.`,
          ...FAKE_POWERPOINT_PHRASES.map((phrase) => `${STEP}**${phrase}**`),
          `${STEP}**I'm preparing the final reply**`,
        ].join("\n"),
      }]);
      const pieces: string[] = [];
      const { stream } = await turn(session(), "ping", "claude-opus-5.5", { onReasoning: (delta) => pieces.push(delta) });
      expect(FAKE_POWERPOINT_PHRASES).toHaveLength(12);
      expect(pieces).toEqual(["**Reading the request**\n\nThe user asks for one word.", "\n\n**I'm preparing the final reply**"]);
      expect(stream.reasoning).toBe("**Reading the request**\n\nThe user asks for one word.\n\n**I'm preparing the final reply**");
      expect(stream.fullText).toBe("pong");
    });

    it("has no reasoning for a turn whose chain of thought is the server's fixed steps alone", async () => {
      agent([{ pieces: ["pong"] }]);
      const pieces: string[] = [];
      const { stream } = await turn(session(), "ping", "auto", { onReasoning: (delta) => pieces.push(delta) });
      expect([pieces, stream.reasoning]).toEqual([[], ""]);
    });

    it("goes on with a turn when the agent sends a change to the presentation, and answers that annotation with nothing", async () => {
      const state = agent([{ edit: true, pieces: ["I can't change the presentation here."] }]);
      const { stream, deltas } = await turn(session(), "add a slide", "auto");
      expect(fake.annotations.filter((sent) => JSON.parse(sent).annotationType === EDIT)).toHaveLength(1);
      expect(deltas).toEqual(["I can't change the presentation here."]);
      expect(stream.result).toEqual({ value: "Success" });
      // Every message of the turn has come once its task update has.
      await fake.until(() => state.taskUpdates.length === 1, "the task update");
      expect(fake.of("ExecutionCorrelatedClientResponse")).toEqual([]);
      expect(state.cancelled).toEqual([]);
    });

    it("names the model as the stream's contentOrigin: the ID asked for, then the one that the agent says it serves, then the server's decision with its level", async () => {
      const state = agent([
        { served: "Sonnet55", pieces: ["pong"], status: null },
        { decision: { resolvedModel: "Opus55Med" }, pieces: ["pong"] },
        { served: "Sonnet56", decision: null, pieces: ["pong"] },
      ]);
      const s = session();
      const stream = await s.run("ping", "auto");
      expect(stream.contentOrigin).toBe("PowerPoint/Auto");
      const reply = stream[Symbol.asyncIterator]();
      expect((await reply.next()).value).toBe("pong");
      expect(stream.contentOrigin).toBe("PowerPoint/Sonnet55");
      state.end(0, { decision: { resolvedModel: "Sonnet55", resolvedEffort: "high", resolvedExperimentalMode: "Spark" } });
      expect((await reply.next()).done).toBe(true);
      expect(stream.contentOrigin).toBe("PowerPoint/Sonnet55@high");
      // A decision without a level names the model alone, and without a decision the origin is what the agent said that it serves.
      expect((await turn(s, "ping", "claude-opus-5.5")).stream.contentOrigin).toBe("PowerPoint/Opus55Med");
      expect((await turn(s, "ping", "auto")).stream.contentOrigin).toBe("PowerPoint/Sonnet56");
    });
  });

  describe("the model that serves a turn", () => {
    it("ends a turn on an entry that the agent serves with another model: Forbidden, model_not_served, both models named, and the signal's workflow cancelled", async () => {
      const state = agent([{ served: "Gpt62Sol", pieces: ["Another model's answer."] }]);
      const { stream, deltas } = await turn(session(), "hi", "claude-opus-5.5");
      expect(stream.result).toMatchObject({ value: "Forbidden", errorCode: "model_not_served" });
      for (const named of ["claude-opus-5.5", "Opus55Med", "Gpt62Sol", "gpt-6.2-sol(ppt)", "auto(ppt)"]) expect(stream.result!.message, named).toContain(named);
      expect([stream.fullText, deltas]).toEqual(["", []]);
      await fake.until(() => state.cancelled.length === 1, "the cancel");
      expect(state.cancelled).toEqual([state.items[0]]);
      // AugLoop's cancel operation, which names the signal's type and its item.
      const cancels = fake.of("SyncMessage").flatMap((m) => m.ops).filter((op: any) => op.H_.T_ === "AugLoop_Core_CancelSignalTriggeredWorkflowExecutionOperation");
      expect(cancels.map((op: any) => [op.parentPath, op.items])).toEqual([[["Signal", CHAT_SIGNAL], [{ id: state.items[0] }]]]);
      expect(state.taskUpdates).toEqual([]);
    });

    it("ends a turn on each entry but Auto as Forbidden, model_not_served, when the agent serves it with another entry's ID", async () => {
      const entries = POWERPOINT_MODELS.filter((m) => m.selectedModel !== "Auto");
      // Each is served with another entry's ID: the ID of the entry after it.
      const state = agent(entries.map((_, i) => ({ served: entries[(i + 1) % entries.length]!.selectedModel, pieces: ["Another model's answer."] })));
      const s = session();
      for (const m of entries) expect((await turn(s, "hi", m.base)).stream.result, m.base).toMatchObject({ value: "Forbidden", errorCode: "model_not_served" });
      await fake.until(() => state.cancelled.length === entries.length, "the cancels");
      expect(state.cancelled).toEqual(state.items);
    });

    it("ends a turn as Forbidden, model_not_served, and gives nothing of the answer, when the turn's last output is the first that names the other model", async () => {
      // Not observed: the server named the ID in an output before the last one too.
      const state = agent([{ silent: true }]);
      const stream = await session().run("hi", "claude-opus-5.5");
      await fake.until(() => state.chats.length === 1, "the chat signal");
      fake.annotate(OUTPUT, {
        taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[0].queryId, responseStatus: "complete", sydneyConversationId: "ppt-conversation-1",
        finalResponse: { responseId: "response-1", thoughts: "", assistantResponse: "Another model's answer.", agentTelemetry: { toolsTelemetry: [], agentModelTypeUsed: "Gpt62Sol" } },
      });
      const deltas: string[] = [];
      for await (const d of stream) deltas.push(d);
      expect(stream.result).toMatchObject({ value: "Forbidden", errorCode: "model_not_served" });
      expect([deltas, stream.fullText]).toEqual([[], ""]);
    });

    it("goes on with a turn on Auto, and with one on an ID that the table doesn't have, whatever model the agent says it serves", async () => {
      const state = agent([{ served: "Gpt62Sol", pieces: ["Auto's answer."] }, { served: "Gpt62Sol", pieces: ["Another ID's answer."] }, { served: "opus55med", pieces: ["Its own answer."] }]);
      const s = session();
      const answered = [];
      for (const model of ["auto", "NotAModel123", "claude-opus-5.5"]) {
        const { stream } = await turn(s, "hi", model);
        answered.push([stream.result?.value, stream.fullText]);
      }
      // The last one is served with the entry's own ID in another letter case.
      expect(answered).toEqual([["Success", "Auto's answer."], ["Success", "Another ID's answer."], ["Success", "Its own answer."]]);
      expect(state.cancelled).toEqual([]);
    });
  });

  describe("a turn that is refused, that fails, that is stopped or that has an unknown status", () => {
    const REFUSALS = ["error_dlp_blocked_sensitive_content", "error_rai_policy", "error_llm_content_filter", "error_llm_usage_policy_block"];

    it("ends Disengaged, with the status as its error code and without the text that came, when a policy of the service refuses it", async () => {
      agent(REFUSALS.map((status) => ({ pieces: ["Half of a"], status })));
      const s = session();
      for (const status of REFUSALS) {
        const { stream, deltas } = await turn(s, "hi", "auto");
        expect(stream.result, status).toEqual({ value: "Disengaged", errorCode: status });
        expect([deltas, stream.fullText, stream.turnState], status).toEqual([["Half of a"], "", "Failed"]);
      }
    });

    // The handler answers a turn as one that a policy refused only when its stream says so (`messageType`),
    // as the stream of a turn of Word's agent or of Excel's agent says for every Disengaged result.
    it("marks the stream of a turn that a policy refused as a Disengaged message", async () => {
      agent(REFUSALS.map((status) => ({ status })));
      const s = session();
      const marked: Array<[string, string | null | undefined]> = [];
      for (const status of REFUSALS) marked.push([status, (await turn(s, "hi", "auto")).stream.messageType]);
      expect(marked).toEqual(REFUSALS.map((status) => [status, "Disengaged"]));
    });

    it("ends, on a status that isn't one of the agent's own refusals by policy, with the result that the OfficeAgent workflow gives that status, and sends no task update", async () => {
      const statuses = ["error_internal_error", "error_query_canceled", "error_metering_consumer_credits_exhausted", "error_rai_policy_violation", "error_made_up_status"];
      const state = agent([...statuses.map((status) => ({ pieces: ["Half of a"], status })), { pieces: ["answered"] }]);
      const s = session();
      const results = [];
      for (const status of statuses) {
        const { stream } = await turn(s, "hi", "auto");
        expect(stream.result, status).toEqual(resultOfStatus(POWERPOINT_AGENT, status));
        expect(stream.fullText, status).toBe("");
        results.push(stream.result?.value);
      }
      expect(results).toEqual(["InternalError", "InternalError", "Forbidden", "Disengaged", "InternalError"]);
      // The answered turn after them sends the one task update.
      await turn(s, "hi", "auto");
      await fake.until(() => state.taskUpdates.length === 1, "the task update");
      expect(fake.of("Internal_GetAnnotationsRequestMessage")).toHaveLength(1);
      expect(state.taskUpdates[0].taskId).toBe(`task-${statuses.length + 1}`);
    });

    it("ends at once, and isn't sent again, when the session refuses a long turn's signal as too large: the refusal names no message", async () => {
      // The agent's outputs for the second turn come 50 ms after its signal: the refusal comes before them.
      const state = agent([{ silent: true }, { delayMs: 50, pieces: ["answered"] }]);
      const s = session({ firstAnswerMs: 2_000 });
      const refuse = () => fake.push({ error: "413 payload too large", code: 413, H_: { T_: "AugLoop_Session_Protocol_ErrorResponse", B_: ["AugLoop_Session_Protocol_Response"] } });
      const stream = await s.run("x".repeat(1_000_000), "gpt-6.2-sol", undefined, false, [], undefined, {});
      await fake.until(() => state.chats.length === 1, "the chat signal");
      refuse();
      for await (const _ of stream) { /* drain */ }
      expect(stream.result).toEqual({ value: "InternalError", errorCode: "message_too_large", message: "AugLoop refused the turn's signal, of 1000000 characters, as too large (413 payload too large)." });
      expect([state.chats.length, fake.of("SessionInitMessage").length]).toEqual([1, 1]);
      // A refusal that names no message says nothing of a short turn, whose signal can't be the refused message: that turn goes on.
      const short = await s.run("hi", "gpt-6.2-sol", undefined, false, [], undefined, {});
      await fake.until(() => state.chats.length === 2, "the second chat signal");
      expect(short.result).toBeNull();
      refuse();
      for await (const _ of short) { /* drain */ }
      expect([short.result, short.fullText]).toEqual([{ value: "Success" }, "answered"]);
    });

    it("ends at once when the session refuses its signal as too large and its text has fewer than a million characters and more than a million bytes: the length is counted in bytes", async () => {
      const state = agent([{ silent: true }]);
      const s = session({ firstAnswerMs: 2_000 });
      const text = "\u754c".repeat(400_000); // three bytes a character in UTF-8
      const stream = await s.run(text, "gpt-6.2-sol", undefined, false, [], undefined, {});
      await fake.until(() => state.chats.length === 1, "the chat signal");
      fake.push({ error: "413 payload too large", code: 413, H_: { T_: "AugLoop_Session_Protocol_ErrorResponse", B_: ["AugLoop_Session_Protocol_Response"] } });
      for await (const _ of stream) { /* drain */ }
      expect(stream.result).toMatchObject({ value: "InternalError", errorCode: "message_too_large" });
      expect([state.chats.length, fake.of("SessionInitMessage").length]).toEqual([1, 1]);
    });

    it("ends a long turn that its caller had stopped when the refusal comes, without waiting for an agent that has nothing of the turn, and keeps the session", async () => {
      const state = agent([{ silent: true }, { pieces: ["answered"] }]);
      const s = session({ firstAnswerMs: 5_000 });
      const stop = new AbortController();
      const stream = await s.run("x".repeat(1_000_000), "gpt-6.2-sol", stop.signal, false, [], undefined, {});
      await fake.until(() => state.chats.length === 1, "the chat signal");
      stop.abort();
      const refused = Date.now();
      fake.push({ error: "413 payload too large", code: 413, H_: { T_: "AugLoop_Session_Protocol_ErrorResponse", B_: ["AugLoop_Session_Protocol_Response"] } });
      for await (const _ of stream) { /* drain */ }
      expect(Date.now() - refused).toBeLessThan(1_000);
      expect([stream.result, stream.fullText]).toEqual([null, ""]);
      // The session wasn't closed for it, and takes the next turn at once.
      const next = await turn(s, "hi", "gpt-6.2-sol");
      expect(Date.now() - refused).toBeLessThan(2_000);
      expect(next.stream.fullText).toBe("answered");
      expect(fake.of("SessionInitMessage")).toHaveLength(1);
    });

    it("ends as a stopped turn, with what came of its reply, when its caller aborts it and the agent answers the cancel", async () => {
      const state = agent([{ pieces: ["partial"], status: null }, { pieces: ["second"] }]);
      const stop = new AbortController();
      const s = session();
      const stream = await s.run("long", "auto", stop.signal);
      const reply = stream[Symbol.asyncIterator]();
      expect(await reply.next()).toEqual({ value: "partial", done: false });
      const aborted = Date.now();
      stop.abort();
      expect((await reply.next()).done).toBe(true);
      // The agent's `error_query_canceled` ends it, and not the 3 s that the agent gets to answer the cancel.
      expect(Date.now() - aborted).toBeLessThan(2_000);
      expect(state.cancelled).toEqual([state.items[0]]);
      expect(stream.result).toBeNull();
      expect(stream.fullText).toBe("partial");
      // The conversation takes its next turn at once.
      const next = await turn(s, "two", "auto");
      expect(next.stream.fullText).toBe("second");
      expect(state.chats[1].conversation.conversationId).toBe("ppt-conversation-1");
    });

    it("takes no output of another turn: a second answer to the cancel of the turn before, which comes during the next turn", async () => {
      const state = agent([{ pieces: ["partial"], status: null }, { pieces: ["second"], status: null }]);
      const stop = new AbortController();
      const s = session();
      const stopped = await s.run("long", "auto", stop.signal);
      const reply = stopped[Symbol.asyncIterator]();
      expect(await reply.next()).toEqual({ value: "partial", done: false });
      stop.abort();
      expect((await reply.next()).done).toBe(true);
      const next = await s.run("two", "auto");
      const text = next[Symbol.asyncIterator]();
      expect(await text.next()).toEqual({ value: "second", done: false });
      // One more output for the first turn's request, with the status that answered its cancel.
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[0].queryId, responseStatus: "error_query_canceled" });
      state.end(1);
      expect((await text.next()).done).toBe(true);
      expect([next.result, next.fullText]).toEqual([{ value: "Success" }, "second"]);
    });

    it("ends Success with the reply of the last output when the agent's own tools failed and that output has a reply", async () => {
      const state = agent([{ status: "error_all_tools_failed", answer: "The reply, written without the presentation." }, { pieces: ["Half of"], status: "error_all_tools_failed", answer: "Half of the reply came in a chunk." }]);
      const s = session();
      const whole = await turn(s, "hi", "auto");
      expect(whole.stream.result).toEqual({ value: "Success" });
      expect([whole.deltas, whole.stream.fullText]).toEqual([["The reply, written without the presentation."], "The reply, written without the presentation."]);
      const pieces = await turn(s, "hi", "auto");
      expect(pieces.stream.result).toEqual({ value: "Success" });
      expect(pieces.stream.fullText).toBe("Half of the reply came in a chunk.");
      expect(pieces.deltas.join("")).toBe("Half of the reply came in a chunk.");
      await fake.until(() => state.taskUpdates.length === 2, "the task updates");
    });

    it("ends InternalError when the agent's own tools failed and the last output has no reply", async () => {
      agent([{ status: "error_all_tools_failed" }, { status: "error_all_tools_failed", answer: "" }]);
      const s = session();
      for (const what of ["no response", "an empty reply"]) {
        const { stream, deltas } = await turn(s, "hi", "auto");
        expect(stream.result, what).toEqual({ value: "InternalError", errorCode: "error_all_tools_failed" });
        expect([deltas, stream.fullText], what).toEqual([[], ""]);
      }
    });

    it("ends Success with the reply's pieces when the agent's own tools failed and the last output has no reply besides them", async () => {
      agent([{ pieces: ["The reply, ", "in pieces."], status: "error_all_tools_failed", answer: "" }, { pieces: ["The reply, ", "again."], status: "error_all_tools_failed" }]);
      const s = session();
      const empty = await turn(s, "hi", "auto");
      expect(empty.stream.result).toEqual({ value: "Success" });
      expect([empty.deltas.join(""), empty.stream.fullText]).toEqual(["The reply, in pieces.", "The reply, in pieces."]);
      const none = await turn(s, "hi", "auto");
      expect(none.stream.result).toEqual({ value: "Success" });
      expect(none.stream.fullText).toBe("The reply, again.");
    });

    it("goes on after an output whose status isn't known and that has no final response, and ends with the turn's last output", async () => {
      const state = agent([{ pieces: ["Half of a"], status: null }]);
      const s = session();
      const stream = await s.run("hi", "auto", undefined, false, [], undefined, {});
      const deltas: string[] = [];
      const read = (async () => { for await (const d of stream) deltas.push(d); })();
      await fake.until(() => deltas.length === 1, "the reply's first piece");
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[0].queryId, responseStatus: "made_up_status" });
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[0].queryId, chunkContent: " reply", chunkType: "response", responseStatus: "partial" });
      await fake.until(() => deltas.length === 2, "the piece after that output");
      // The turn hasn't ended: it has no result yet.
      expect(stream.result).toBeNull();
      state.end(0, { answer: "Half of a reply." });
      await read;
      expect(stream.result).toEqual({ value: "Success" });
      expect([deltas.join(""), stream.fullText]).toEqual(["Half of a reply.", "Half of a reply."]);
    });

    it("ends with an output whose status isn't known when that output has a final response", async () => {
      agent([{ pieces: ["Half of a"], status: "made_up_status", answer: "Half of a reply." }]);
      const { stream } = await turn(session(), "hi", "auto");
      expect(stream.result).toEqual({ value: "InternalError", errorCode: "made_up_status" });
      expect(stream.fullText).toBe("");
    });
  });

  describe("a turn for which the agent sends a model-selection adjustment", () => {
    it("ends OutOfCredits, with its signal cancelled, when the agent says that an allowance is used up and which model would answer", async () => {
      // Not observed on PowerPoint's agent: the annotation has the fields that it has on the OfficeAgent workflow.
      const state = agent([{ status: null }]);
      const stream = await session().run("hi", "claude-opus-5.5");
      await fake.until(() => state.chats.length === 1, "the chat signal");
      fake.annotate(OFFICE_AGENT_MODEL_ADJUSTED, { requestId: state.items[0], requestedModelId: "Opus55Med", effectiveSelection: "auto", reason: "opus_turn_limit", limitingPeriod: "daily", allowanceType: "turn", usedAllowance: 40, totalAllowance: 40 });
      const deltas: string[] = [];
      for await (const d of stream) deltas.push(d);
      expect(stream.result).toMatchObject({ value: "OutOfCredits", errorCode: "opus_turn_limit", message: expect.stringContaining("40 of 40 turns for the day") });
      expect([deltas, stream.fullText]).toEqual([[], ""]);
      await fake.until(() => state.cancelled.length === 1, "the cancel");
      expect(state.cancelled).toEqual([state.items[0]]);
      expect(state.taskUpdates).toEqual([]);
    });

    it("goes on when the agent only warns that an allowance is nearly used up", async () => {
      const state = agent([{ status: null, pieces: ["Still the model asked for."] }]);
      const stream = await session().run("hi", "claude-opus-5.5");
      await fake.until(() => state.chats.length === 1, "the chat signal");
      fake.annotate(OFFICE_AGENT_MODEL_ADJUSTED, { requestId: state.items[0], requestedModelId: "Opus55Med", effectiveSelection: "unchanged", reason: "turn_limit_approaching" });
      state.end(0);
      let text = "";
      for await (const d of stream) text += d;
      expect([stream.result, text, state.cancelled]).toEqual([{ value: "Success" }, "Still the model asked for.", []]);
    });
  });

  describe("the task update", () => {
    it("tells the agent after an answered turn that the client has the answer, with the IDs that the turn's outputs carried", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      await turn(s, "first", "auto");
      await fake.until(() => state.taskUpdates.length === 1, "the task update");
      const [update] = fake.of("Internal_GetAnnotationsRequestMessage");
      expect(update.annotationTypes).toEqual([`${POWERPOINT}TaskUpdateAnnotation`]);
      expect(update.transientItems).toHaveLength(1);
      expect(update.transientItems[0].parentPath).toEqual(["Signal", `${POWERPOINT}UpdateTaskSignal`]);
      expect(update.transientItems[0].body).toEqual({
        taskUpdateType: "TaskStatus",
        conversationId: "ppt-conversation-1",
        taskId: "task-1",
        taskStatus: "handled",
        resultId: "result-1",
        H_: { T_: `${POWERPOINT}UpdateTaskSignal`, B_: PLAIN_SIGNAL },
      });
      // It goes after the turn's signal, on the turn's session.
      expect(update.socketNumber).toBe(1);
      expect(fake.received.findIndex((m) => m === update)).toBeGreaterThan(fake.received.findIndex((m) => m.ops?.[0]?.parentPath?.[1] === CHAT_SIGNAL));
      // A later turn of the conversation has the conversation's ID in its last output alone.
      await turn(s, "second", "auto");
      await fake.until(() => state.taskUpdates.length === 2, "the second task update");
      expect(state.taskUpdates[1]).toMatchObject({ conversationId: "ppt-conversation-1", taskId: "task-2", taskStatus: "handled", resultId: "result-2" });
    });

    it("isn't sent for a turn that its caller stopped: the answered turn after it sends the one update", async () => {
      const state = agent([{ pieces: ["partial"], status: null }, { pieces: ["second"] }]);
      const stop = new AbortController();
      const s = session();
      const reply = (await s.run("long", "auto", stop.signal))[Symbol.asyncIterator]();
      expect(await reply.next()).toEqual({ value: "partial", done: false });
      stop.abort();
      expect((await reply.next()).done).toBe(true);
      await turn(s, "two", "auto");
      await fake.until(() => state.taskUpdates.length > 0, "the task update");
      expect(state.taskUpdates.map((update) => update.taskId)).toEqual(["task-2"]);
    });
  });

  describe("the conversation, which the agent keeps in the session it began in", () => {
    it("is lost for a later turn when that session's connection is gone: the turn ends unsent, and its caller is told", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["Written with the whole history."] }]);
      const s = session();
      await turn(s, "first", "claude-sonnet-5.5");
      await endSession();
      const asked = state.contracts.length;
      // Without the first turn's answer of the contract, a turn that is sent asks it again.
      resetOfficeAgentContracts();
      let told = 0;
      const lost = await turn(s, "second", "claude-sonnet-5.5", { onConversationLost: () => { told++; } });
      expect(lost.stream.conversationLost).toBe(true);
      expect([lost.stream.result, lost.deltas, lost.stream.fullText]).toEqual([null, [], ""]);
      expect(told).toBe(1);
      // No chat signal and no ask of the contract went for it: one that went would have come by now.
      await new Promise((r) => setTimeout(r, 100));
      expect([state.chats.length, state.contracts.length]).toEqual([1, asked]);
      expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
      // Its caller sends the history in a new conversation, which the new session takes.
      const again = await turn(s, "the history, and second", "claude-sonnet-5.5", { onConversationLost: () => { told++; } });
      expect(again.stream.result).toEqual({ value: "Success" });
      expect([told, again.stream.conversationLost]).toEqual([1, false]);
      expect(state.chats[1].conversation).toEqual({ conversationId: "", messages: [] });
      expect(state.chats[1].documentConfig.chatHistoryDocumentId).not.toBe(state.chats[0].documentConfig.chatHistoryDocumentId);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2"]);
    });

    it("is lost for a later turn before the turn's signal goes: the turn ends unsent, and the session that was opened for it takes the turn that its caller sends next", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      await turn(s, "first", "auto");
      await endSession();
      const lost = await turn(s, "second", "auto", { onConversationLost: () => {} });
      expect(lost.stream.conversationLost).toBe(true);
      expect(state.chats).toHaveLength(1);
      const opened = [fake.of("SessionInitMessage").length, fake.uploads.length];
      const { stream } = await turn(s, "the whole history", "auto", { onConversationLost: () => {} });
      expect(stream.result).toEqual({ value: "Success" });
      expect(state.chats[1].conversation).toEqual({ conversationId: "", messages: [] });
      expect([fake.of("SessionInitMessage").length, fake.uploads.length]).toEqual(opened);
    });

    it("is begun anew by a later turn whose caller passed no onConversationLost: no conversation named, the parts in the new session's store, another ID in the history", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }, { pieces: ["three"] }]);
      const s = session();
      await turn(s, "first", "auto");
      const before = s.conversationId;
      await endSession();
      const { stream } = await turn(s, "a turn with its whole history", "auto");
      expect(stream.result).toEqual({ value: "Success" });
      expect(state.chats[1].conversation).toEqual({ conversationId: "", messages: [] });
      expect(state.chats[1].documentConfig.chatHistoryDocumentId).toMatch(/^[0-9a-f]{64}$/);
      expect(state.chats[1].documentConfig.chatHistoryDocumentId).not.toBe(state.chats[0].documentConfig.chatHistoryDocumentId);
      expect(s.conversationId).not.toBe(before);
      expect(fake.uploads.map((upload) => [upload.sessionKey, upload.answered])).toEqual([["key-1", 200], ["key-2", 200]]);
      expect(state.stored[1]).toEqual(PART_KEYS);
      expect(fake.sessionOf(state.items[1]!)).toBe("key-2");
      // The server names another conversation for it, and the turn after it goes on there.
      expect([s.turnCount, s.serverConversationId]).toEqual([1, "ppt-conversation-2"]);
      let told = false;
      await turn(s, "third", "auto", { onConversationLost: () => { told = true; } });
      expect(state.chats[2].conversation.conversationId).toBe("ppt-conversation-2");
      expect([told, fake.uploads.length]).toEqual([false, 2]);
    });

    it("is kept when the session's socket closes and the client connects to the session again: a later turn goes on in it there, and nothing is put into the store a second time", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      await turn(s, "first", "auto");
      fake.drop();
      // The client is connected again once it has the answers to the activation of the annotations on the new socket: the
      // 50 ms are for the last of them.
      await fake.until(() => fake.of("AnnotationActivationMessage").length === 2 * POWERPOINT_CLIENT.annotations.length && fake.openSockets() === 1, "the activation of the annotations on the second socket");
      await new Promise((r) => setTimeout(r, 50));
      let told = false;
      const { stream } = await turn(s, "second", "auto", { onConversationLost: () => { told = true; } });
      expect([stream.result, stream.fullText, told]).toEqual([{ value: "Success" }, "two", false]);
      expect(state.chats[1].conversation.conversationId).toBe("ppt-conversation-1");
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1"]);
      expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, "key-1"]);
      expect(fake.uploads).toHaveLength(1);
    });

    it("is lost when the answer to a reconnect names another session: the connection closes, and no turn goes on that session", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["Written with the whole history."] }]);
      const s = session();
      await turn(s, "first", "auto");
      // The fake answers a reconnect's session init with the key that the init names. Here it reads another key there.
      fake.onMessage = (m) => { if (m.H_?.T_ === "AugLoop_Session_Protocol_SessionInitMessage" && m.sessionKey) m.sessionKey = "another-session"; };
      fake.drop();
      await fake.until(() => fake.of("SessionInitMessage").length === 2 && fake.openSockets() === 0, "the end of the session's connection");
      let told = 0;
      const lost = await turn(s, "second", "auto", { onConversationLost: () => { told++; } });
      expect([lost.stream.conversationLost, lost.stream.result, told]).toEqual([true, null, 1]);
      const next = await turn(s, "the history, and second", "auto", { onConversationLost: () => { told++; } });
      expect([next.stream.fullText, told]).toEqual(["Written with the whole history.", 1]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2"]);
    });

    it("is not lost when it is a new one, and the session that is gone is that of the conversation before it: its first turn goes on a new session, and its caller isn't told of a loss", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      await turn(s, "first", "auto");
      s.newConversation();
      await endSession();
      let told = 0;
      const { stream } = await turn(s, "another conversation", "auto", { onConversationLost: () => { told++; } });
      expect([stream.result, stream.fullText, stream.conversationLost, told]).toEqual([{ value: "Success" }, "two", false, 0]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2"]);
    });

    it("is lost for a later turn that the agent sends nothing for: the turn isn't sent again on a new session, which would have nothing of the conversation", async () => {
      const state = agent([{ pieces: ["one"] }, { silent: true }, { pieces: ["Written with the whole history."] }]);
      const s = session({ firstAnswerMs: 100 });
      await turn(s, "first", "auto");
      let told = 0;
      const { stream, deltas } = await turn(s, "second", "auto", { onConversationLost: () => { told++; } });
      expect(stream.conversationLost).toBe(true);
      expect([stream.result, deltas, told]).toEqual([null, [], 1]);
      // Sent once, and its signal cancelled.
      expect(state.chats).toHaveLength(2);
      await fake.until(() => state.cancelled.length === 1, "the cancel");
      expect(state.cancelled).toEqual([state.items[1]]);
      expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
      // The next turn opens a session, and a conversation in it.
      const next = await turn(s, "the history, and second", "auto");
      expect(next.stream.fullText).toBe("Written with the whole history.");
      expect(state.chats[2].conversation.conversationId).toBe("");
      expect(state.chats[2].documentConfig.chatHistoryDocumentId).not.toBe(state.chats[0].documentConfig.chatHistoryDocumentId);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-2"]);
    });

    it("is lost for a later turn whose session ends before the agent answered it", async () => {
      const state = agent([{ pieces: ["one"] }, { silent: true }]);
      const s = session();
      await turn(s, "first", "auto");
      let told = 0;
      const stream = await s.run("second", "auto", undefined, false, [], undefined, { onConversationLost: () => { told++; } });
      await fake.until(() => state.chats.length === 2, "the chat signal");
      fake.reconnect = "no session";
      fake.drop();
      for await (const _ of stream) { /* drain */ }
      expect(stream.conversationLost).toBe(true);
      expect([stream.result, told]).toEqual([null, 1]);
      expect(state.chats).toHaveLength(2);
      expect(fake.uploads).toHaveLength(1);
    });

    it("is begun anew by a later turn that the agent sends nothing for, when its caller passed no onConversationLost: the turn goes again on a new session and names no conversation", async () => {
      const state = agent([{ pieces: ["one"] }, { silent: true }, { pieces: ["Written with the whole history."] }, { pieces: ["And again."] }]);
      const s = session({ firstAnswerMs: 100 });
      await turn(s, "first", "auto");
      const before = s.conversationId;
      const { stream, deltas } = await turn(s, "a turn with its whole history", "auto");
      expect(stream.result).toEqual({ value: "Success" });
      expect([stream.conversationLost, deltas.join(""), stream.turnCount]).toEqual([false, "Written with the whole history.", 1]);
      // Sent on the conversation's session, cancelled there, and sent again on a new one as a conversation's first turn.
      expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", "ppt-conversation-1", ""]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-2"]);
      expect(state.cancelled).toEqual([state.items[1]]);
      expect(state.stored[2]).toEqual(PART_KEYS);
      expect(state.chats[2].documentConfig.chatHistoryDocumentId).not.toBe(state.chats[0].documentConfig.chatHistoryDocumentId);
      expect(s.conversationId).not.toBe(before);
      expect([s.turnCount, s.serverConversationId]).toEqual([1, "ppt-conversation-2"]);
      // The new conversation is in the second session, and the next turn goes on in it there.
      let told = false;
      await turn(s, "third", "auto", { onConversationLost: () => { told = true; } });
      expect([told, state.chats[3].conversation.conversationId, fake.sessionOf(state.items[3]!)]).toEqual([false, "ppt-conversation-2", "key-2"]);
    });

    it("has no turn counted when a later turn was to open it on a new session and can't go again", async () => {
      const state = agent([{ pieces: ["one"] }, { silent: true }, { pieces: ["A new conversation's first reply."] }]);
      const s = session({ firstAnswerMs: 100 });
      await turn(s, "first", "auto");
      const stream = await s.run("a turn with its whole history", "auto", undefined, false, [], async () => { throw new Error("no budget for a second signal"); }, {});
      await expect((async () => { for await (const _ of stream) { /* drain */ } })()).rejects.toThrow("no budget for a second signal");
      // Nothing was sent on a second session, and the session has no conversation: the next turn opens one.
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1"]);
      expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
      const next = await turn(s, "again, with its whole history", "auto");
      expect([next.stream.fullText, next.stream.turnCount, state.chats[2].conversation.conversationId]).toEqual(["A new conversation's first reply.", 1, ""]);
    });

    it("is lost for the caller of a later turn alone: a turn that was called while that turn was going goes into a new conversation, and its caller isn't told, though it passed onConversationLost", async () => {
      const state = agent([{ pieces: ["one"] }, { silent: true }, { pieces: ["Without the history."] }]);
      const s = session({ firstAnswerMs: 150 });
      await turn(s, "first", "auto");
      const told: string[] = [];
      const [lost, next] = await Promise.all(["second", "third"].map((text) => turn(s, text, "auto", { onConversationLost: () => { told.push(text); } })));
      expect([lost!.stream.conversationLost, lost!.stream.result, told]).toEqual([true, null, ["second"]]);
      expect([next!.stream.result, next!.stream.fullText, next!.stream.conversationLost]).toEqual([{ value: "Success" }, "Without the history.", false]);
      expect(state.chats.map((chat) => [chat.query, chat.conversation.conversationId])).toEqual([["first", ""], ["second", "ppt-conversation-1"], ["third", ""]]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-2"]);
    });

    it("is reported as lost to a turn's caller once, when the agent names another conversation for the turn and then doesn't begin it", async () => {
      const state = agent([{ pieces: ["one"] }, { begins: false }]);
      const s = session({ firstAnswerMs: 150 });
      await turn(s, "first", "auto");
      let told = 0;
      const stream = await s.run("second", "auto", undefined, false, [], undefined, { onConversationLost: () => { told++; } });
      await fake.until(() => state.chats.length === 2, "the second chat signal");
      // An output of the turn that names a conversation other than the one that the turn was sent into.
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[1].queryId, responseStatus: "partial", sydneyConversationId: "ppt-conversation-other" });
      await fake.until(() => told === 1, "the caller to be told");
      const deltas: string[] = [];
      for await (const d of stream) deltas.push(d);
      // The turn, which its caller didn't stop, wasn't begun in time: it ends with the conversation lost, and the caller isn't told again.
      expect([stream.conversationLost, stream.result, deltas, told]).toEqual([true, null, [], 1]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1"]);
      expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
    });

    describe("a later turn whose signal failed and that is to go again on its session", () => {
      /** The wait for the turn budget before the signal goes again: the session's connection ends during it. */
      const sessionEndsMeanwhile = async () => {
        await endSession();
        return { waitedMs: 0 };
      };

      it("has its conversation lost when that session has ended meanwhile: it isn't sent on the new session under the conversation's ID, and its caller is told", async () => {
        const state = agent([{ pieces: ["one"] }, { apology: { errorCode: 3 } }, { pieces: ["Written with the whole history."] }]);
        const s = session();
        await turn(s, "first", "auto");
        let told = 0;
        const stream = await s.run("second", "auto", undefined, false, [], sessionEndsMeanwhile, { onConversationLost: () => { told++; } });
        const deltas: string[] = [];
        for await (const d of stream) deltas.push(d);
        expect(stream.conversationLost).toBe(true);
        expect([stream.result, deltas, told]).toEqual([null, [], 1]);
        // The signal went once, on the conversation's session.
        expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1"]);
        expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
        // The session that was opened meanwhile takes the history as a new conversation.
        const next = await turn(s, "the history, and second", "auto", { onConversationLost: () => { told++; } });
        expect([next.stream.fullText, told]).toEqual(["Written with the whole history.", 1]);
        expect(state.chats[2].conversation.conversationId).toBe("");
        expect(fake.sessionOf(state.items[2]!)).toBe("key-2");
        expect(fake.uploads.map((upload) => upload.sessionKey)).toEqual(["key-1", "key-2"]);
      });

      it("opens a new conversation on the new session when that session has ended meanwhile and its caller passed no onConversationLost", async () => {
        const state = agent([{ pieces: ["one"] }, { apology: { errorCode: 3 } }, { pieces: ["Written with the whole history."] }]);
        const s = session();
        await turn(s, "first", "auto");
        const stream = await s.run("a turn with its whole history", "auto", undefined, false, [], sessionEndsMeanwhile, {});
        const deltas: string[] = [];
        for await (const d of stream) deltas.push(d);
        expect(stream.result).toEqual({ value: "Success" });
        expect([stream.conversationLost, deltas.join("")]).toEqual([false, "Written with the whole history."]);
        expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", "ppt-conversation-1", ""]);
        expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-2"]);
        expect(state.chats[2].documentConfig.chatHistoryDocumentId).not.toBe(state.chats[0].documentConfig.chatHistoryDocumentId);
        expect([s.turnCount, s.serverConversationId]).toEqual([1, "ppt-conversation-2"]);
      });

      it("goes again on that session, in the conversation, when the session hasn't ended", async () => {
        const state = agent([{ pieces: ["one"] }, { apology: { errorCode: 3 } }, { pieces: ["two"] }]);
        const s = session();
        await turn(s, "first", "auto");
        let told = false;
        const { stream } = await turn(s, "second", "auto", { onConversationLost: () => { told = true; } });
        expect([stream.result, stream.fullText, told]).toEqual([{ value: "Success" }, "two", false]);
        expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", "ppt-conversation-1", "ppt-conversation-1"]);
        expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-1"]);
        expect(fake.uploads).toHaveLength(1);
      });

      it("names no conversation on a third session when it was to open a new one on its second session, which has ended meanwhile", async () => {
        const state = agent([{ pieces: ["one"] }, { silent: true }, { apology: { errorCode: 3 } }, { pieces: ["ok"] }]);
        const s = session({ firstAnswerMs: 100 });
        await turn(s, "first", "auto");
        let waits = 0;
        // The turn waits for the turn budget before each of its two further signals. The second session ends during the second wait.
        const stream = await s.run("a turn with its whole history", "auto", undefined, false, [], async () => (++waits === 2 ? sessionEndsMeanwhile() : { waitedMs: 0 }), {});
        for await (const _ of stream) { /* drain */ }
        expect([stream.result, stream.fullText]).toEqual([{ value: "Success" }, "ok"]);
        expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-1", "key-2", "key-3"]);
        expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", "ppt-conversation-1", "", ""]);
      });
    });

    it("is not lost on its first turn: a first turn that the agent sends nothing for is sent again on a new session, whose store gets the parts", async () => {
      const state = agent([{ silent: true }, { pieces: ["Answered on the second session."] }, { pieces: ["And again."] }]);
      const s = session({ firstAnswerMs: 100 });
      const { stream, deltas } = await turn(s, "hi", "auto");
      expect(deltas.join("")).toBe("Answered on the second session.");
      expect(stream.result).toEqual({ value: "Success" });
      expect(stream.conversationLost).toBe(false);
      expect(state.items.slice(0, 2).map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2"]);
      expect(state.stored[1]).toEqual(PART_KEYS);
      expect(state.chats[1].queryId).not.toBe(state.chats[0].queryId);
      expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", ""]);
      expect(s.turnCount).toBe(1);
      // The conversation is in the second session: the next turn goes on in it there.
      let told = false;
      const next = await turn(s, "again", "auto", { onConversationLost: () => { told = true; } });
      expect([next.stream.fullText, told]).toEqual(["And again.", false]);
      expect(state.chats[2].conversation.conversationId).toBe("ppt-conversation-1");
      expect(fake.sessionOf(state.items[2]!)).toBe("key-2");
      expect(fake.uploads.map((upload) => upload.sessionKey)).toEqual(["key-1", "key-2"]);
    });
  });

  describe("a turn that the agent acknowledges and doesn't begin", () => {
    // The agent acknowledges the signal, says which model serves the turn and sends a `thoughts_hardcoded` chunk,
    // and nothing of its own work on the turn follows (`begins: false`).

    it("is sent again once, on a new session, when it is a conversation's first turn: the first signal is cancelled, that session's connection closed, and the turn ends with the second session's answer", async () => {
      const state = agent([{ begins: false }, { pieces: ["Answered on the second session."] }]);
      const s = session({ firstAnswerMs: 100 });
      const { stream, deltas } = await turn(s, "hi", "auto");
      expect(deltas.join("")).toBe("Answered on the second session.");
      expect(stream.result).toEqual({ value: "Success" });
      expect(stream.conversationLost).toBe(false);
      expect(state.chats.map((chat) => chat.query)).toEqual(["hi", "hi"]);
      expect(state.chats[1].queryId).not.toBe(state.chats[0].queryId);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2"]);
      expect(fake.uploads.map((upload) => [upload.sessionKey, upload.answered])).toEqual([["key-1", 200], ["key-2", 200]]);
      expect(state.stored[1]).toEqual(PART_KEYS);
      await fake.until(() => state.cancelled.length === 1 && fake.openSockets() === 1, "the cancel, and the close of the first session's socket");
      expect(state.cancelled).toEqual([state.items[0]]);
      expect(s.turnCount).toBe(1);
    });

    // The first session's agent named a conversation when it acknowledged the turn. That conversation is in the first
    // session, which is closed: on the second session the turn is still the first of a conversation.
    it("names no conversation when it is sent again, as the first turn of a conversation does", async () => {
      const state = agent([{ begins: false }, { pieces: ["Answered on the second session."] }]);
      const s = session({ firstAnswerMs: 100 });
      let told = false;
      const { stream } = await turn(s, "hi", "auto", { onConversationLost: () => { told = true; } });
      expect([stream.result, stream.conversationLost, told]).toEqual([{ value: "Success" }, false, false]);
      expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", ""]);
    });

    // The first session's outputs named a task and a result. Each turn observed that ended `complete` had an output
    // that names both; this fake answer, the second session's one output, names neither.
    it("is followed by no task update with the first session's task and result when the second session's outputs name none", async () => {
      const state = agent([{ begins: false }, { silent: true }]);
      const stream = await session({ firstAnswerMs: 100 }).run("hi", "auto");
      await fake.until(() => state.chats.length === 2, "the second signal");
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[1].queryId, responseStatus: "complete", sydneyConversationId: "ppt-conversation-2", finalResponse: { assistantResponse: "Answered on the second session." } });
      for await (const _ of stream) { /* read to the end */ }
      expect([stream.result, stream.fullText]).toEqual([{ value: "Success" }, "Answered on the second session."]);
      await new Promise((resolve) => setTimeout(resolve, 100)); // a task update goes right after the turn's result
      expect(state.taskUpdates).toEqual([]);
    });

    it("is sent again 60 s after its signal when the session's options name no other time, also while the server sends another of its phrases", async () => {
      const state = agent([{ begins: false }, { pieces: ["Answered on the second session."] }]);
      fakeTimers();
      let text = "";
      const reading = (async () => { for await (const d of await session().run("hi", "auto")) text += d; })();
      await arrives(() => state.chats.length === 1 && read());
      await seconds(28);
      // As observed: the server sends another phrase about every 30 s while nothing else comes.
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[0].queryId, chunkContent: `${STEP}**Making progress**`, chunkType: "thoughts_hardcoded", responseStatus: "partial" });
      await arrives(read);
      await seconds(28);
      expect(state.chats).toHaveLength(1);
      await seconds(10); // the session looks every 5 s whether the 60 s are over
      await arrives(() => text !== "");
      expect(state.chats).toHaveLength(2);
      await reading;
      expect(text).toBe("Answered on the second session.");
    });

    it("waits for the agent on the second session: it is neither sent a third time nor given up, and ends with the answer when the agent begins it", async () => {
      const state = agent([{ begins: false }, { begins: false }]);
      const s = session({ firstAnswerMs: 100 });
      const stream = await s.run("hi", "auto");
      let text = "";
      let failure: unknown;
      let ended = false;
      const reading = (async () => { for await (const d of stream) text += d; ended = true; })().catch((err: unknown) => { failure = err; });
      await fake.until(() => state.chats.length === 2, "the turn's second signal");
      await new Promise((r) => setTimeout(r, 400)); // four times as long as the first session got
      expect([ended, failure, state.chats.length, fake.of("SessionInitMessage").length]).toEqual([false, undefined, 2, 2]);
      expect(state.cancelled).toEqual([state.items[0]]);
      state.end(1, { answer: "Answered late." });
      await reading;
      expect([failure, text]).toEqual([undefined, "Answered late."]);
      expect(stream.result).toEqual({ value: "Success" });
    });

    // On the second session nothing has come for the turn: the agent there hasn't acknowledged it. A turn that
    // nothing came for on its second session is given up, as one that nothing came for on either session is.
    it("is given up when the second session's agent sends nothing at all for it", async () => {
      const state = agent([{ begins: false }, { silent: true }]);
      // The silence that ends an answered turn is 1.5 s here, so that a turn that waited for that silence would end too.
      const s = session({ firstAnswerMs: 100, turnSilenceMs: 1_500 });
      const stream = await s.run("hi", "auto");
      await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/PowerPoint's agent sent nothing for the turn in \d+ s, on 2 sessions/);
      expect(state.chats).toHaveLength(2);
    });

    it("has its conversation lost when it is a later turn: it ends unanswered, its caller is told, and nothing is sent again", async () => {
      const state = agent([{ pieces: ["one"] }, { begins: false }]);
      const s = session({ firstAnswerMs: 100 });
      await turn(s, "first", "auto");
      let told = 0;
      const { stream, deltas } = await turn(s, "second", "auto", { onConversationLost: () => { told++; } });
      expect(stream.conversationLost).toBe(true);
      expect([stream.result, deltas, told]).toEqual([null, [], 1]);
      await fake.until(() => state.cancelled.length === 1 && fake.openSockets() === 0, "the cancel, and the close of the session's socket");
      expect(state.cancelled).toEqual([state.items[1]]);
      await new Promise((r) => setTimeout(r, 200));
      expect([state.chats.length, fake.of("SessionInitMessage").length]).toEqual([2, 1]);
      expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
    });

    it("is sent again on a new session when its session's connection closes before the agent has begun it, as a first turn that nothing came for is", async () => {
      const state = agent([{ begins: false }, { pieces: ["Answered on the second session."] }]);
      const s = session(); // 60 s for the agent to begin the turn: the connection closes long before that
      const stream = await s.run("hi", "auto");
      // The agent has acknowledged the signal: it named a conversation for the turn.
      await fake.until(() => s.serverConversationId === "ppt-conversation-1", "the agent's acknowledgement");
      fake.reconnect = "no session";
      fake.drop();
      let text = "";
      for await (const d of stream) text += d;
      expect([text, stream.result, stream.conversationLost]).toEqual(["Answered on the second session.", { value: "Success" }, false]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2"]);
      expect(state.chats.map((chat) => chat.conversation.conversationId)).toEqual(["", ""]);
      expect([s.turnCount, s.serverConversationId]).toEqual([1, "ppt-conversation-2"]);
    });

    it("is sent again also when its first signal never left the client: that signal waited for a new socket to a session that was gone", async () => {
      const state = agent([{ pieces: ["one"] }, { begins: false }, { pieces: ["Answered on the third session."] }]);
      // A turn that wasn't sent again would be given up after 1.5 s without an output.
      const s = session({ firstAnswerMs: 150, turnSilenceMs: 1_500 });
      await turn(s, "first", "auto");
      // The session's socket closes, and a new conversation's first turn comes while the client connects to the session again.
      s.newConversation();
      fake.reconnect = "no session";
      fake.reconnectDelayMs = 100;
      fake.drop();
      await fake.until(() => fake.of("SessionInitMessage").length === 2, "the reconnect's session init");
      const { stream } = await turn(s, "second", "auto");
      expect([stream.result, stream.fullText]).toEqual([{ value: "Success" }, "Answered on the third session."]);
      // Of the turn's three signals the server got two, on the two sessions that were opened for it.
      expect(state.chats.map((chat) => chat.query)).toEqual(["first", "second", "second"]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2", "key-3"]);
    });

    it("has its conversation lost when it is a later turn and its session's connection closes before the agent has begun it: its caller is told, and nothing is sent again", async () => {
      const state = agent([{ pieces: ["one"] }, { begins: false }]);
      const s = session();
      await turn(s, "first", "auto");
      let told = 0;
      const stream = await s.run("second", "auto", undefined, false, [], undefined, { onConversationLost: () => { told++; } });
      // The agent has acknowledged the signal: it said which model serves the turn.
      await fake.until(() => stream.contentOrigin === "PowerPoint/Sonnet55", "the agent's acknowledgement");
      fake.reconnect = "no session";
      fake.drop();
      const deltas: string[] = [];
      for await (const d of stream) deltas.push(d);
      expect(stream.conversationLost).toBe(true);
      expect([stream.result, deltas, told]).toEqual([null, [], 1]);
      expect(state.chats).toHaveLength(2);
      expect([s.turnCount, s.serverConversationId]).toEqual([0, ""]);
    });

    it("isn't sent again, and keeps its session, when its caller has stopped it and the wait for its beginning ends before the agent answers the cancel", async () => {
      const state = agent([{ begins: false }, { pieces: ["Never asked for."] }]);
      fake.onCancel = () => {}; // the agent doesn't answer the cancel: the stream ends 3 s after it
      const stop = new AbortController();
      fakeTimers();
      const stream = await session({ firstAnswerMs: 1_000 }).run("hi", "auto", stop.signal);
      await arrives(() => stream.contentOrigin === "PowerPoint/Sonnet55"); // the agent has acknowledged the signal
      stop.abort();
      const reading = (async () => { for await (const _ of stream) { /* drain */ } })();
      await seconds(4);
      await reading;
      expect(stream.result).toBeNull();
      expect([state.chats.length, fake.of("SessionInitMessage").length, fake.openSockets()]).toEqual([1, 1, 1]);
    });
  });

  describe("a session whose store takes no upload", () => {
    it("is closed, and a second session is opened for the turn: it gets the permission check and the parts, and the turn is answered there", async () => {
      const state = agent([{ pieces: ["Answered on the second session."] }]);
      fake.uploadAnswer = (upload) => (upload.sessionKey === "key-1" ? 500 : 200);
      vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] }); // the waits between an upload's three tries
      const running = turn(session(), "hi", "auto");
      await passUntil(() => fake.uploads.length === 4);
      vi.useRealTimers();
      const { stream, deltas } = await running;
      expect(deltas).toEqual(["Answered on the second session."]);
      expect(stream.result).toEqual({ value: "Success" });
      expect(fake.uploads.map((upload) => [upload.sessionKey, upload.answered])).toEqual([["key-1", 500], ["key-1", 500], ["key-1", 500], ["key-2", 200]]);
      expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, undefined]);
      expect(fake.signals(PERMISSION_SIGNAL)).toHaveLength(2);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-2"]);
      expect(state.stored[0]).toEqual(PART_KEYS);
      await fake.until(() => fake.openSockets() === 1, "the close of the first session's socket");
    });

    it("fails the turn when the second session's store takes none either: both connections are closed, and the next turn opens a session anew", async () => {
      const state = agent([{ pieces: ["Answered on the third session."] }]);
      fake.uploadAnswer = () => 500;
      const s = session();
      vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
      let failure: Error | undefined;
      void s.run("hi", "auto").then(() => { failure = new Error("the turn was sent"); }, (err: Error) => { failure = err; });
      await passUntil(() => failure !== undefined);
      vi.useRealTimers();
      expect(failure?.message).toBe("AugLoop: HTTP 500 putting 11 blob(s) into the session's store");
      // Two sessions, each with its permission check and the three tries of its upload.
      expect(fake.uploads.map((upload) => [upload.sessionKey, upload.answered])).toEqual([["key-1", 500], ["key-1", 500], ["key-1", 500], ["key-2", 500], ["key-2", 500], ["key-2", 500]]);
      expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, undefined]);
      expect(fake.signals(PERMISSION_SIGNAL)).toHaveLength(2);
      await fake.until(() => fake.openSockets() === 0, "the close of both sockets");
      expect(state.chats).toEqual([]);
      fake.uploadAnswer = () => 200;
      const { stream } = await turn(s, "again", "auto");
      expect(stream.result).toEqual({ value: "Success" });
      expect(stream.fullText).toBe("Answered on the third session.");
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-3"]);
      expect(fake.uploads.at(-1)).toMatchObject({ sessionKey: "key-3", answered: 200 });
    });

    it("is also one whose answer to the upload names fewer parts than the presentation has: a second session is opened, and the turn fails when that one answers so too", async () => {
      const state = agent([{ pieces: ["Never asked for."] }]);
      fake.uploadedPartsCount = 10;
      await expect(session().run("hi", "auto")).rejects.toThrow("PowerPoint's session took 10 of the blank presentation's 11 parts");
      // Each upload was answered, so none was tried again: one on each of the two sessions.
      expect(fake.uploads.map((upload) => [upload.sessionKey, upload.answered])).toEqual([["key-1", 200], ["key-2", 200]]);
      await fake.until(() => fake.openSockets() === 0, "the close of both sockets");
      expect(state.chats).toEqual([]);
    });

    it("gets no second session when the turn's caller aborts during the upload: the turn rejects at once", async () => {
      const state = agent([{ pieces: ["Never asked for."] }]);
      const stop = new AbortController();
      let aborted = 0;
      fake.uploadAnswer = () => { aborted = Date.now(); stop.abort(); return 500; };
      await expect(session().run("hi", "auto", stop.signal)).rejects.toThrow(/abort/i);
      expect(Date.now() - aborted).toBeLessThan(400); // without the 500 ms before an upload's second try
      await fake.until(() => fake.openSockets() === 0, "the socket's close");
      expect(fake.of("SessionInitMessage")).toHaveLength(1);
      expect(fake.uploads).toHaveLength(1);
      expect(state.chats).toEqual([]);
    });
  });

  describe("a session's preparation", () => {
    it("ends with a second session when the first one's connection has closed meanwhile, though its store took the upload: the turn is answered on the second", async () => {
      const state = agent([{ pieces: ["Answered on the second session."] }]);
      let prepared = 0;
      // The first session's upload is answered, and its connection ends before the preparation does.
      const workflow: OfficeAgentWorkflow = {
        ...POWERPOINT_WORKFLOW,
        async prepare(app, c, signal) {
          await POWERPOINT_WORKFLOW.prepare!(app, c, signal);
          if (++prepared === 1) await endSession();
        },
      };
      const app: OfficeAgentApp = { ...POWERPOINT_AGENT, workflow };
      const s = new OfficeAgentSession(app, { getToken: async () => "entra-token", saveHistory: true });
      sessions.push(s);
      const { stream, deltas } = await turn(s, "hi", "auto");
      expect(deltas).toEqual(["Answered on the second session."]);
      expect(stream.result).toEqual({ value: "Success" });
      expect(fake.uploads.map((upload) => [upload.sessionKey, upload.answered])).toEqual([["key-1", 200], ["key-2", 200]]);
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-2"]);
      expect(fake.signals(PERMISSION_SIGNAL)).toHaveLength(2);
    });

    it("ends with no connection open when `close` is called meanwhile: the turn rejects, and its signal isn't sent", async () => {
      const state = agent([{ pieces: ["Never asked for."] }]);
      const s = session();
      fake.uploadAnswer = () => { s.close(); return 200; };
      await expect(s.run("hi", "auto")).rejects.toThrow("PowerPoint's session was closed while it was being opened or prepared");
      await fake.until(() => fake.openSockets() === 0, "the close of the connection");
      expect([state.chats.length, fake.uploads.length, fake.of("SessionInitMessage").length]).toEqual([0, 1, 1]);
    });

    it("ends without a second session when `close` is called meanwhile and the store takes too few of the parts: the turn rejects, and its signal isn't sent", async () => {
      const state = agent([{ pieces: ["Never asked for."] }]);
      const s = session();
      fake.uploadedPartsCount = 10;
      fake.uploadAnswer = () => { s.close(); return 200; };
      await expect(s.run("hi", "auto")).rejects.toThrow("PowerPoint's session took 10 of the blank presentation's 11 parts");
      await fake.until(() => fake.openSockets() === 0, "the close of the connection");
      expect([state.chats.length, fake.uploads.length, fake.of("SessionInitMessage").length]).toEqual([0, 1, 1]);
    });

    it.each([["first", 1], ["second", 2]])("ends with no connection open when `close` is called before it, while the turn's %s connection opens: the turn rejects, and its signal isn't sent", async (_which, opened) => {
      const state = agent([{ pieces: ["Never asked for."] }]);
      const s = session();
      // A second connection opens when the store of the first session takes too few of the parts.
      if (opened === 2) fake.uploadedPartsCount = 10;
      fake.onMessage = () => {
        if (fake.of("SessionInitMessage").length < opened) return;
        // The first message on that connection has come, and the client waits for its answer.
        fake.onMessage = () => {};
        fake.uploadedPartsCount = null;
        s.close();
      };
      await expect(s.run("hi", "auto")).rejects.toThrow("PowerPoint's session was closed while it was being opened or prepared");
      await fake.until(() => fake.openSockets() === 0, "the close of the connection");
      expect([state.chats.length, fake.of("SessionInitMessage").length]).toEqual([0, opened]);
    });
  });

  describe("the account's permissions", () => {
    it("are asked for once when a session opens, with PowerPoint's own signal, which has no fields", async () => {
      agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      await turn(s, "first", "auto");
      await turn(s, "second", "auto");
      expect(fake.signals(PERMISSION_SIGNAL)).toEqual([{ H_: { T_: PERMISSION_SIGNAL, B_: PLAIN_SIGNAL } }]);
      const order = fake.of("SyncMessage").map((m) => m.ops[0].parentPath[1]);
      expect(order.indexOf(PERMISSION_SIGNAL)).toBeLessThan(order.indexOf(CHAT_SIGNAL));
      expect(fake.signals("AugLoop_OfficeAgent_OfficeAgentGetUserPermissionsSignal")).toEqual([]);
    });

    it("are logged as the agent answers them, a refusal too, and the turn goes in both cases", async () => {
      const dir = mkdtempSync(join(tmpdir(), "powerpoint-agent-log-"));
      const file = join(dir, "debug.log");
      vi.stubEnv("M365_DEBUG", "1");
      vi.stubEnv("M365_LOG_FILE", file);
      vi.resetModules(); // the logger reads these when it loads
      try {
        const { OfficeAgentSession: Logged } = await import("./office-agent.js");
        const { POWERPOINT_AGENT: logged } = await import("./powerpoint-agent.js");
        for (const forbidden of [undefined, { reason: "the fake's own reason" }]) {
          const state = agent([{ pieces: ["Answered."] }], {}, forbidden);
          const s = new Logged(logged, { getToken: async () => "entra-token", saveHistory: true });
          try {
            const stream = await s.run("hi", "auto");
            let text = "";
            for await (const d of stream) text += d;
            expect([text, stream.result]).toEqual(["Answered.", { value: "Success" }]);
            expect(state.chats).toHaveLength(1);
          } finally {
            s.close();
          }
        }
        const lines = readFileSync(file, "utf8");
        expect(lines).toMatch(/PowerPoint's agent, the account's permissions: isWebSearchEnabled=true, isEnterpriseSearchEnabled=true, isImageGenEnabledByPolicy=true/);
        expect(lines).toMatch(/PowerPoint's agent refuses the account \(\{"reason":"the fake's own reason"\}\)/);
      } finally {
        vi.unstubAllEnvs();
        vi.resetModules();
        rmSync(dir, { recursive: true, force: true });
      }
    });
  });

  describe("the debug log", () => {
    it("has a reader's failure at a turn's end in a form that the turn budget doesn't read as a turn sent", async () => {
      const dir = mkdtempSync(join(tmpdir(), "powerpoint-agent-log-"));
      const file = join(dir, "debug.log");
      vi.stubEnv("M365_DEBUG", "1");
      vi.stubEnv("M365_LOG_FILE", file);
      vi.resetModules(); // the logger reads these when it loads
      try {
        const { OfficeAgentSession: Logged } = await import("./office-agent.js");
        const { POWERPOINT_AGENT: logged, POWERPOINT_WORKFLOW: workflow } = await import("./powerpoint-agent.js");
        agent([{ pieces: ["Answered."] }]);
        // PowerPoint's workflow, with a reader that fails when its turn has ended.
        const failing: OfficeAgentApp = {
          ...logged,
          workflow: { ...workflow, turn: (t) => ({ ...workflow.turn(t), ended: () => { throw new Error("the reader failed at the turn's end"); } }) },
        };
        const s = new Logged(failing, { getToken: async () => "entra-token", saveHistory: true });
        try {
          const stream = await s.run("hi", "auto");
          let text = "";
          for await (const d of stream) text += d;
          expect([text, stream.result]).toEqual(["Answered.", { value: "Success" }]);
        } finally {
          s.close();
        }
        const lines = readFileSync(file, "utf8");
        expect(lines).toMatch(/Turn 0 of PowerPoint's agent: the reader failed at the turn's end/);
        // One turn was sent, and one line of the log is a turn to the turn budget.
        expect(parseEvents(lines).filter((event) => event.kind === "turn")).toHaveLength(1);
      } finally {
        vi.unstubAllEnvs();
        vi.resetModules();
        rmSync(dir, { recursive: true, force: true });
      }
    });
  });

  describe("the model contract", () => {
    /** An entry that M365 bills by Copilot credits, for an account that can't pay with them. */
    const UNPAID = { availabilityState: "disabled_by_billing", isUbb: true, restriction: { reason: "billing_access_denied", allowanceType: "credits", accessDenied: { reason: "not_entitled" } } };
    /** What the contract says of an entry with an allowance, as observed: the turns used of the turns of a day. */
    const used = (usedAllowance: number, totalAllowance: number) => ({ usageDetails: { limitingPeriod: "daily", allowanceType: "turn", usedAllowance, totalAllowance } });

    it("is asked with PowerPoint's own signal before a turn's signal, about the picker's entries by their model IDs, and not for a turn on Auto", async () => {
      const state = agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const s = session();
      await turn(s, "first", "auto");
      expect(state.contracts).toEqual([]);
      await turn(s, "second", "claude-sonnet-5.5");
      expect(state.contracts).toHaveLength(1);
      const [asked] = fake.signals(CONTRACT_SIGNAL);
      expect(asked.H_).toEqual({ T_: CONTRACT_SIGNAL, B_: PLAIN_SIGNAL });
      expect(asked.appName).toBe("powerpoint");
      expect(asked.models.map((m: { modelId: string }) => m.modelId)).toEqual(POWERPOINT_MODELS.filter((m) => m.listed && m.selectedModel !== "Auto").map((m) => m.selectedModel));
      expect(asked.models.some((m: object) => "entryId" in m)).toBe(false);
      // The signal's item has the ID of the ask's request, and the answer is found by that ID.
      const operation = fake.of("SyncMessage").flatMap((m) => m.ops).find((op: any) => op.parentPath[1] === CONTRACT_SIGNAL);
      expect(operation.items[0].id).toBe(asked.requestId);
      const order = fake.of("SyncMessage").map((m) => m.ops[0].parentPath[1]);
      expect(order.indexOf(CONTRACT_SIGNAL)).toBeLessThan(order.lastIndexOf(CHAT_SIGNAL));
      expect(fake.signals("AugLoop_OfficeAgent_OfficeAgentGetModelContractSignal")).toEqual([]);
    });

    it("refuses a later turn on an entry that it marks as billed by credits that the account can't pay with: Forbidden, and the turn isn't sent", async () => {
      const [billed] = POWERPOINT_MODELS.filter((m) => m.credits);
      const state = agent([{ status: "error_internal_error" }, { pieces: ["Never asked for."] }], { [billed!.selectedModel]: UNPAID });
      const s = session();
      expect(officeAgentRefuses(POWERPOINT_AGENT, billed!.base)).toBe(false); // the contract hasn't been asked
      // The entry's first turn asks about the entry, which the picker hasn't got, and goes.
      const first = await turn(s, "hi", billed!.base);
      expect(first.stream.result).toEqual({ value: "InternalError", errorCode: "error_internal_error" });
      expect(state.contracts[0].models.at(-1)).toMatchObject({ modelId: billed!.selectedModel });
      expect(officeAgentRefuses(POWERPOINT_AGENT, billed!.base)).toBe(true);
      const second = await turn(s, "hi", billed!.base);
      expect(second.stream.result).toMatchObject({ value: "Forbidden", errorCode: "billing_access_denied" });
      expect(second.stream.result!.message).toContain("PowerPoint's model contract marks it disabled_by_billing");
      expect(state.chats).toHaveLength(1);
      expect(s.turnCount).toBe(1);
    });

    it("gives the count of an allowance of the day as the contract names it, which an answered turn that the proxy sent doesn't lower; at 0 the allowance is used up for an account that can't pay with credits", async () => {
      vi.useFakeTimers({ toFake: ["Date"], now: Date.parse("2026-12-23T10:00:00Z") }); // every turn is in one UTC day
      const [billed] = POWERPOINT_MODELS.filter((m) => m.credits);
      const state = agent([{ status: "error_internal_error" }, { pieces: ["a"] }, { pieces: ["b"] }], { Opus55Med: used(38, 40), Sonnet55: used(80, 80), [billed!.selectedModel]: UNPAID });
      const s = session();
      // The picker has no entry billed by credits: the ask of a turn on such an entry is what says whether the account can pay with them.
      await turn(s, "hi", billed!.base);
      const first = await turn(s, "hi", "claude-opus-5.5");
      // What the contract says is left: the turn that was answered took nothing from it.
      expect(first.stream.metering).toEqual({ ClaudeOpus55QueryDailyPowerPoint: 2, ClaudeSonnet55DailyPowerPoint: 0 });
      await turn(s, "hi", "claude-opus-5.5");
      expect(allowancesLeft("ppt")).toEqual({ ClaudeOpus55QueryDailyPowerPoint: 2, ClaudeSonnet55DailyPowerPoint: 0 });
      expect(officeAgentUsedUp(POWERPOINT_AGENT, "claude-opus-5.5")).toBeNull();
      // The contract's count of the other allowance is at 0.
      expect(officeAgentUsedUp(POWERPOINT_AGENT, "claude-sonnet-5.5")).toMatchObject({ window: "day", message: expect.stringContaining("the model contract's count of PowerPoint Sonnet 5.5") });
      expect(officeAgentUsedUp(POWERPOINT_AGENT, "Sonnet55")).toMatchObject({ window: "day" });
      for (const model of ["claude-opus-5.5", "claude-sonnet-5.6", "gpt-6.2-sol", "auto"]) expect(officeAgentUsedUp(POWERPOINT_AGENT, model), model).toBeNull();
      expect(state.chats).toHaveLength(3);
      // Nothing is counted on an allowance of Word's agent or of Excel's agent.
      expect([allowancesLeft("word") ?? {}, allowancesLeft("excel") ?? {}]).toEqual([{}, {}]);
    });

    it("gives a count that an answered turn lowers by one, and a failed one by none, where the entry's budget is one that the proxy's turns lower: the session counts the turns of every workflow", async () => {
      vi.useFakeTimers({ toFake: ["Date"], now: Date.parse("2026-12-23T10:00:00Z") });
      // PowerPoint's two budgets keep the contract's count (`ownTurns: false`), so the entry has a budget of Excel's agent here.
      const app: OfficeAgentApp = { ...POWERPOINT_AGENT, backend: "excel", models: POWERPOINT_MODELS.map((m) => ({ ...m, budget: m.base === "claude-opus-5.5" ? ("excel-opus-5.5" as const) : undefined })) };
      agent([{ pieces: ["a"] }, { status: "error_internal_error" }], { Opus55Med: used(3, 40) });
      const s = new OfficeAgentSession(app, { getToken: async () => "entra-token", saveHistory: true });
      sessions.push(s);
      const answered = await turn(s, "hi", "claude-opus-5.5");
      const failed = await turn(s, "hi", "claude-opus-5.5");
      expect([answered.stream.result?.value, failed.stream.result?.value]).toEqual(["Success", "InternalError"]);
      expect([answered.stream.metering, failed.stream.metering]).toEqual([{ ClaudeOpus55QueryDailyExcel: 36 }, { ClaudeOpus55QueryDailyExcel: 36 }]);
    });

    it("is read without a turn: one ask with PowerPoint's signal on a separate connection, and the counts are kept as a turn's ask keeps them", async () => {
      const state = agent([], { Opus55Med: used(16, 40), Sonnet55: used(17, 80) });
      const entries = await readOfficeAgentContract(POWERPOINT_AGENT, { getToken: async () => "entra-token" });
      await fake.until(() => fake.openSockets() === 0, "the close of the connection");
      // Each allowance is that of an entry of the picker, so one ask has every count.
      expect(state.contracts).toHaveLength(1);
      expect(fake.signals(CONTRACT_SIGNAL)).toHaveLength(1);
      expect(fake.of("SessionInitMessage")).toHaveLength(1);
      // No turn went, and nothing was put into the session's store for one.
      expect([state.chats.length, fake.uploads.length]).toEqual([0, 0]);
      expect(entries.map((e) => e.modelId)).toEqual(["Sonnet55", "Sonnet56", "Opus55Med", "Gpt62Sol"]);
      expect(entries.find((e) => e.modelId === "Opus55Med")).toEqual({ modelId: "Opus55Med", base: "claude-opus-5.5", state: "available", credits: false, budget: "powerpoint-opus-5.5", count: { period: "daily", unit: "turns", used: 16, total: 40, left: 24 } });
      expect(entries.find((e) => e.modelId === "Sonnet55")).toEqual({ modelId: "Sonnet55", base: "claude-sonnet-5.5", state: "available", credits: false, budget: "powerpoint-sonnet-5.5", count: { period: "daily", unit: "turns", used: 17, total: 80, left: 63 } });
      expect(entries.find((e) => e.modelId === "Gpt62Sol")).toEqual({ modelId: "Gpt62Sol", base: "gpt-6.2-sol", state: "available", credits: false });
      expect(allowancesLeft("ppt")).toEqual({ ClaudeOpus55QueryDailyPowerPoint: 24, ClaudeSonnet55DailyPowerPoint: 63 });
    });
  });

  describe("a turn whose agent sends nothing for a long time", () => {
    it.each(["max", "xhigh"])("at the level %s, goes on through 20 minutes without an output, with the contract asked every 5 minutes and the connection open, and ends with its answer", async (level) => {
      // The agent begins the turn and then sends nothing, until the test sends the last output.
      const state = agent([{ status: null }]);
      // An idle time shorter than the turn's silence: a connection with a turn going on isn't idle.
      const s = session({ idleCloseMs: 10 * 60_000 });
      fakeTimers();
      let text = "";
      let stream: Awaited<ReturnType<OfficeAgentSession["run"]>> | undefined;
      let failure: unknown;
      const reading = (async () => {
        stream = await s.run("a hard question", "claude-opus-5.5", undefined, false, [], undefined, { reasoningEffort: level });
        for await (const d of stream) text += d;
      })().catch((err: unknown) => { failure = err; });
      await arrives(() => state.chats.length === 1 && read());
      expect(state.chats[0].effort).toBe(level);
      const asked = state.contracts.length; // the ask before the turn's signal
      await minutes(20);
      expect([failure, text, stream?.result]).toEqual([undefined, "", null]);
      expect(fake.openSockets()).toBe(1);
      // The asks during the turn: PowerPoint's contract signal, 5 minutes apart.
      expect(state.contracts.length - asked).toBeGreaterThanOrEqual(3);
      expect(state.contracts.length - asked).toBeLessThanOrEqual(4);
      expect(fake.signals(CONTRACT_SIGNAL)).toHaveLength(state.contracts.length);
      expect(state.contracts.every((contract) => contract.appName === "powerpoint")).toBe(true);
      expect([state.chats.length, state.cancelled.length, fake.of("SessionInitMessage").length]).toEqual([1, 0, 1]);
      state.end(0, { answer: "The answer, 20 minutes later." });
      await arrives(() => text !== "");
      await reading;
      expect([failure, text]).toEqual([undefined, "The answer, 20 minutes later."]);
      expect(stream!.result).toEqual({ value: "Success" });
      // The idle time counts from the end of the turn.
      await minutes(9.5);
      expect(fake.openSockets()).toBe(1);
      await minutes(1);
      await arrives(() => fake.openSockets() === 0);
      expect(fake.openSockets()).toBe(0);
    });

    it("is never sent again once a sign of the agent's work on it has come in time, however long the turn then takes", async () => {
      // The agent's first outputs come after 30 ms, the first sign of its work among them, and then nothing until the test sends the last output.
      const state = agent([{ delayMs: 30, status: null }]);
      const s = session({ firstAnswerMs: 300 });
      const stream = await s.run("hi", "auto");
      let text = "";
      const reading = (async () => { for await (const d of stream) text += d; })();
      await new Promise((r) => setTimeout(r, 900)); // three times the session's wait for a turn's beginning
      expect([text, state.chats.length, state.cancelled.length, fake.of("SessionInitMessage").length]).toEqual(["", 1, 0, 1]);
      state.end(0, { answer: "Answered after a long while." });
      await reading;
      expect(text).toBe("Answered after a long while.");
      expect(stream.result).toEqual({ value: "Success" });
    });

    it("is given up, and its signal cancelled, when the silence is longer than the session waits for an answered turn", async () => {
      const state = agent([{ status: null }]);
      const stream = await session({ turnSilenceMs: 150 }).run("hi", "auto");
      await expect(stream[Symbol.asyncIterator]().next()).rejects.toThrow(/PowerPoint's agent sent nothing for \d+ min/);
      await fake.until(() => state.cancelled.length === 1, "the cancel");
      expect(state.cancelled).toEqual([state.items[0]]);
      // Sent once, on one session: the agent had begun the turn, so it wasn't sent again.
      expect(state.chats).toHaveLength(1);
      expect(fake.of("SessionInitMessage")).toHaveLength(1);
    });
  });

  describe("a conversation's chat in the user's Copilot history", () => {
    /** A token for the history's requests, with made-up claims. */
    const chatToken = `h.${Buffer.from(JSON.stringify({ oid: "oid-1", tid: "tid-1", aud: "test", iss: "test", exp: 9_999_999_999 })).toString("base64url")}.s`;
    let calls: Array<{ url: string; method: string; headers: Record<string, string>; body: any }>;
    beforeEach(() => {
      calls = [];
      const toTheFake = globalThis.fetch;
      // The requests to the history are answered here, and none leaves the machine. An upload goes to the fake with the real `fetch`.
      vi.stubGlobal("fetch", vi.fn(async (url: string | URL, init: RequestInit = {}) => {
        if (new URL(String(url)).hostname === "127.0.0.1") return toTheFake(url, init);
        init.signal?.throwIfAborted(); // as fetch does, before it sends anything
        const body = init.body ? JSON.parse(String(init.body)) : undefined;
        calls.push({ url: String(url), method: init.method ?? "GET", headers: init.headers as Record<string, string>, body });
        return Response.json({ conversationIdsDeleted: body?.conversationIdsToDelete ?? [] });
      }));
    });
    // A session that is closed asks for the deletion of a chat that is still due: that request is answered here too.
    afterEach(async () => {
      for (const s of sessions) s.close();
      sessions = [];
      await officeAgentChatDeletionsSettled();
      vi.unstubAllGlobals();
    });

    it("is deleted after the turn, by the server's ID for the conversation, from the list that PowerPoint's history pane reads", async () => {
      expect(officeAgentHistoryList(POWERPOINT_AGENT)).toMatchObject({ source: "powerpoint", productThreadType: "PowerPoint", threadType: "appchat", scenario: "PowerPointSidepaneWorkCopilot" });
      agent([{ pieces: ["ok"] }]);
      const s = session({ saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken });
      await turn(s, "hi", "auto");
      await officeAgentChatDeletionsSettled();
      expect(fake.uploads).toHaveLength(1);
      expect(calls).toHaveLength(1);
      expect(calls[0]).toMatchObject({ url: "https://substrate.office.com/m365Copilot/DeleteConversation", method: "POST" });
      expect(calls[0].body).toMatchObject({ conversationIdsToDelete: [s.serverConversationId], source: "powerpoint" });
      expect(s.serverConversationId).toBe("ppt-conversation-1");
      expect(calls[0].headers).toMatchObject({ Authorization: `Bearer ${chatToken}`, "X-Scenario": "PowerPointSidepaneWorkCopilot", "X-AnchorMailbox": "Oid:oid-1@tid-1" });
    });

    it("is deleted for both conversations of a first turn that went to a second session: the one that the first session's agent named, and the one that answered", async () => {
      agent([{ begins: false }, { pieces: ["ok"] }]);
      const s = session({ firstAnswerMs: 100, saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken });
      await turn(s, "hi", "auto");
      await officeAgentChatDeletionsSettled();
      expect(s.serverConversationId).toBe("ppt-conversation-2");
      expect(calls.flatMap((call) => call.body.conversationIdsToDelete as string[]).sort()).toEqual(["ppt-conversation-1", "ppt-conversation-2"]);
    });

    it("is deleted for both conversations of a later turn that opened a new one on a second session: the one that the turn was sent into, and the one that answered", async () => {
      agent([{ pieces: ["one"] }, { begins: false }, { pieces: ["ok"] }]);
      const s = session({ firstAnswerMs: 100, saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken });
      await turn(s, "first", "auto");
      await officeAgentChatDeletionsSettled();
      expect(calls.flatMap((call) => call.body.conversationIdsToDelete as string[])).toEqual(["ppt-conversation-1"]);
      // The next turn is sent into the first conversation before it goes again, so the deletion of that conversation's chat is asked for again.
      await turn(s, "a turn with its whole history", "auto");
      await officeAgentChatDeletionsSettled();
      expect(s.serverConversationId).toBe("ppt-conversation-2");
      expect(calls.flatMap((call) => call.body.conversationIdsToDelete as string[])).toEqual(["ppt-conversation-1", "ppt-conversation-1", "ppt-conversation-2"]);
    });

    it("is deleted for each conversation of a later turn that opened a new one on a second session: the one that the turn was sent into, another one that the first session's agent named for it, and the one that answered", async () => {
      const state = agent([{ pieces: ["one"] }, { begins: false }, { pieces: ["ok"] }]);
      const s = session({ firstAnswerMs: 300, saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken });
      await turn(s, "first", "auto");
      await officeAgentChatDeletionsSettled();
      const stream = await s.run("a turn with its whole history", "auto");
      await fake.until(() => state.chats.length === 2, "the second chat signal");
      // Not observed: the agent names another conversation than the one that the turn was sent into.
      fake.annotate(OUTPUT, { taskId: "", resultId: "", clientCorrelationId: "", queryId: state.chats[1].queryId, responseStatus: "partial", sydneyConversationId: "ppt-conversation-other" });
      for await (const _ of stream) { /* drain */ }
      await officeAgentChatDeletionsSettled();
      expect(s.serverConversationId).toBe("ppt-conversation-2");
      const [first, ...later] = calls.flatMap((call) => call.body.conversationIdsToDelete as string[]);
      expect([first, later.sort()]).toEqual(["ppt-conversation-1", ["ppt-conversation-1", "ppt-conversation-2", "ppt-conversation-other"]]);
    });

    it("is deleted for a conversation that is lost at a later turn before the deletion was due: the turn isn't sent, and the deletion that it put off is asked for", async () => {
      agent([{ pieces: ["one"] }]);
      const s = session({ saveHistory: false, deleteDelayMs: 400, getChatToken: async () => chatToken });
      await turn(s, "first", "auto");
      await endSession();
      const lost = await turn(s, "second", "auto", { onConversationLost: () => {} });
      expect(lost.stream.conversationLost).toBe(true);
      await officeAgentChatDeletionsSettled();
      expect(calls.flatMap((call) => call.body.conversationIdsToDelete as string[])).toEqual(["ppt-conversation-1"]);
    });

    it("has its deletion asked for again after a later turn that the agent doesn't begin, which ends with the conversation lost", async () => {
      agent([{ pieces: ["one"] }, { begins: false }]);
      const s = session({ firstAnswerMs: 100, saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken });
      await turn(s, "first", "auto");
      await officeAgentChatDeletionsSettled();
      const lost = await turn(s, "second", "auto", { onConversationLost: () => {} });
      expect(lost.stream.conversationLost).toBe(true);
      await officeAgentChatDeletionsSettled();
      expect(calls.flatMap((call) => call.body.conversationIdsToDelete as string[])).toEqual(["ppt-conversation-1", "ppt-conversation-1"]);
    });

    it("is never deleted for a conversation that the session was given, in its option or in the field of the chat signal that names the conversation: that chat may be one of the user's chats", async () => {
      agent([{ pieces: ["one"] }, { pieces: ["two"] }]);
      const options = { saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken };
      // PowerPoint's signal names its conversation in `conversation.conversationId`, and the agent answers under that ID.
      const named = session({ ...options, signalFields: { conversation: { conversationId: "a-chat-of-the-user", messages: [] } } });
      await turn(named, "hi", "auto");
      expect(named.serverConversationId).toBe("a-chat-of-the-user");
      const resumed = session({ ...options, conversationId: "another-chat-of-the-user" });
      await turn(resumed, "hi", "auto");
      expect(resumed.serverConversationId).toBe("another-chat-of-the-user");
      await officeAgentChatDeletionsSettled();
      expect(calls).toEqual([]);
    });

    it("is not deleted for a conversation that the session was given when a turn that was sent into it goes again on a second session", async () => {
      const state = agent([{ begins: false }, { pieces: ["ok"] }, { pieces: ["one"] }, { begins: false }, { pieces: ["ok"] }]);
      const options = { firstAnswerMs: 100, saveHistory: false, deleteDelayMs: 10, getChatToken: async () => chatToken };
      // Given in the option: the session has the conversation's ID when its first turn goes.
      const resumed = session({ ...options, conversationId: "a-chat-of-the-user" });
      await turn(resumed, "hi", "auto");
      // Given in the signal's field: the session has the ID once its first turn is answered.
      const named = session({ ...options, signalFields: { conversation: { conversationId: "another-chat-of-the-user", messages: [] } } });
      await turn(named, "first", "auto");
      await turn(named, "second", "auto");
      expect(state.items.map((item) => fake.sessionOf(item))).toEqual(["key-1", "key-2", "key-3", "key-3", "key-4"]);
      expect([resumed.serverConversationId, named.serverConversationId]).toEqual(["a-chat-of-the-user", "another-chat-of-the-user"]);
      await officeAgentChatDeletionsSettled();
      expect(calls).toEqual([]);
    });

    it("stays in the history when the session is to keep its chats", async () => {
      agent([{ pieces: ["ok"] }]);
      await turn(session({ saveHistory: true, deleteDelayMs: 10, getChatToken: async () => chatToken }), "hi", "auto");
      await officeAgentChatDeletionsSettled();
      expect(calls).toEqual([]);
    });
  });

  describe("the session's connection", () => {
    it("is opened with the 754 flights and without a file, and activates the six annotation types that the proxy reads", async () => {
      agent([{ pieces: ["ok"] }]);
      await turn(session(), "hi", "auto");
      const [init] = fake.of("SessionInitMessage");
      expect(init.clientMetadata.flights).toBe(POWERPOINT_FLIGHTS.map((flight) => `${flight};`).join(""));
      // The session init of PowerPoint's editor names the open file in `fileUrl` and `downloadUrl`.
      expect(keysIn(init).filter((key) => /url/i.test(key))).toEqual([]);
      expect(fake.of("AnnotationActivationMessage").map((m) => m.annotationType)).toEqual([OUTPUT, EDIT, `${POWERPOINT}UserAllowedAnnotation`, `${POWERPOINT}ForbiddenAnnotation`, CONTRACT, OFFICE_AGENT_MODEL_ADJUSTED]);
    });

    it("stays open for an hour after a turn, for the conversation that the agent keeps in the session, and closes then", async () => {
      agent([{ pieces: ["one"] }]);
      const s = session();
      fakeTimers();
      let text = "";
      const reading = (async () => { for await (const d of await s.run("hi", "auto")) text += d; })();
      await arrives(() => text !== "");
      await reading;
      await minutes(59.5);
      expect(fake.openSockets()).toBe(1);
      await minutes(1);
      await arrives(() => fake.openSockets() === 0);
      expect(fake.openSockets()).toBe(0);
    });

    it("stays open for an hour after a turn also when the server closes the socket every 20 minutes, after which the client connects to the session again", async () => {
      agent([{ pieces: ["one"] }]);
      const s = session();
      fakeTimers();
      let text = "";
      const reading = (async () => { for await (const d of await s.run("hi", "auto")) text += d; })();
      await arrives(() => text !== "");
      await reading;
      for (const sockets of [2, 3]) {
        await minutes(20);
        fake.drop();
        await arrives(() => fake.of("AnnotationActivationMessage").length === sockets * POWERPOINT_CLIENT.annotations.length && fake.openSockets() === 1);
      }
      // The hour counts from the turn's end, and not from the last connect.
      await minutes(19.25);
      expect(fake.openSockets()).toBe(1);
      await minutes(1.5);
      await arrives(() => fake.openSockets() === 0);
      expect(fake.openSockets()).toBe(0);
      expect(fake.of("SessionInitMessage").map((m) => m.sessionKey)).toEqual([undefined, "key-1", "key-1"]);
    });
  });
});
