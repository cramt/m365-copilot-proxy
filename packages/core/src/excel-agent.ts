import type { AugLoopClient } from "./augloop.js";
import { EXCEL_FLIGHTS } from "./excel-flights.js";
import { createLogger, trunc } from "./log.js";
import { OFFICE_AGENT_ANNOTATIONS, OFFICE_AGENT_APOLOGIES, type OfficeAgentWorkflowApp, type OfficeAgentFunctionResult, type OfficeAgentModel } from "./office-agent.js";
import type { MeteredBudget } from "./priority-access.js";

const log = createLogger("excel-agent");

// --- Excel's Copilot agent: the `excel` backend ----------------------------------
//
// What only the Copilot pane of Excel for the web sends: its session's
// flights and client metadata, its model picker, and the answers to the functions
// that its agent asks the client to run. The workflow itself is office-agent.ts.
//
// Every entry is sent without the pane's Chat mode (EXCEL_MODELS says why).
// In either mode the agent asks the client, on every turn, to run a script that
// describes the open workbook (`excel.executeScript`), and the proxy answers
// with the description of an empty one. Without the Chat mode a model that is
// asked to change cells sends a script of its own: the proxy runs none, so no
// workbook is edited, and answers that none is open.

/** Excel for the web's session, as its editor opened it on 2026-12-27, with the OfficeAgent annotations the proxy reads or answers. */
export const EXCEL_CLIENT: AugLoopClient = {
  appName: "Excel",
  appVersion: "16.0.20817.42308",
  runtimeVersion: "3.0.974",
  origin: "https://excel.officeapps.live.com",
  flights: EXCEL_FLIGHTS,
  annotations: OFFICE_AGENT_ANNOTATIONS,
  apologies: OFFICE_AGENT_APOLOGIES,
};

// --- Models ------------------------------------------------------------------------

/**
 * The models Excel's Copilot pane offered a premium account on 2026-12-27, by
 * the names its picker gives them, and the IDs its turns send. The pane's one
 * observed turn, on Opus 5.5, carried no reasoning level, and no entry of its
 * contract has a default one. Its session's flights name a model for the ID of
 * each entry but Auto, and the picker's entry for it (excel-flights.ts), so
 * another account's pane can offer other entries.
 *
 * Every entry is sent without the pane's Chat mode (`chatMode: false`). In
 * it `gpt-5.5` answered four of five bench tasks with "I can't edit your
 * project files in Chat mode" and the like, and solved four of the five without
 * it; the seven other entries that aren't billed by credits solved four or five
 * of them in either mode (docs/hypotheses.md §82 F255). Without the mode the
 * longest turn that an entry answered was 100,000 characters shorter, and a
 * request without a client's tools can be taken for a change to the workbook,
 * or for another app's work: `gpt-6.2-sol`, `gpt-5.6` and `gpt-5.5` answered a
 * request for an email with "Please open Copilot in Outlook". The entries
 * billed by credits haven't been tried on an account that can pay for them. An
 * ID that isn't here is sent without the mode too (officeAgentModelFor).
 *
 * `window` is the longest needle turn each entry answered on 2026-12-27 without
 * the Chat mode, in o200k tokens (§82 F254): the Sonnet 5.5 and Opus 5.5
 * entries, Opus 5 and Auto 620,975 (1,600,571 characters), and the four GPT
 * entries 854,012 (2,200,625 characters), on both kinds of account. On a
 * non-premium account each failed the next length tried, 100,000 characters
 * more, but for Auto, whose turn of 1,700,574 characters was answered there, in
 * pieces. In the Chat mode each answered that next length.
 *
 * GPT-6.2 Sol's entry, GPT-6.1 Sol and GPT-5.5 failed a turn at the level
 * `none`, in the Chat mode and without it, and answered at `low`
 * (`minEffort`); the other entries answered at every level tried on them
 * (§82 F253).
 *
 * The entries that aren't `listed` are IDs that the picker didn't offer and
 * that the agent answered with their own models (§82 F252). They are
 * named as the proxy's other model IDs are, and a name doesn't say what
 * answers. `Gpt5Slot6` is the ID that the session's flights label "GPT-6.1 Sol"
 * and give that model. `Opus5`, `GPT56` and `GPT55` are IDs of the forms that
 * Word's agent answers too: `Opus5` gave the self-ID that Word's `Opus5` gives,
 * and `GPT56` and `GPT55` named events of May and June 2026, as the GPT-6.2 Sol
 * and GPT-6.1 Sol IDs did. Excel's agent failed each of 9 turns on `Opus48`, in
 * either mode, so there is no Opus 4.8 here. Auto was answered as the Sonnet
 * 5.5 entry is, on both kinds of account, and an ID that the agent doesn't
 * know by another model.
 *
 * `budget` is the allowance that an entry's turns count on (METERED_BUDGETS),
 * as a premium account's model contract counted its turns (§82 F250). A
 * non-premium account's contract gave no ID an allowance.
 */
export const EXCEL_MODELS: readonly OfficeAgentModel[] = [
  { base: "claude-fable-5.1", selectedModel: "ClaudeSlot8", label: "Fable 5.1", family: "Claude", credits: true, listed: true, chatMode: false },
  { base: "claude-fable-5.2", selectedModel: "ClaudeSlot9", label: "Fable 5.2", family: "Claude", credits: true, listed: true, chatMode: false },
  { base: "claude-sonnet-5.5", selectedModel: "ClaudeSlot7", budget: "excel-sonnet-5.5", label: "Sonnet 5.5", family: "Claude", listed: true, chatMode: false, window: 620_000 },
  { base: "claude-opus-5.5", selectedModel: "ClaudeSlot6", budget: "excel-opus-5.5", label: "Opus 5.5", family: "Claude", listed: true, chatMode: false, window: 620_000 },
  { base: "gpt-6.2-sol", selectedModel: "Gpt5Slot9", budget: "excel-gpt-6.2-sol", minEffort: "low", label: "GPT-6.2 Sol", family: "GPT", listed: true, chatMode: false, window: 850_000 },
  { base: "auto", selectedModel: "Auto", label: "Auto", family: "Claude", listed: true, chatMode: false, window: 620_000 },
  { base: "gpt-6.1-sol", selectedModel: "Gpt5Slot6", budget: "excel-gpt-6.1-sol", minEffort: "low", label: "GPT-6.1 Sol", family: "GPT", listed: false, chatMode: false, window: 850_000 },
  { base: "claude-opus-5", selectedModel: "Opus5", budget: "excel-opus", label: "Opus 5", family: "Claude", listed: false, chatMode: false, window: 620_000 },
  { base: "gpt-5.6", selectedModel: "GPT56", label: "GPT-5.6", family: "GPT", listed: false, chatMode: false, window: 850_000 },
  { base: "gpt-5.5", selectedModel: "GPT55", minEffort: "low", label: "GPT-5.5", family: "GPT", listed: false, chatMode: false, window: 850_000 },
];

/**
 * What turns on the IDs that EXCEL_MODELS doesn't have count on, as a premium
 * account's model contract gave each one the count of an entry (2026-12-27 and
 * 28, docs/hypotheses.md §82 F250): the count of the ID moved with that of the
 * entry. The two `anthropic-…` IDs were asked about once, and each had the
 * count of its entry, which no other entry had then.
 */
const EXCEL_OTHER_BUDGETS: Readonly<Record<string, MeteredBudget>> = {
  opus55: "excel-opus-5.5",
  "anthropic-claude-opus-5-5": "excel-opus-5.5",
  sonnet55: "excel-sonnet-5.5",
  "anthropic-claude-sonnet-5-5": "excel-sonnet-5.5",
  gpt61sol: "excel-gpt-6.1-sol",
  opus48: "excel-opus",
  opus47: "excel-opus",
  opus46: "excel-opus",
  opus45: "excel-opus",
  claudeopus46: "excel-opus",
  claudeslot1: "excel-opus",
  claudeslot2: "excel-opus",
  claudeslot4: "excel-opus",
  claudeslot10: "excel-opus",
  claudeslot11: "excel-opus",
  claudeslot12: "excel-opus",
  claudeslot13: "excel-opus",
  claudeslot14: "excel-opus",
};

// --- The workbook ------------------------------------------------------------------

/**
 * What the agent's script that describes the open workbook returns for a new,
 * empty one, as Excel's pane answered it on 2026-12-27.
 */
export const EXCEL_EMPTY_WORKBOOK = {
  activeCell: "Sheet1!A1",
  selectedRanges: "Sheet1!A1",
  activeSheet: "Sheet1",
  sheets: [{ name: "Sheet1", tables: [], charts: [] }],
  dashboardCount: 0,
  dashboards: [],
  rulesCandidateCount: 0,
};

/**
 * What a script that the proxy doesn't run is answered with: a text for the
 * model, as Excel's pane has one for a workbook that can't take a script now.
 * With a text that named only the failure, the model sent a second script in
 * 3 turns of 4, and no reply had what the script was to write. With this one
 * each reply had it (10 turns), and one model sent a second script
 * (docs/hypotheses.md §82 F251).
 */
export const EXCEL_NO_WORKBOOK =
  "NoWorkbook: no workbook is open in this client, so the script did not run and nothing was changed. " +
  "This is not an error in the script, and running it again gives the same result. Give your answer in the chat instead.";

/** The script that describes the open workbook, which the agent has the client run on every turn: its last statement returns the description. */
const DESCRIBES_WORKBOOK = /\breturn JSON\.stringify\(snapshot\);\s*\}\);\s*$/;

/**
 * What `excel.executeScript` is answered with, for the request's arguments
 * (`{script, allowUnsafeApis, rollbackOnError}`): the result of a script run,
 * as JSON. The script that describes the workbook gets an empty workbook. Any
 * other script is one that the model wrote, to read or to change cells: it
 * isn't run, and gets a failed run whose result says so.
 */
export function excelScriptResult(argumentsJson: string): OfficeAgentFunctionResult {
  let script = "";
  try {
    const args = JSON.parse(argumentsJson);
    if (typeof args?.script === "string") script = args.script;
  } catch {}
  const describes = DESCRIBES_WORKBOOK.test(script);
  if (!describes) log.info(`Excel's agent asked the client to run a script of ${script.length} chars that isn't the one that describes the workbook (${trunc(script.replace(/\s+/g, " "), 120)}) — answered that no workbook is open`);
  const scriptResponse = describes ? { result: JSON.stringify(EXCEL_EMPTY_WORKBOOK), resultType: "success" } : { result: EXCEL_NO_WORKBOOK, resultType: "error" };
  return { contentType: "application/json", content: JSON.stringify({ scriptResponse }) };
}

/**
 * What `finance_agent_client.discover_capabilities` is answered with: no tools,
 * the list that the proxy's turns carry as `financeAgentClientTools`. The agent
 * asked for it in the turns that were sent without that list and without the
 * pane's Chat mode, and in none of those that had the list (docs/hypotheses.md
 * §82 F251).
 */
export const EXCEL_NO_FINANCE_TOOLS: OfficeAgentFunctionResult = { contentType: "application/json", content: JSON.stringify({ tools: [] }) };

/** What Excel's pane says its client can show (`clientFeatures`, 2026-12-27). */
const EXCEL_CLIENT_FEATURES: readonly string[] = ["ChainOfActionsSegmentV1", "ChainOfActionsSearchDetailsV1", "ReviewingChanges"];

/** Excel, as the OfficeAgent workflow's session and turns need it (office-agent.ts). */
export const EXCEL_AGENT: OfficeAgentWorkflowApp = {
  backend: "excel",
  name: "Excel",
  client: EXCEL_CLIENT,
  models: EXCEL_MODELS,
  otherBudgets: EXCEL_OTHER_BUDGETS,
  contractApp: "excel",
  contractEntryIds: false,
  context: { clientSurface: "copilot-sdx", interactionMode: "app_read_only", clientFeatures: EXCEL_CLIENT_FEATURES },
  signal: {
    capabilities: ["skills", "connectors", "plugins"],
    content: { includeCustomSkills: false },
    body: { appMetadata: { excel: { installedAddIns: [], registeredFormulas: [], changeHistoryEnabled: true, skillsMenuLabel: "Manage plugins & skills", financeAgentClientTools: { tools: [] } } } },
  },
  functions: { "excel.executeScript": excelScriptResult, "finance_agent_client.discover_capabilities": EXCEL_NO_FINANCE_TOOLS },
  history: { source: "excel", productThreadType: "Excel", scenario: "ExcelSidepaneWorkCopilot" },
};
