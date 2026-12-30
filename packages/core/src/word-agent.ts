import type { AugLoopClient } from "./augloop.js";
import { OFFICE_AGENT_ANNOTATIONS, OFFICE_AGENT_APOLOGIES, type OfficeAgentWorkflowApp, type OfficeAgentModel } from "./office-agent.js";
import type { MeteredBudget } from "./priority-access.js";

// --- Word's Copilot agent: the `word` backend -----------------------------------
//
// What Word for the web's Copilot pane sends that is Word's own: its session's
// flights and client metadata, its model picker, the mode in which its agent
// answers in chat only, and the answer to the function that its agent asks the
// client to run on every turn. The workflow itself is office-agent.ts.
//
// The Claude entries but Opus 4.8's go as the pane's Chat mode sends its turns
// (`interactionMode: "app_read_only"`, "Copilot will respond in chat only"),
// and the others without that mode (WORD_MODELS). In either mode the agent asks
// the client for the open document (`word.get_active_document_html`) on every
// turn, and the proxy answers with an empty one, so no document is edited.

/**
 * The OfficeAgent flights of Word for the web's session, copied as its session
 * init sent them on 2026-12-21 (55 of its 176 flights; the others configure
 * workflows the proxy doesn't use: dictation, proofing, compose).
 */
export const WORD_FLIGHTS: readonly string[] = [
  "Microsoft.Office.WordOnline.FA000000125.AugLoop.OfficeAgent.EnableWordOmniStarterQuotaMessage:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.Word.EnableExpressiveToolCoa:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.Word.CustomElements.EnableTableOfContentsFG:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.Word.CustomElements.EnableExistingImageEditing:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.Word.CustomElements.EnableFootnotesEndnotes:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.Word.EnableSearchAccuracy:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.Word.CollabAi:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableSkillsInOmni:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.ChainOfActions.SearchActivityV1:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableChainOfActions:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.AgentRuntime.Sonnet55Model:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.AgentRuntime.Gpt6SolModelAlias:False",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.AgentRuntime.Grok47ModelAlias:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableSonnet55:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.NormalizeSonnet55DisabledThinking:True",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableGpt6Sol:False",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableGrok47:True",
  "Microsoft.Office.WordOnline.AugLoop.OfficeAgent.EnableSkillsRegistry:True",
  "Microsoft.Office.AugLoop.OfficeAgent.Connector.SurfaceCatalogueFailures:False",
  "Microsoft.Office.AugLoop.OfficeAgent.Word.EnableDeepresearch:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableExtensibilityTurnTracker:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableExtensibilityPluginReliabilityTelemetry:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableWordAgentModeUsage:False",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableUserSkillAuthor:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableWorkspaceId:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableExtensibilityLicenseGate:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableExtensibilityParallelGetCapabilitiesInitialization:True",
  "Microsoft.Office.AugLoop.OfficeAgent.CapabilitiesList.Enabled::True",
  "Microsoft.Office.AugLoop.OfficeAgent.CapabilitiesListEnabled:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableCapabilityDeliveryForWordLegalOnly:False",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableConnectorApproveAllReads:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableConnectorFetchHitl:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableFederatedConnectorWriteTools:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableMcpTasks:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableOfficeAgentListCapabilitiesPreUpload:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnablePluginRosterFromAL:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableSerializedHitlQueue:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableSharedPluginRegistry:True",
  "Microsoft.Office.AugLoop.OfficeAgent.EnableSkillsCapabilities:True",
  "Microsoft.Office.AugLoop.OfficeAgent.ExtensibilityEnabled:True",
  "Microsoft.Office.AugLoop.OfficeAgent.unifiedPluginEnabled:True",
  "Microsoft.Office.AugLoop.OfficeAgent.Word.EnableAppReadOnlyConnectors:True",
  "Microsoft.Office.AugLoop.OfficeAgent.Word.EnableConnectorPlugin:True",
  "Microsoft.Office.AugLoop.OfficeAgent.Word.ListCapabilitiesFromAugLoop:True",
  "Microsoft.Office.WordOnline.FA000000125.AugLoop.OfficeAgent.EnablePPCVaultListConnectors:True",
  "Microsoft.Office.Augloop.OfficeAgent.ConnectorFetch.EnableReturnedTransientErrorRetry:True",
  "Microsoft.Office.Augloop.OfficeAgent.EnableExtensibilitySdsInProc:True",
  "Microsoft.Office.Augloop.OfficeAgent.EnablePluginSkillNamespacing:True",
  "Microsoft.Office.Augloop.OfficeAgent.PendingToolConfigurationHandoff:True",
  "Microsoft.Office.Augloop.OfficeAgent.ConnectorDeferrableLoaderPoc:True",
  "Microsoft.Office.Augloop.OfficeAgent.EnableSharedPluginRegistryAppMode:True",
  "Microsoft.Office.Augloop.OfficeAgent.toggleManagementSdsPersistenceOnlyEnabled:True",
  "Microsoft.Office.Augloop.OfficeAgent.EnableConversationWrite:True",
  "Microsoft.Office.Augloop.OfficeAgent.PptAgent.RepairPhantomContentTypeOverrides:True",
  "Microsoft.Office.Augloop.OfficeAgent.EnableLargerVQAThumbnails:True",
];

/**
 * The two flights that name the model of the picker's GPT-6.1 Sol entry. Word's
 * session sent them `False` on 2026-12-21, and its agent then answered that
 * entry's ID (`GPT6-sol`) as it answers an ID it doesn't know: the reply in
 * one piece, in the words of the made-up ID's reply. With both `True` a model
 * answered that streams its reply in pieces and, at every level but `none`, sends
 * reasoning in some turns, and the Sonnet 5.5 entry and Auto answered as before
 * (docs/hypotheses.md §78). The proxy's session sends them `True`.
 */
const GPT6_SOL_FLIGHTS: readonly string[] = [
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.AgentRuntime.Gpt6SolModelAlias",
  "Microsoft.Office.WordOnline.Augloop.OfficeAgent.EnableGpt6Sol",
];

/**
 * Word for the web's session, as its editor opened it on 2026-12-21, with the
 * OfficeAgent annotations the proxy reads or answers, and the GPT-6 Sol flights
 * turned on.
 */
export const WORD_CLIENT: AugLoopClient = {
  appName: "Word",
  appVersion: "20261215.4",
  runtimeVersion: "3.0.123",
  origin: "https://word-edit.officeapps.live.com",
  flights: WORD_FLIGHTS.map((f) => {
    const name = f.slice(0, f.lastIndexOf(":"));
    return GPT6_SOL_FLIGHTS.includes(name) ? `${name}:True` : f;
  }),
  annotations: OFFICE_AGENT_ANNOTATIONS,
  apologies: OFFICE_AGENT_APOLOGIES,
};

// --- Models ------------------------------------------------------------------------

/**
 * The models Word's Copilot pane offered a premium account on 2026-12-21, by
 * the names its picker gives them, and the IDs its turns send. The entries
 * depend on the account's Word configuration, so another account's pane can
 * send other IDs.
 *
 * `window` is the longest needle turn each entry answered on 2026-12-21 to 23
 * in the mode the proxy sends it in, in o200k tokens (docs/hypotheses.md §78):
 * Auto 621,077 (1,600,258 characters) and not 659,942, which it answered in the
 * pane's Chat mode; GPT-6.1 Sol, GPT-5.6 and GPT-5.5 853,846 (2,200,326
 * characters) and not 892,878, which they answered in Chat mode; the Sonnet 5.5
 * and Opus 5.5 entries 621,077, the longest tried on them; GPT-6.2 Sol 388,203,
 * the longest tried. The entries billed by credits weren't measured. That was on
 * a premium account. A non-premium one's turns of the same sizes were answered
 * too, and on `Auto` one of 853,846 tokens (2026-12-23, §78 F241).
 *
 * GPT-6.2 Sol's entry and GPT-5.5 failed a turn at the level `none` and
 * answered at `low` (`minEffort`); the other entries answered at every level
 * tried on them.
 *
 * Auto, the GPT entries and Opus 4.8's go without the pane's Chat mode
 * (`chatMode: false`). In it, under relay_batch, `gpt-6.1-sol`, `gpt-5.6` and
 * `gpt-5.5` solved 2, 5 and 1 of 10 bench tasks and answered most of those that
 * change a file with "Chat mode can't edit", and Opus 4.8 answered the first
 * request of 7 of the 10 with "I can't run terminal commands" or the like (under
 * relay_answer 2 of the 3 tried). On a non-premium account Auto answers as the
 * GPT entries do. Without the mode Auto solved 10 of 10 and 3 of 3 in real pi, and
 * Opus 4.8 called the tool in each of the 10 (§78 F236, F241, F242). Without it,
 * and without tools, a request to write a text was taken for an edit of the document
 * in 28 turns of 30, and some of Auto's replies lacked the text (§78 F243). The
 * Sonnet 5.5, Opus 5.5 and Opus 5 entries wrote the client's tool blocks in Chat
 * mode; Fable 5.2's hasn't been tried on an account that can pay for it. An ID that
 * isn't here goes in the mode of the first entry on its allowance, or else of Auto
 * (officeAgentModelFor).
 *
 * The entries that aren't `listed` are IDs that picker didn't offer and the
 * agent answered with models of their own all the same (docs/hypotheses.md
 * §78). They are named as the proxy's other model IDs are, and a name doesn't
 * say what answers: `Opus48` named events of October 2025, and `GPT56` and
 * `GPT55` an event of June 2026, that the `chat` backend's models of those names
 * didn't. That was on a premium account. On a non-premium one `Auto` and an ID the
 * agent doesn't know got another model than there, one that answered as
 * `Gpt5Slot12`, `GPT56` and `GPT55` did (§78 F241).
 *
 * `Opus5` and `Opus48` have the form of the Opus 5.5 entry's ID (`Opus` and the
 * version without the dot) for the versions 5 and 4.8: their turns count on one
 * allowance, apart from Opus 5.5's, and each answered 621,077 tokens, `Opus48`
 * with and without Chat mode. In either it is the slowest ID seen: it took 15 to
 * 25 minutes for a logic puzzle that `Opus5` answered in 6.5 to 12. Turns on
 * `GPT56` and `GPT55` count on no allowance.
 *
 * `budget` is the allowance that an entry's turns count on (METERED_BUDGETS),
 * as a premium account's counts moved with its turns and as its contract gives
 * them. A non-premium account's contract gave none, and its turns moved none
 * (docs/hypotheses.md §78 F241). GPT-6.2 Astra's and GPT-6.3 Astra's are taken
 * from the names of the keys: only some accounts have those, at 0, and no turn
 * on either entry has been seen to count. GPT-6.1 Sol's entry has none: its ID,
 * `GPT6-sol`, lowers no key.
 */
export const WORD_MODELS: readonly OfficeAgentModel[] = [
  { base: "claude-sonnet-5.5", selectedModel: "anthropic-claude-sonnet-5-5", budget: "word-sonnet-5.5", label: "Sonnet 5.5", family: "Claude", listed: true, window: 620_000 },
  { base: "claude-opus-5.5", selectedModel: "Opus55", budget: "word-opus-5.5", label: "Opus 5.5", family: "Claude", listed: true, window: 620_000 },
  { base: "claude-fable-5.2", selectedModel: "ClaudeSlot13", label: "Fable 5.2", family: "Claude", credits: true, listed: true },
  { base: "gpt-6.2-sol", selectedModel: "Gpt5Slot12", budget: "word-gpt-6.2-sol", effort: "medium", minEffort: "low", label: "GPT-6.2 Sol", family: "GPT", listed: true, chatMode: false, window: 388_000 },
  { base: "gpt-6.2-astra", selectedModel: "Gpt5Slot13", budget: "word-gpt-6.2-astra", label: "GPT-6.2 Astra", family: "GPT", credits: true, listed: true, chatMode: false },
  { base: "gpt-6.3-astra", selectedModel: "Gpt5Slot14", budget: "word-gpt-6.3-astra", label: "GPT-6.3 Astra", family: "GPT", credits: true, listed: true, chatMode: false },
  { base: "gpt-6.1-sol", selectedModel: "GPT6-sol", effort: "low", label: "GPT-6.1 Sol", buttonLabel: "GPT-6 Sol", family: "GPT", listed: true, chatMode: false, window: 850_000 },
  { base: "auto", selectedModel: "Auto", label: "Auto", family: "Claude", listed: true, chatMode: false, window: 620_000 },
  { base: "claude-opus-5", selectedModel: "Opus5", budget: "word-opus", label: "Opus 5", family: "Claude", listed: false, window: 620_000 },
  { base: "claude-opus-4.8", selectedModel: "Opus48", budget: "word-opus", label: "Opus 4.8", family: "Claude", listed: false, chatMode: false, window: 620_000 },
  { base: "gpt-5.6", selectedModel: "GPT56", label: "GPT-5.6", family: "GPT", listed: false, chatMode: false, window: 850_000 },
  { base: "gpt-5.5", selectedModel: "GPT55", minEffort: "low", label: "GPT-5.5", family: "GPT", listed: false, chatMode: false, window: 850_000 },
];

/**
 * What turns on the IDs that WORD_MODELS doesn't have count on, as the model
 * contract gives each one's allowance (2026-12-22, docs/hypotheses.md §78 F229).
 * `gpt62astra`'s is taken from the names of the keys: the contract had that ID as
 * billed by credits. `gpt61sol` is the only ID seen to count on GPT-6.1 Sol's.
 * The ID of GPT-6.3 Supernova, whose keys some accounts have, isn't known.
 */
const WORD_OTHER_BUDGETS: Readonly<Record<string, MeteredBudget>> = {
  "anthropic-claude-opus-5-5": "word-opus-5.5",
  "anthropic-claude-opus-5": "word-opus",
  "anthropic-claude-opus-4-8": "word-opus",
  opus47: "word-opus",
  opus46: "word-opus",
  opus45: "word-opus",
  sonnet55: "word-sonnet-5.5",
  claudeslot5: "word-sonnet-5.5",
  claudeslot7: "word-sonnet-5.5",
  gpt62sol: "word-gpt-6.2-sol",
  "gpt62-sol": "word-gpt-6.2-sol",
  gpt61sol: "word-gpt-6.1-sol",
  gpt62astra: "word-gpt-6.2-astra",
};

/**
 * What `word.get_active_document_html` is answered with: an empty document.
 * Word's own answer carries the document's properties, the author's name
 * among them, its styles and its table and list styles; the model reads all of
 * it on every turn, so this one has only what a blank page needs.
 */
export const WORD_EMPTY_DOCUMENT_HTML =
  '<html><head><word-document-view page-count="1"><word-document-settings change-tracking-mode="Off"></word-document-settings></word-document-view></head>' +
  '<body><div class="WordSection1"><p><span data-user-selection=""></span></p></div></body></html>';

/** What Word's pane says its client can show (`clientFeatures`, 2026-12-21). */
const WORD_CLIENT_FEATURES: readonly string[] = ["ChainOfActionsSegmentV1", "ChainOfActionsSearchDetailsV1", "ReviewingChanges"];

/** Word, as the OfficeAgent workflow's session and turns need it (office-agent.ts). */
export const WORD_AGENT: OfficeAgentWorkflowApp = {
  backend: "word",
  name: "Word",
  client: WORD_CLIENT,
  models: WORD_MODELS,
  otherBudgets: WORD_OTHER_BUDGETS,
  contractApp: "word",
  context: { clientSurface: "word-user", interactionMode: "app_read_only", clientFeatures: WORD_CLIENT_FEATURES },
  signal: { capabilities: ["skills", "connectors", "plugins", "vertical-app"] },
  functions: { "word.get_active_document_html": WORD_EMPTY_DOCUMENT_HTML },
  history: { source: "word", productThreadType: "Word", scenario: "WordSidepaneWorkCopilot" },
};
