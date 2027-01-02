export {
  getToken,
  getTokenSilent,
  getTokenForScope,
  getImageArtifactToken,
  loginAutomated,
  loadSecrets,
  forceReauth,
} from "./auth.js";

export { CachePersistenceError } from "./storage.js";

export {
  generateImage,
  fetchImageBytes,
  buildImagePrompt,
  classifyImageFailure,
  ImageGenerationError,
  type GeneratedImage,
  type GenerateImageOptions,
  type ImageOrientation,
  type ImageStyle,
  type ImageGenFailureReason,
} from "./image.js";

export { uploadImage, imageUrls, type ImageAnnotation } from "./image-input.js";
export { uploadFile, attachmentUrls, type FileAnnotation } from "./file-upload.js";

export {
  noteRequestOutcome,
  awaitDegradationBackoff,
  isDegradationBackoff,
  createBackoffController,
  type BackoffController,
  type BackoffOptions,
} from "./auth-recovery.js";

export { getOrCreateAgent, getEnvironmentUrl, environmentUrlFromName } from "./agent.js";

export {
  decodeJwt,
  getToneForModel,
  TONE_THINKING_LEVELS,
  thinkingLevelsForModel,
  thinkingLevelFor,
  getAvailableModels,
  getScenarioForTone,
  getScenarioForModel,
  isSonnet5Model,
  isSonnet55Model,
  isIncludedOpusModel,
  toneUsesToolAgent,
  toolRequestUsesAgent,
  isPremiumOnlyModel,
  requestUsesAgent,
  getTransport,
  getTransportForModel,
  STREAMHUB_MODELS,
  getStreamHubScenario,
  getTurnRouting,
  INCLUDED_SCENARIO,
  type Transport,
  noteWebSearchOverflow,
  toneUsesWebSearch,
  resetWebSearchOverflow,
  meteredBudgetOf,
  PRIORITY_ACCESS_FALLBACK_ENV,
  noteAgentRouteDead,
  noteAgentRouteAlive,
  isAgentRouteAlive,
  resetAgentRoutes,
  AGENTLESS_TOOL_TONES,
  AGENT_CLAUDE_TONES,
  PREMIUM_ONLY_AGENT_TONES,
  PAID_SCENARIO_TONES,
  PAID_SCENARIO_MODELS,
  INCLUDED_SCENARIO_MODELS,
  METERING_ROUTE,
  type ScenarioRouting,
  type TurnRoute,
  type CopilotStream,
  type CapturedImage,
} from "./copilot.js";

export {
  parsePriorityAccessExhaustion,
  couldBePriorityAccessPrefix,
  secondsUntilReset,
  parseMetering,
  meteredAllowance,
  METERED_BUDGETS,
  exhaustionOfAllowance,
  priorityAccessExhaustionOf,
  notePriorityAccessExhausted,
  activePriorityAccessExhaustion,
  resetPriorityAccessState,
  DAILY_TURN_LIMIT_KEY,
  type MeteredBudget,
  type MeteredBudgetKeys,
  type PriorityAccessExhaustion,
  type PriorityAccessWindow,
} from "./priority-access.js";

export {
  allowancesLeft,
  noteAllowanceCount,
  noteMeteredTurn,
  noteMetering,
  refreshAllowances,
  resetMetering,
} from "./metering.js";

export {
  currentFramingVariant,
  defaultFramingForTone,
  defaultFramingForModel,
  transcriptStyleForVariant,
  FRAMING_VARIANT_NAMES,
  longHeredocAsWrite,
  longCommandAsScript,
  harnessWorkingDirectory,
  strippedTypeMember,
  findRecognizedShellTool,
  toolsBlock,
  fencedExampleSpans,
  type TranscriptStyle,
} from "./fenced.js";

export {
  CopilotSession,
  ChainOfThoughtComposer,
  readMetering,
  type CopilotSessionOptions,
  type ChatTurnOptions,
  type NativeActionConfig,
} from "./session.js";

export {
  parseActionConfirmation,
  buildResumeInvokeAction,
  shouldAutoConfirm,
  buildNativeActionPrompt,
  NATIVE_ACTION_INSTRUCTIONS,
  ACTION_ALLOWED_MESSAGE_TYPES,
  ACTION_CONFIRM_MESSAGE_TYPES,
  type ActionConfirmation,
} from "./native-actions.js";

export {
  ModelSession,
  type ModelSessionOptions,
  type TurnSession,
  type TurnOptions,
} from "./model.js";

export {
  AetherSession,
  AETHER_SCOPE,
  containerConfig,
  resetRuntimeEndpoint,
  resetRuntimeTracking,
  runtimeCatalog,
  runtimeEffort,
  runtimeModelEfforts,
  runtimeFailure,
  sseEvents,
  textItems,
  trackRuntimeConversations,
  type AetherSessionOptions,
  type RuntimeMode,
  type SseEvent,
} from "./aether.js";

export { DEFAULT_LEDGER_DIR, RuntimeLedger, type LedgerEntry } from "./runtime-ledger.js";

export {
  AugLoopConnection,
  AUGLOOP_SCOPE,
  apologyReason,
  frameForLog,
  redactFrame,
  tokenRefreshDelay,
  typeHeader,
  type AugLoopBlob,
  type AugLoopClient,
  type AugLoopOpenOptions,
} from "./augloop.js";

export {
  deleteChatConversationWhenStored,
  deleteChatConversations,
  deleteCopilotChats,
  listCopilotChats,
  readCopilotHistory,
  type CopilotHistory,
  type HistoryList,
} from "./copilot-history.js";

export {
  OfficeAgentSession,
  OfficeAgentTurn,
  OFFICE_AGENT_ANNOTATIONS,
  OFFICE_AGENT_APOLOGIES,
  OFFICE_AGENT_LONG_TURN_CHARS,
  OFFICE_AGENT_MODEL_ADJUSTED,
  OFFICE_AGENT_MESSAGE_TOO_LARGE,
  OFFICE_AGENT_MODEL_NOT_SERVED,
  OFFICE_AGENT_USER_THROTTLED,
  OFFICE_AGENT_WORKFLOW,
  DEFAULT_OFFICE_AGENT_LEDGER_DIR,
  ChatDeleter,
  adjustmentResult,
  contractResult,
  deleteOfficeAgentChats,
  listOfficeAgentChats,
  noteOfficeAgentUsedUp,
  officeAgentAdjusted,
  officeAgentChatDeletionsSettled,
  officeAgentChatSignal,
  officeAgentContractSignal,
  officeAgentEffort,
  officeAgentHistoryList,
  officeAgentModelFor,
  officeAgentRefuses,
  officeAgentUsedUp,
  officeAgentWorkflowOf,
  parseThought,
  readOfficeAgentContract,
  refreshOfficeAgentAllowance,
  resetOfficeAgentChatTracking,
  resetOfficeAgentContracts,
  resetOfficeAgentEfforts,
  restOfMessage,
  resultOfStatus,
  trackOfficeAgentChats,
  type OfficeAgentApp,
  type OfficeAgentContractEntry,
  type OfficeAgentModel,
  type OfficeAgentSessionOptions,
  type OfficeAgentTurnContext,
  type OfficeAgentTurnReader,
  type OfficeAgentTurnResult,
  type OfficeAgentWorkflow,
  type OfficeAgentWorkflowApp,
} from "./office-agent.js";

export {
  EXCEL_AGENT,
  EXCEL_CLIENT,
  EXCEL_EMPTY_WORKBOOK,
  EXCEL_MODELS,
  EXCEL_NO_FINANCE_TOOLS,
  EXCEL_NO_WORKBOOK,
  excelScriptResult,
} from "./excel-agent.js";

export { EXCEL_FLIGHTS } from "./excel-flights.js";

export {
  POWERPOINT_AGENT,
  POWERPOINT_ANNOTATIONS,
  POWERPOINT_BLANK_PARTS,
  POWERPOINT_CLIENT,
  POWERPOINT_MODELS,
  POWERPOINT_WORKFLOW,
  powerPointChatSignal,
  powerPointHistoryDocumentId,
  powerPointPartKey,
  powerPointQuestionsText,
  resultOfPowerPointStatus,
} from "./powerpoint-agent.js";

export { POWERPOINT_FLIGHTS } from "./powerpoint-flights.js";

export {
  WORD_AGENT,
  WORD_CLIENT,
  WORD_EMPTY_DOCUMENT_HTML,
  WORD_FLIGHTS,
  WORD_MODELS,
} from "./word-agent.js";

export {
  BACKENDS,
  defaultBackend,
  enabledBackends,
  enabledOfficeAgents,
  formatModelId,
  formatWindow,
  isRuntimeBackend,
  listModelEntries,
  officeAgentFor,
  priorityAccessFallbackModel,
  resolveModelRoute,
  runtimeModelFor,
  type Backend,
  type ModelEntry,
  type ModelRoute,
  type OfficeBackend,
  type RuntimeBackend,
} from "./backends.js";

export {
  formatMessages,
  formatToolDefinitions,
  formatToolChoiceInstruction,
  getMessageContent,
  parseToolCalls,
  looksLikeConfabulation,
  looksLikeHallucinatedCompletion,
  looksLikeRemoteArtifactCompletion,
  truncateAtFabricatedToolResponse,
  fabricatedToolResponseAt,
  textAfterFirstToolCall,
  textAheadOfFirstToolCall,
  firstToolCallSpan,
  firstToolCallStart,
  unreadableToolCall,
  unreadableToolCallAt,
  isProseDocument,
  formatToolResponse,
  effectiveToolDefinitions,
  isSyntheticReply,
  replyToolAnswer,
  readWithoutReplyTool,
  unwrapReplyBlocks,
  withoutReplyBlocks,
  withReplyOpenersAlone,
  type Message,
  type ToolDef,
  type ToolFunction,
  type ToolChoice,
  type ParsedToolCall,
  type ParseResult,
  type LeftOutBlock,
} from "./tools.js";

export { createLogger, trunc, LOG_PATH, FRAME_DIR, fileLoggingEnabled } from "./log.js";
export {
  envFlag,
  optionalEnvFlag,
  parseEnvFlag,
  setEnvFlagWarningSink,
  type EnvLike,
} from "./env-flags.js";
export {
  budgetConfig,
  parseEvents,
  findLogs,
  readLogEvents,
  replay,
  decide,
  budgetStatus,
  proxyBudgetStatus,
  awaitTurnBudget,
  recordTurn,
  recordThrottle,
  resetTurnBudget,
  TurnBudgetHold,
  type BudgetConfig,
  type BudgetEvent,
  type BudgetState,
  type BudgetDecision,
  type AwaitTurnBudgetOptions,
  type LinesRead,
} from "./turn-budget.js";
