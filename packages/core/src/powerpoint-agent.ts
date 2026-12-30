import { createHash } from "node:crypto";
import { type AugLoopBlob, type AugLoopClient, type Json } from "./augloop.js";
import { createLogger, trunc } from "./log.js";
import {
  OFFICE_AGENT_MODEL_ADJUSTED,
  OFFICE_AGENT_MODEL_NOT_SERVED,
  officeAgentAdjusted,
  resultOfStatus,
  type OfficeAgentApp,
  type OfficeAgentModel,
  type OfficeAgentTurnContext,
  type OfficeAgentTurnReader,
  type OfficeAgentTurnResult,
  type OfficeAgentWorkflow,
} from "./office-agent.js";
import { POWERPOINT_FLIGHTS } from "./powerpoint-flights.js";

const log = createLogger("powerpoint-agent");

// --- PowerPoint's Copilot agent: the `ppt` backend -------------------------------
//
// The Copilot pane of PowerPoint for the web doesn't run on the OfficeAgent
// workflow of Word's pane and Excel's pane. Its agent runs on another workflow,
// `AugLoop_PptAgentExperimental_*`, over the same kind of session
// (docs/m365-copilot-api.md §15, docs/hypotheses.md §85). This file has what a
// turn of it sends and what its annotations mean (POWERPOINT_WORKFLOW), and what
// else PowerPoint alone has: the session's flights and client metadata, the
// model picker, and the presentation. What a turn on any workflow needs (its
// timers, its second send and a stop, for example), the model contract, the
// allowances and the chats in the user's history are in office-agent.ts.
//
// Three things differ from the agents of Word and Excel:
//
// - The agent reads the open presentation from the session's store, and a turn
//   that names no parts there fails about 2 s after its signal
//   (`error_missing_presentation_version`). The proxy puts the parts of its own
//   blank presentation into the store of each session and names those: no file is
//   created anywhere, and no document's URL or sensitivity label is sent.
// - The agent keeps a conversation in the session it began in. A turn on
//   another session, under the same conversation ID, had nothing of it. So a
//   session's connection stays open for 60 minutes without a turn, and a
//   conversation whose session is gone is lost (`conversationInSession`).
// - A turn names its document's ID in the user's Copilot history
//   (`chatHistoryDocumentId`), and its chat is stored as `PPTAgentV2-<that ID>`.
//   The pane lists a document's chats by that reference. The proxy's
//   conversations have no document, so each has its own ID.

const AGENT = "AugLoop_PptAgentExperimental_PptAgentExperimental";
const SIGNAL = `${AGENT}Signal`;
const OUTPUT = `${AGENT}OutputAnnotation`;
/** The annotation that carries a change to the presentation, for the client to apply. */
const EDIT = `${AGENT}OutputAnnotationV1`;
const PERMISSION_SIGNAL = `${AGENT}CheckPermissionSignal`;
const ALLOWED = `${AGENT}UserAllowedAnnotation`;
const FORBIDDEN = `${AGENT}ForbiddenAnnotation`;
const CONTRACT_SIGNAL = `${AGENT}GetModelContractSignal`;
const CONTRACT = `${AGENT}GetModelContractAnnotation`;
const TASK_SIGNAL = `${AGENT}UpdateTaskSignal`;
const TASK = `${AGENT}TaskUpdateAnnotation`;
const PLAIN_SIGNAL = ["AugLoop_Signals_Signal"] as const;

/** The annotations a session activates: the six that the proxy reads (PowerPoint's pane activated 37 types on 2026-12-27, one of them twice). */
export const POWERPOINT_ANNOTATIONS: readonly string[] = [OUTPUT, EDIT, ALLOWED, FORBIDDEN, CONTRACT, OFFICE_AGENT_MODEL_ADJUSTED];

/** PowerPoint for the web's session, as its editor opened it on 2026-12-27. */
export const POWERPOINT_CLIENT: AugLoopClient = {
  appName: "PowerPoint",
  appVersion: "20261221.9",
  runtimeVersion: "3.0.123",
  origin: "https://powerpoint.officeapps.live.com",
  flights: POWERPOINT_FLIGHTS,
  annotations: POWERPOINT_ANNOTATIONS,
  apologies: [OUTPUT],
};

// --- Models ------------------------------------------------------------------------

/**
 * The models PowerPoint's Copilot pane offered a premium account on 2026-12-27,
 * by the names its picker gives them, and the IDs its turns send
 * (`agentModelType`). The pane's one observed turn, on Opus 5.5, carried no
 * reasoning level.
 *
 * About 2 s after the signal of a conversation's first turn, and 1 s after the
 * signal of a later one, the server names the ID that it serves the turn with
 * (`agentTelemetry.agentModelTypeUsed`). On a premium account each of the four
 * entries that name a model was served under its own ID, and `Auto` as
 * `Sonnet55`, or as `Opus55Med` at the levels `low`, `xhigh` and `max`. A
 * non-premium account's turns that the agent answered were served as `Gpt62Sol`
 * whichever ID they named, a made-up one too (docs/hypotheses.md §85). The proxy
 * ends a turn on an entry of this table other than `Auto` when the server serves
 * it with another ID than the one sent, since another model would answer it. A
 * turn on `Auto`, or on an ID that the table doesn't have, goes on whichever ID
 * it is served with.
 *
 * `listed` is false for the two entries that the pane's configuration names
 * and its picker didn't offer: M365 bills them by Copilot credits, and the
 * model contract answered both `disabled_by_billing`. A premium account's turns
 * on `Gpt62Astra` and `Fable52`, two other IDs that the contract answered so,
 * ended `error_internal_error` 2.1 and 1.3 s after their signals, and no output
 * of them named an ID.
 *
 * `budget` is the allowance that the model contract counts an entry's turns on
 * (METERED_BUDGETS), as a premium account's contract named them. A non-premium
 * account's contract named none.
 *
 * Every entry is sent without the pane's Chat mode (`chatMode: false`). In the
 * mode the agent, on turns served as `Gpt62Sol`, declined a client's tools in 4
 * of 18 bench tasks and real pi runs, in one of them with "I can't inspect,
 * fix, or verify your local Python project from this chat", and solved the other
 * 14, against 36 of 37 solved without the mode. The Sonnet 5.6 entry solved the
 * same tasks in either mode, and in the Chat mode it answered a request for a
 * table or for slides with a sentence about the mode, or about the read-only
 * presentation, in place of the table or before it (docs/hypotheses.md §85
 * F266).
 *
 * `window` is the longest needle turn each entry answered on 2026-12-28 and 29
 * without the Chat mode, in o200k tokens (§85 F267): the three Claude entries
 * and Auto 659,942 (1,700,266 characters) on a premium account, where each
 * failed a turn of 1,800,290 characters (`error_llm_prompt_too_long`), and
 * GPT-6.2 Sol 853,846 (2,200,326 characters) on a non-premium account, where a
 * turn of 2,400,320 failed (`error_container_session_execution_error`). The
 * two entries billed by credits weren't measured.
 */
export const POWERPOINT_MODELS: readonly OfficeAgentModel[] = [
  { base: "claude-sonnet-5.5", selectedModel: "Sonnet55", budget: "powerpoint-sonnet-5.5", minEffort: "low", label: "Sonnet 5.5", family: "Claude", listed: true, chatMode: false, window: 650_000 },
  { base: "claude-sonnet-5.6", selectedModel: "Sonnet56", minEffort: "low", label: "Sonnet 5.6", family: "Claude", listed: true, chatMode: false, window: 650_000 },
  { base: "claude-opus-5.5", selectedModel: "Opus55Med", budget: "powerpoint-opus-5.5", minEffort: "low", label: "Opus 5.5", family: "Claude", listed: true, chatMode: false, window: 650_000 },
  { base: "gpt-6.2-sol", selectedModel: "Gpt62Sol", minEffort: "low", label: "GPT-6.2 Sol", family: "GPT", listed: true, chatMode: false, window: 850_000 },
  { base: "auto", selectedModel: "Auto", label: "Auto", family: "Claude", listed: true, chatMode: false, window: 650_000 },
  { base: "gpt-6.2-astra", selectedModel: "Gpt62", label: "GPT-6.2 Astra", family: "GPT", credits: true, listed: false, chatMode: false },
  { base: "gpt-6.3-astra", selectedModel: "Gpt63", label: "GPT-6.3 Astra", family: "GPT", credits: true, listed: false, chatMode: false },
];

// --- The presentation --------------------------------------------------------------

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NAMESPACES = `xmlns:a="${DRAWING}" xmlns:r="${RELATIONSHIPS}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml";
const relationships = (...list: Array<[id: string, type: string, target: string]>) =>
  `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${RELATIONSHIPS}/${type}" Target="${target}"/>`).join("")}</Relationships>`;
/** The shapes of a slide, a layout or a master: none. */
const NO_SHAPES =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>';
const MASTER_COLORS = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";
const color = (name: string, value: string) => `<a:${name}><a:srgbClr val="${value}"/></a:${name}>`;
const FILL = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const LINE = `<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">${FILL}<a:prstDash val="solid"/></a:ln>`;
const FONT = '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>';

/**
 * A blank presentation as the parts of its file: one slide without shapes, one
 * blank layout, one master and one theme. It has no document properties, so it
 * names nobody. The agent reads it on every turn (its `fetch_presentation`
 * reported one slide and 7,560 bytes), so it is kept small.
 */
const BLANK_PRESENTATION: ReadonlyArray<readonly [name: string, text: string]> = [
  ["[Content_Types].xml", `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="${CONTENT_TYPE}.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CONTENT_TYPE}.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="${CONTENT_TYPE}.slideLayout+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="${CONTENT_TYPE}.slide+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`],
  ["_rels/.rels", relationships(["rId1", "officeDocument", "ppt/presentation.xml"])],
  ["ppt/presentation.xml", `${XML}<p:presentation ${NAMESPACES}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`],
  ["ppt/_rels/presentation.xml.rels", relationships(["rId1", "slideMaster", "slideMasters/slideMaster1.xml"], ["rId2", "slide", "slides/slide1.xml"], ["rId3", "theme", "theme/theme1.xml"])],
  ["ppt/slideMasters/slideMaster1.xml", `${XML}<p:sldMaster ${NAMESPACES}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${NO_SHAPES}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`],
  ["ppt/slideMasters/_rels/slideMaster1.xml.rels", relationships(["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"], ["rId2", "theme", "../theme/theme1.xml"])],
  ["ppt/slideLayouts/slideLayout1.xml", `${XML}<p:sldLayout ${NAMESPACES} type="blank" preserve="1"><p:cSld name="Blank">${NO_SHAPES}</p:cSld>${MASTER_COLORS}</p:sldLayout>`],
  ["ppt/slideLayouts/_rels/slideLayout1.xml.rels", relationships(["rId1", "slideMaster", "../slideMasters/slideMaster1.xml"])],
  ["ppt/slides/slide1.xml", `${XML}<p:sld ${NAMESPACES}><p:cSld>${NO_SHAPES}</p:cSld>${MASTER_COLORS}</p:sld>`],
  ["ppt/slides/_rels/slide1.xml.rels", relationships(["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"])],
  ["ppt/theme/theme1.xml", `${XML}<a:theme xmlns:a="${DRAWING}" name="Blank"><a:themeElements><a:clrScheme name="Blank"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>${color("dk2", "44546A")}${color("lt2", "E7E6E6")}${color("accent1", "4472C4")}${color("accent2", "ED7D31")}${color("accent3", "A5A5A5")}${color("accent4", "FFC000")}${color("accent5", "5B9BD5")}${color("accent6", "70AD47")}${color("hlink", "0563C1")}${color("folHlink", "954F72")}</a:clrScheme><a:fontScheme name="Blank"><a:majorFont>${FONT}</a:majorFont><a:minorFont>${FONT}</a:minorFont></a:fontScheme><a:fmtScheme name="Blank"><a:fillStyleLst>${FILL.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${LINE.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${FILL.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`],
];

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let bit = 0; bit < 8; bit++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

/** The CRC-32 of a zip entry. */
export function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (const byte of bytes) c = CRC_TABLE[(c ^ byte) & 0xff]! ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/**
 * The key of a presentation's part in a session's store, for a part that isn't
 * compressed: `<CRC-32>;<size>;<size>;0`, the fields of the part's entry in the
 * presentation's file (the CRC, the compressed size, the size, the compression
 * method). The parts of the pane's own turn were deflated ones (`…;8`).
 */
export function powerPointPartKey(bytes: Uint8Array): string {
  return `${crc32(bytes)};${bytes.length};${bytes.length};0`;
}

/** The blank presentation's parts, each with its name in the file, its bytes and its key in a session's store. */
export const POWERPOINT_BLANK_PARTS: ReadonlyArray<{ name: string; key: string; bytes: Uint8Array }> = BLANK_PRESENTATION.map(([name, text]) => {
  const bytes = new Uint8Array(Buffer.from(text, "utf8"));
  return { name, key: powerPointPartKey(bytes), bytes };
});

/** What a turn names as the open presentation's parts (`partData`). */
const PART_DATA: readonly Json[] = POWERPOINT_BLANK_PARTS.map(({ key, name }) => ({ key, name }));

/**
 * The ID that a conversation's turns name as their document's ID in the user's
 * Copilot history: 64 hex digits, as the pane's ID has, which it makes from
 * the open document's drive and item. The proxy's conversations have no
 * document, so each gets its own ID, made from the proxy's ID for the
 * conversation: the pane then lists the conversation's chat for no document.
 */
export function powerPointHistoryDocumentId(clientConversationId: string): string {
  return createHash("sha256").update(`m365-copilot-proxy:${clientConversationId}`, "utf8").digest("hex");
}

// --- Turns -------------------------------------------------------------------------

/**
 * The body of the chat signal for one turn, as PowerPoint's pane sends it, in
 * its Chat mode ("Chat only") or without it. Left out of what the pane sends:
 * the open document's URL and its sensitivity label (`documentConfig`), the
 * tenant's plugins (`capabilities`), and the pane's own session
 * (`clientCapabilities.connectorFetchApproval`). `EnterpriseSearchEnabled` goes
 * as `false`: the pane turns it on, and it would let the agent answer from the
 * user's files and mail. `supportsCreditContinuation` goes as `false` too: the
 * pane says `true`, which is for a client that can ask its user whether a turn
 * may go on at the cost of Copilot credits.
 */
export function powerPointChatSignal(o: {
  query: string;
  agentModelType: string;
  effort?: string;
  /** The ID of the turn's request, which is the ID of its signal's item too. */
  queryId: string;
  /** The server's ID for the conversation; empty on its first turn. */
  conversationId: string;
  /** The proxy's own ID for the conversation, from which its ID in the history is made. */
  clientConversationId: string;
  webSearch?: boolean;
  /** False sends the turn without the pane's Chat mode. */
  chatMode?: boolean;
}): Json {
  return {
    clientConfig: { clientName: "Aurora", clientUILocale: "en-US" },
    queryId: o.queryId,
    query: o.query,
    allowResume: false,
    // The server keeps the conversation, in the session: a turn sends only its own message.
    conversation: { conversationId: o.conversationId, messages: [] },
    featureOverrides: { WebSearchEnabled: o.webSearch !== false, EnterpriseSearchEnabled: false, SingleLineCOTEnabled: true },
    agentModelType: o.agentModelType,
    ...(o.effort ? { effort: o.effort } : {}),
    partData: PART_DATA.map((part) => ({ ...part })),
    documentState: { isDocDirty: false, isCreateNewFromBlank: false, isCreateNew: false, isIrm: false, slideCount: 1, hasSection: false, themeId: "" },
    // Read-only, as the proxy's presentation is: nothing here would apply a change to it. The agent then writes what
    // a request asks for in its reply. With `false` it put a requested table on a slide and replied that it had.
    documentConfig: { documentId: "", documentName: "", documentType: "", documentUrl: "", isReadOnly: true, chatHistoryDocumentId: powerPointHistoryDocumentId(o.clientConversationId) },
    connections: [],
    capabilities: { skills: [], plugins: [] },
    imageGenerationConfig: {},
    taskOperationParams: { scenario: "PptAgentExperimental", ttlInS: 172_800 },
    isAgentInChatMode: o.chatMode !== false,
    clientCapabilities: { supportsCreditContinuation: false, deferredSensitivityLabelUpgrade: false },
  };
}

/** The mark that begins each step of the agent's chain of thought. */
const STEP = "<|im_sep|>";

/** The steps in a chunk of the chain of thought, or in a final response's `thoughts`: each without the mark, and none empty. */
function stepsOf(text: string): string[] {
  return text.split(STEP).map((step) => step.trim()).filter(Boolean);
}

/** A step as reasoning text: its bold header on a line of its own, where it has a header and a text. */
function stepText(step: string): string {
  const m = /^\*\*([^*]+)\*\*\s*(\S[\s\S]*)$/.exec(step);
  return m ? `**${m[1]!.trim()}**\n\n${m[2]!.trim()}` : step;
}

/**
 * The questions that the agent asks the user in place of a reply or after one
 * (`finalResponse.questionData`), as text: each question, and its options as a
 * list. A request to create a presentation ended with an empty reply and the
 * question whether to keep the open presentation's style, with two options. The
 * pane has it as data to show to its user, and a client of the proxy gets it as
 * the reply's text.
 */
export function powerPointQuestionsText(data: Json): string {
  const questions: Json[] = Array.isArray(data?.questions) ? data.questions : [];
  return questions.map((question) => {
    const options: Json[] = Array.isArray(question?.options) ? question.options : [];
    const lines = options
      .filter((option) => typeof option?.label === "string" && option.label.trim())
      .map((option) => `- ${option.label.trim()}${option.recommended === true ? " (recommended)" : ""}${typeof option.description === "string" && option.description.trim() ? `: ${option.description.trim()}` : ""}`);
    return [typeof question?.questionText === "string" ? question.questionText.trim() : "", ...lines].filter(Boolean).join("\n");
  }).filter(Boolean).join("\n\n");
}

/** The status of a turn in which every one of the agent's own tools failed. */
const ALL_TOOLS_FAILED = "error_all_tools_failed";
/** The status of a turn that names a part that the session's store doesn't have. */
const MISSING_PARTS = "error_missing_part_datas";

/**
 * The statuses of an output that isn't the last output of its turn. Of the four
 * only `partial` was seen on an output: `streaming` was seen on the items that
 * carry a change to the presentation (EDIT), whose status isn't read.
 */
const GOING_ON = new Set(["partial", "streaming", "keep_alive", "in_progress"]);

/**
 * A turn's result for a `responseStatus` of PowerPoint's agent. Among those
 * seen: `complete`, `error_query_canceled` after the proxy's cancel,
 * `error_internal_error` for a model billed by credits,
 * `error_missing_presentation_version` for a turn without parts,
 * `error_missing_part_datas` for one whose parts the session's store doesn't
 * have, and `error_all_tools_failed`, which a turn's reader takes for an answer
 * when the reply has a text. The agent's refusals by policy, none of which was
 * seen, end the turn `Disengaged`, and every other status as the OfficeAgent
 * workflow's statuses do (resultOfStatus).
 */
export function resultOfPowerPointStatus(status: string): OfficeAgentTurnResult {
  if (/^error_(?:dlp_blocked_|rai_policy$|llm_content_filter$|llm_usage_policy_block$)/.test(status)) return { value: "Disengaged", errorCode: status };
  return resultOfStatus(POWERPOINT_AGENT, status);
}

/**
 * The remark with which the agent ends a turn that it took for one without a
 * request about the presentation: "No PowerPoint edit was specified, so I left
 * the presentation unchanged. Please specify which slide to edit and what to
 * change.", "The original request was to create and run `count.sh`. It didn't
 * specify a PowerPoint change, so I left the presentation unchanged.", "The
 * earlier request was for a Python script. What would you like me to change in
 * the PowerPoint?". It came in place of the answer on turns that the server
 * served as `Gpt62Sol`.
 *
 * The pattern has the wordings that were seen, each about PowerPoint or the
 * presentation by name, and the sentence with which the agent asks for a slide
 * and a change ("which slide to edit and what to change"). It has none that is
 * less specific: a client's own task can be about slides or a deck, and an
 * answer such as "I haven't modified the slides directory", "not the
 * presentation layer" or "Please specify which slide to update" isn't the
 * remark. The pattern is looked for anywhere in a reply whose whole text has at
 * most REMARK_MAX_CHARS characters (documentRemark). So a short answer that has
 * one of the wordings in it is taken for the remark too, for example one that
 * ends "No PowerPoint change was requested, so I left the presentation
 * unchanged.", and so is a question to the user about a presentation of the
 * client's own task ("What would you like me to change in the presentation?").
 * A caller that asks again for each such reply gets the reply to one more turn
 * in its place.
 */
const NO_CHANGE_ASKED_FOR = new RegExp(
  [
    // "No PowerPoint edit was specified", "No PowerPoint change was specified", "No PowerPoint edit was requested", "No PowerPoint
    // change was described": in the singular alone, since "no PowerPoint changes were requested" is an answer about a client's own
    // task
    String.raw`\bno PowerPoint (?:edit|change) was (?:specified|requested|described)\b`,
    // "No PowerPoint edit was made": in the singular alone, since "no PowerPoint changes were made" is an answer about a client's
    // own script
    String.raw`\bno PowerPoint (?:edit|change) was made\b`,
    // "It didn't specify a PowerPoint change": with that verb alone, since "the issue doesn't involve any PowerPoint changes" is an
    // answer about a client's own code
    String.raw`\b(?:didn[’']t|did not) specify a PowerPoint (?:edit|change)\b`,
    // "I left the presentation unchanged", "I left the PowerPoint unchanged", "I left PowerPoint unchanged", "I left the presentation
    // untouched": with the agent as the subject, since "the script left the PowerPoint unchanged" is an answer about a client's own code
    String.raw`\bI(?:[’']ve| have)? left (?:the )?(?:PowerPoint presentation|PowerPoint|presentation) (?:unchanged|untouched)\b`,
    // "so I haven't modified the presentation.": with the agent as the subject
    String.raw`\bI (?:haven[’']t|have not) (?:modified|changed|edited) the (?:PowerPoint presentation|PowerPoint|presentation)(?=[.,;!]|\s*$)`,
    // "What would you like me to change in the PowerPoint?", "what you'd like changed in PowerPoint", "… in the PowerPoint presentation."
    String.raw`\bwhat (?:would you|you[’']d|you would) like (?:me to )?(?:changed?|edit(?:ed)?|updated?) in (?:the )?(?:PowerPoint presentation|PowerPoint|presentation)(?=[.,;!?]|\s*$)`,
    // "Please specify which slide to edit and what to change", "… and what should change": the agent's own sentence
    String.raw`\b(?:specify|tell me) which slide to (?:edit|update|change) and what (?:to|should) change\b`,
    // "Please specify the slide and the PowerPoint change you want."
    String.raw`\bthe PowerPoint (?:edit|change|update) you want\b`,
  ].join("|"),
  "i",
);
/**
 * The longest reply that is taken for the remark, in characters without the
 * whitespace around it: a longer one is taken for an answer that has the remark
 * in it. The longest of the remarks in powerpoint-agent.test.ts has 176.
 */
const REMARK_MAX_CHARS = 600;

/** The workflow of PowerPoint's pane: what its turns send, and what the agent's annotations mean. */
export const POWERPOINT_WORKFLOW: OfficeAgentWorkflow = {
  signal: { type: SIGNAL, bases: ["AugLoop_Core_TaskSignal", ...PLAIN_SIGNAL], itemIsRequest: true },
  contract: { type: CONTRACT_SIGNAL, bases: PLAIN_SIGNAL, annotation: CONTRACT },
  reads: (annotationType) => annotationType === OUTPUT || annotationType === EDIT || annotationType === OFFICE_AGENT_MODEL_ADJUSTED,
  conversationInSession: true,
  // Without the pane's Chat mode the agent, on turns served as `Gpt62Sol`, took a message with a tool's output
  // alone for one without a request: 20 of 44 such turns of the bench were answered with the remark below, and 8
  // of 15 of real pi. With this question after the output, 0 of 49 of the bench were, and 2 of 35 of pi
  // (docs/hypotheses.md §85 F266). Of these, 22 of the 49 and 24 of the 35 are of runs with the proxy's forcing
  // retries on, which sent 3 in all.
  afterOutputs: "That's the result. What's the next step, or is the task complete?",
  documentRemark: (reply) => reply.trim().length <= REMARK_MAX_CHARS && NO_CHANGE_ASKED_FOR.test(reply),

  askPermissions(app, c) {
    const unlisten = c.listen((m) => {
      if (m.annotationType !== ALLOWED && m.annotationType !== FORBIDDEN) return;
      unlisten();
      const body: Json = (Array.isArray(m.ops) ? m.ops : []).flatMap((op: Json) => (Array.isArray(op?.items) ? op.items : []))[0]?.body ?? {};
      const flags = Object.entries(body).filter(([k, v]) => typeof v === "boolean" && k.startsWith("is")).map(([k, v]) => `${k}=${v}`).join(", ");
      log.info(m.annotationType === FORBIDDEN ? `${app.name}'s agent refuses the account (${trunc(JSON.stringify(body), 300)})` : `${app.name}'s agent, the account's permissions: ${flags || "none named"}`);
    }, () => unlisten());
    try {
      c.signal(PERMISSION_SIGNAL, PLAIN_SIGNAL, {});
    } catch {
      unlisten();
    }
  },

  /**
   * Put the blank presentation's parts into the session's store: a turn names
   * them by their keys, and one that names a part that the session's store
   * doesn't have fails (`error_missing_part_datas`). This is done once for a
   * session, when it has opened (OfficeAgentSession.connect): the store kept the
   * parts when the session was connected to again.
   */
  async prepare(app, c, signal) {
    const blobs: AugLoopBlob[] = POWERPOINT_BLANK_PARTS.map(({ key, bytes }) => ({ key, bytes }));
    const taken = await c.upload(blobs, signal);
    if (taken !== blobs.length) throw new Error(`${app.name}'s session took ${taken} of the blank presentation's ${blobs.length} parts`);
  },

  turn(t: OfficeAgentTurnContext): OfficeAgentTurnReader {
    const { app, model, out } = t;
    /** What the pane tells the agent once it has a turn's answer. */
    let taskId = "";
    let resultId = "";
    let conversationId = "";
    /** The steps of the chain of thought that the server takes from a fixed list: they are not the model's reasoning. */
    const fixed = new Set<string>();
    /** The ID that the server serves the turn with, once it has said so. */
    let served = "";
    /** The agent has begun the turn: something of its own work has come, after the server's acknowledgement of the signal. */
    let begun = false;
    /** The reply's pieces so far. */
    let streamed = "";

    /** The server names the ID it serves the turn with: on an entry of the picker, another one means that another model answers. */
    const servedWith = (id: string) => {
      if (served.toLowerCase() === id.toLowerCase()) return;
      served = id;
      out.contentOrigin = `${app.name}/${id}`;
      const asked = model.selectedModel;
      if (asked.toLowerCase() === id.toLowerCase() || asked === "Auto" || !app.models.includes(model)) return;
      log.info(`${app.name}'s agent serves ${asked} with ${id} for the signed-in account — stopping the turn`);
      t.cancel();
      t.end({
        value: "Forbidden",
        errorCode: OFFICE_AGENT_MODEL_NOT_SERVED,
        message: `${app.name}'s agent doesn't serve ${model.base} to the signed-in account: it answers ${asked} with ${id}${modelNamed(id)}. Ask for that model, or for auto(${app.backend}).`,
      });
    };

    const thoughts = (text: string, own: boolean) => {
      for (const step of stepsOf(text)) {
        if (!own) fixed.add(step);
        else if (!fixed.has(step)) out.thought(stepText(step), "");
      }
    };

    return {
      // A turn that goes again is another query for the agent: the task, the result and the conversation that the first
      // one's outputs named aren't kept for it.
      signal: ({ requestId, conversationId: server, clientConversationId }) => (begun = false, streamed = taskId = resultId = conversationId = "", powerPointChatSignal({
        query: t.text,
        agentModelType: model.selectedModel,
        effort: t.effort,
        queryId: requestId,
        conversationId: server,
        clientConversationId,
        webSearch: t.webSearch,
        chatMode: model.chatMode,
      })),

      // The agent's first output of a turn came within 2 s in 90% of the turns of under 100,000 characters, and once
      // only after 39.8 s. It reads the presentation before anything else: that reading came 3 to 10 s after the signal
      // in most turns, and after 2 and 5 minutes in two turns of 100 (2026-12-28 and 29).
      waiting: () => !begun,

      item(at, b) {
        if (at === OFFICE_AGENT_MODEL_ADJUSTED) {
          if (b.requestId !== t.requestId()) return;
          t.heard();
          officeAgentAdjusted(t, b);
          return;
        }
        if (b.queryId !== t.requestId()) return;
        t.heard();
        if (at === EDIT) {
          begun = true;
          // A change to the presentation, which the pane applies to the open document and answers. The
          // proxy has no presentation open and applies nothing: the agent goes on to its reply without an answer.
          log.info(`${app.name}'s agent sent a change to the presentation for turn ${t.n} (edit ${b.pptEditsPayload?.editId ?? "without an ID"}) — not applied: no presentation is open here`);
          return;
        }
        t.follow(b.sydneyConversationId);
        if (typeof b.sydneyConversationId === "string" && b.sydneyConversationId) conversationId = b.sydneyConversationId;
        if (typeof b.taskId === "string" && b.taskId) taskId = b.taskId;
        if (typeof b.resultId === "string" && b.resultId) resultId = b.resultId;
        // The phrases that the pane shows in turn while the agent works come from the server, and so does each such step.
        const rotation: Json = b.headerRotation ?? {};
        for (const phrase of [...(Array.isArray(rotation.beginningPhrases) ? rotation.beginningPhrases : []), ...(Array.isArray(rotation.genericPhrases) ? rotation.genericPhrases : [])]) {
          if (typeof phrase === "string") fixed.add(`**${phrase}**`);
        }
        const used: unknown = b.agentTelemetry?.agentModelTypeUsed ?? b.finalResponse?.agentTelemetry?.agentModelTypeUsed;
        if (typeof used === "string" && used) servedWith(used);
        if (out.finished) return;

        const chunk: unknown = b.chunkContent;
        // The phrases that the server sends while it waits are no sign of the agent's work; every other piece is.
        if (typeof b.chunkType === "string" && b.chunkType !== "thoughts_hardcoded") begun = true;
        if (typeof chunk === "string" && chunk) {
          if (b.chunkType === "response") {
            streamed += chunk;
            out.chat(chunk, "working", t.requestId());
          } else if (b.chunkType === "thoughts_hardcoded") thoughts(chunk, false);
          else if (b.chunkType === "thoughts_generated" || b.chunkType === "thoughts") thoughts(chunk, true); // `thoughts` wasn't seen
          // The other chunks report the agent's own steps (`hook_call`, `slide_activity`, `slide_update`) and carry no text that the model wrote.
        }

        const status: string = typeof b.responseStatus === "string" ? b.responseStatus : "";
        // An output without a status, or with one of GOING_ON, isn't taken for the turn's last output, also when it has
        // a final response. Of the others, one with `complete`, with a status that begins with `error_` or with a final
        // response is the turn's last output, and one that has none of these is taken for one more output of a turn that
        // goes on. Every last output that was seen had `complete` or a status that begins with `error_`.
        if (!status || GOING_ON.has(status)) return;
        if (status !== "complete" && !status.startsWith("error_") && (typeof b.finalResponse !== "object" || b.finalResponse === null)) {
          log.info(`${app.name} turn ${t.n}: an output with the status ${JSON.stringify(trunc(status, 80))}, which isn't known, and without a final response — the turn goes on`);
          return;
        }
        begun = true;
        const final: Json = b.finalResponse ?? {};
        // The final response has the whole chain of thought again, its fixed steps too, and can have a summary that no chunk carried.
        if (typeof final.thoughts === "string") thoughts(final.thoughts, true);
        // What the server decided for the turn: the model's ID, and the reasoning level that it ran at.
        const decision: Json = b.modelDecision ?? {};
        if (typeof decision.resolvedModel === "string" && decision.resolvedModel) {
          const level = typeof decision.resolvedEffort === "string" && decision.resolvedEffort ? `@${decision.resolvedEffort}` : "";
          out.contentOrigin = `${app.name}/${decision.resolvedModel}${level}`;
          log.info(`${app.name} turn ${t.n}: the server resolved ${model.selectedModel} to ${decision.resolvedModel}${level ? ` at ${decision.resolvedEffort}` : ""}`);
        }
        const reply: string = typeof final.assistantResponse === "string" ? final.assistantResponse : "";
        const questions = powerPointQuestionsText(final.questionData);
        if (questions) log.info(`${app.name} turn ${t.n}: the agent asks the user ${questions.split("\n\n").length} question(s)${reply.trim() ? " after its reply" : " in place of a reply"}`);
        const answer = questions ? (reply.trim() ? `${reply.trimEnd()}\n\n${questions}` : questions) : reply;
        // The agent's own tools failed, and the model answered without them: the reply is the turn's answer, in the
        // last output or in the pieces before it. The agent reads the presentation on every turn; twice that failed,
        // after 18 and 123 s, and the reply came then.
        const answeredWithoutTools = status === ALL_TOOLS_FAILED && (answer.trim() !== "" || streamed.trim() !== "");
        if (answeredWithoutTools) log.info(`${app.name} turn ${t.n}: the agent's own tools failed (${status}), and the model answered without them`);
        if (status === "complete" || answeredWithoutTools) {
          // The final text is the whole reply. Its pieces can lack the end: the pieces of 332 replies that ended with
          // a code fence lacked the fence's three characters, which the final text had (each such reply that was
          // served as `Gpt62Sol`, and each one that was served as a Claude ID and came in more than one piece). A
          // final text that doesn't begin with the pieces, which wasn't seen, is the reply too.
          if (answer.startsWith(streamed)) {
            if (answer.length > streamed.length) out.chat(answer.slice(streamed.length), "working", t.requestId());
          } else if (answer) out.whole(answer);
          t.end({ value: "Success" });
          return;
        }
        // The agent's answer to the proxy's cancel.
        if (t.stopped() && status.startsWith("error_query_canceled")) {
          t.finish();
          return;
        }
        const result = resultOfPowerPointStatus(status);
        t.end(result, result.value === "Disengaged" ? "Disengaged" : null);
      },

      /** After an answered turn the pane tells the agent that it has the answer: the turn is a task of the session, and this marks it handled. */
      ended(result) {
        // The session's store doesn't have the parts that the turn named, though they were put there: no turn of
        // this session can be answered. Its connection is closed, so that the next turn opens a session, whose
        // store gets the parts.
        if (result?.errorCode === MISSING_PARTS) {
          const c = t.connection();
          log.info(`${app.name} turn ${t.n}: the session's store doesn't have the presentation's parts — closing the session's connection`);
          c.close();
          return;
        }
        if (result?.value !== "Success" || !taskId || !resultId || !conversationId) return;
        try {
          t.connection().ask(TASK, TASK_SIGNAL, PLAIN_SIGNAL, { taskUpdateType: "TaskStatus", conversationId, taskId, taskStatus: "handled", resultId });
          t.sent();
        } catch {
          // the session closed with the turn's last annotation
        }
      },
    };
  },
};

/** ` (<the proxy's name for the model>)` for an ID of the picker. */
function modelNamed(id: string): string {
  const entry = POWERPOINT_MODELS.find((m) => m.selectedModel.toLowerCase() === id.toLowerCase());
  return entry ? ` (${entry.base}(ppt))` : "";
}

/**
 * PowerPoint, as an Office app's agent's session and turns need it (office-agent.ts). The backend's name is
 * short because a user types a backend's name, in a model ID for example (`auto(ppt)`). This module, its
 * constants and the allowances (`powerpoint-sonnet-5.5`), which no user types, have the app's whole name.
 */
export const POWERPOINT_AGENT: OfficeAgentApp = {
  backend: "ppt",
  name: "PowerPoint",
  client: POWERPOINT_CLIENT,
  models: POWERPOINT_MODELS,
  contractApp: "powerpoint",
  contractEntryIds: false,
  history: { source: "powerpoint", productThreadType: "PowerPoint", scenario: "PowerPointSidepaneWorkCopilot" },
  workflow: POWERPOINT_WORKFLOW,
};
