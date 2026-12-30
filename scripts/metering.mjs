// Prints the allowances that M365 reports the account has left: the account's metering map, and the
// model contracts of the Office apps' Copilot agents.
//
// The final item of every Chathub turn under the paid scenario (`OfficeWebPaidCopilot` + `Premium`)
// carries `throttling.metering`, a map of `{<key>: {remainingAllowance: n}}` (API doc §5, priority
// access). StreamHub turns carry no such map (API doc §13), so this script always uses Chathub. It
// sends one turn, agent-less, on a tone that no model answers (`Grok_Auto`, core's METERING_ROUTE,
// unless --tone names another). An Office app's pane asks a model contract what the account may use
// (API doc §15), and the script asks the contracts of the agents of Word, Excel and PowerPoint as the
// proxy does: without a turn. It prints these parts, a blank line apart:
//
// 1. Whose map it is (the token's `upn`), when it was read, and the turn it came from, with the
//    service version the turn's result names:
//
//      Chathub metering for user@contoso.com, read 2026-12-22T03:03:11.641Z
//      from a Grok_Auto turn on OfficeWebPaidCopilot (service 1.0.03640.75410)
//
// 2. The budgets in METERED_BUDGETS (priority-access.ts) that the map has as a table: each one's
//    daily and weekly allowance left and the keys they are read from, "-" for a key of the two that
//    the map doesn't have. A budget with neither key in the map is left out: accounts differ in the
//    models they have an allowance of. The `Word` ones are those of Word's Copilot agent:
//
//      Budget            Daily  Weekly  Keys (daily / weekly)
//      Opus                 40      74  ClaudeOpusQueryDaily / ClaudeOpusQuery75
//      Sonnet 5.5           80     150  ClaudeSonnet55QueryDaily / ClaudeSonnet55QueryWeekly
//      Word Opus 5.5        38      44  ClaudeOpus55QueryDailyWord / ClaudeOpus55QueryWeeklyWord
//      Word Opus 5, 4.8     40      44  ClaudeOpusQueryDailyWord / ClaudeOpusQueryWeeklyWord
//
// 3. Every other key in the map, sorted by name, one line each, indented two spaces: the key, then
//    its allowance left, right-aligned in a column of its own, four spaces after the widest key:
//
//      Other keys (no budget in METERED_BUDGETS)
//        ClaudeOpusQuery       100
//        ClaudeOpusQueryDev      5
//        DeepResearch          100
//
// 4. For Word, then for Excel, then for PowerPoint: when its model contract was asked, and a table of
//    what the contract said of each model. A row has the proxy's ID for the model ("-" for an ID that the
//    proxy has no model for), the ID that a turn on it sends, the contract's state for it with the
//    reason of a restriction, its count where the contract has one (what is left, of how many, for
//    which period), and the budget in METERED_BUDGETS that the proxy's table names for the model,
//    with or without a count. Word's contract has the count of the one of an allowance's two periods
//    that has fewer turns left (hypotheses §78 F239), and the contracts of Excel and of PowerPoint
//    have given counts of turns for a day only (§82 F250, §85 F265). The rows are the entries of the app's
//    picker but `Auto`, for which the contract has no entry, and then one model of each allowance
//    that no entry of the picker counts on and that the proxy has a model ID for:
//
//      Word's model contract, asked 2026-12-22T03:16:02.118Z
//      Model                          ID                           State                                                      Left  Of  Period  Budget
//      claude-sonnet-5.5(word)        anthropic-claude-sonnet-5-5  available                                                    78  80  daily   Word Sonnet 5.5
//      claude-opus-5.5(word)          Opus55                       available                                                    38  40  daily   Word Opus 5.5
//      claude-fable-5.2(word)_credit  ClaudeSlot13                 disabled_by_billing (billing_access_denied: not_entitled)     -   -  -       -
//      gpt-6.2-sol(word)              Gpt5Slot12                   available                                                    32  75  weekly  Word GPT-6.2 Sol
//      gpt-6.2-astra(word)_credit     Gpt5Slot13                   disabled_by_billing (billing_access_denied: not_entitled)     -   -  -       Word GPT-6.2 Astra
//      gpt-6.3-astra(word)_credit     Gpt5Slot14                   disabled_by_billing (billing_access_denied: not_entitled)     -   -  -       Word GPT-6.3 Astra
//      gpt-6.1-sol(word)              GPT6-sol                     available                                                     -   -  -       -
//      claude-opus-5(word)            Opus5                        available                                                    40  40  daily   Word Opus 5, 4.8
//      -                              gpt61sol                     available                                                    40  40  daily   Word GPT-6.1 Sol
//
//    A count of Copilot credits has "credits" after its period. An account whose contract counts no
//    model has "-" for the count in each row, as a non-premium account had (hypotheses §78 F241,
//    §82 F250).
//
// An entry of the map that holds anything but a number in `remainingAllowance` is printed as JSON.
// The map is read after the turn, so with a tone that a budget counts, that budget shows one less
// than it had before the turn. No model answers the default tone: M365 refuses the turn itself, and
// that is no failure here when the turn carries the map. Any other turn that doesn't end `Success`, a
// throttled one among them, is reported on stderr, with its result's value, error code and message,
// or the connection's error. With `--tone Magic` the script sends a turn that a model answers.
//
// Usage (inside `nix develop`, from the repository root):
//   node scripts/metering.mjs [--tone <tone>] [--contracts-only]
//
//   --tone <tone>      the tone of the Chathub turn (default Grok_Auto)
//   --contracts-only   print the Office apps' model contracts only, and send no turn
//
// Exit status: 0 when every part was printed; 1 when the turn couldn't be sent (no sign-in, no
// connection) or carried no map, or a contract gave no answer (the other parts are still printed), or an
// option was refused, which is before anything is asked; 75 when the turn budget let no turn go (below;
// the contracts are printed), also when a contract gave no answer then.
//
// Cost: one Chathub turn of about 2 s, which counts towards the account's throttle like any other. It
// lowers no allowance: 109 in a row on a premium account left all 26 keys of its map as they were, and
// 3 on a non-premium account all 61 of its, `TotalTurnUsageDaily` (its turns left today) among them
// (2026-12-22, hypotheses §78 F237). The asks of the contracts run no model, and the account's throttle
// didn't count the asks of Word's contract (§78 F239). There are three for Word and three for Excel, the
// asks of an app on one connection: a median of 2.5 s for the first one and of 0.8 s for each of the other
// two, and 7.7 s at most (2026-12-27 and 28). There is one for PowerPoint: the first ask on a connection of
// `scripts/office-agent-probe.mjs --contract` took 1.4 to 2.0 s (11 asks on a premium account, 2026-12-28
// and 29). The allowances of Excel's agent and of PowerPoint's agent are in no map (§82 F250, §85 F265), and
// those of Word's agent are in both: the map has the two counts of each, and the contract the one of the
// period with fewer turns left.
// `node scripts/office-agent-probe.mjs [--app excel|ppt] --contract [<model>…]` prints a contract's answer
// about other IDs.
//
// The turn's chat: M365 stores a chat for the turn (hypotheses §83 F258). While it asks the contracts,
// the script asks the account's Copilot history to delete that chat: 4 s after the turn, 6 s after that
// request's answer and 10 s after the next one, until an answer names the conversation as deleted. When
// none of the three did, the script says so on stderr, with the command that deletes the chat and what
// else that command deletes, and the exit status is as it would be without that.
//
// The turn and the account's turn budget (core turn-budget.ts):
// - With M365_AVOID_THROTTLING=1 the turn waits until the budget has room for it, as a turn of the
//   proxy does, and the script says on stderr how long that is. When it is longer than the proxy lets
//   a request wait (M365_BUDGET_MAX_WAIT_MIN, 15 minutes; a throttle that still holds, usually), no
//   turn is sent, the contracts are printed, and the script exits 75.
// - With M365_DEBUG=1 the turn is written to the debug log as the proxy writes its own, so a proxy or
//   a bench on the same account counts it. Without it they don't see it.

import { realpathSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import {
  BACKENDS, METERED_BUDGETS, METERING_ROUTE, createLogger, decodeJwt, deleteChatConversationWhenStored, formatModelId, getToken, listModelEntries,
  officeAgentFor, readOfficeAgentContract,
} from "../packages/core/dist/index.mjs";
import { oneTurn } from "./_probe-chat.mjs";
import { EXIT_HELD, turnMayGo } from "./_turn-budget.mjs";

/** The paid scenario, the licence type it is sent with, and the tone that no model answers there. */
export const { scenario: SCENARIO, licenseType: LICENSE_TYPE, tone: DEFAULT_TONE } = METERING_ROUTE;

const PROMPT = "Reply with exactly the single word: pong";

/** When the deletion of the turn's chat is asked for, each after the answer before it, until an answer names the conversation as deleted. */
const DELETE_AFTER_MS = [4_000, 6_000, 10_000];

const USAGE = "Usage: node scripts/metering.mjs [--tone <tone>] [--contracts-only]";

// The turn budget counts the turns in the debug logs by the lines that core's session writes for each
// one. This turn doesn't go through that session, so the same lines are written here.
const sessionLog = createLogger("session");

/**
 * What a metering entry holds: its `remainingAllowance` when that is a number and the entry holds
 * nothing else, otherwise the entry as JSON.
 */
export function allowanceOf(entry) {
  const plain = entry !== null && typeof entry === "object" && !Array.isArray(entry) &&
    Object.keys(entry).length === 1 && Number.isFinite(entry.remainingAllowance);
  return plain ? entry.remainingAllowance : JSON.stringify(entry);
}

/**
 * `throttling.metering` as a Map from each key to what its entry holds; null when the turn carried
 * no map or an empty one. Not core's `parseMetering`: that drops an entry that isn't
 * `{remainingAllowance: n}`, and this script prints every entry M365 sends.
 */
export function readMetering(raw) {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const entries = Object.entries(raw);
  return entries.length ? new Map(entries.map(([key, entry]) => [key, allowanceOf(entry)])) : null;
}

/**
 * One row per budget that the map has a key of, in the order `budgets` lists them: its label, its two
 * keys and their values.
 */
export function budgetRows(metering, budgets = METERED_BUDGETS) {
  return Object.values(budgets).filter(({ daily, weekly }) => metering.has(daily) || metering.has(weekly)).map(({ label, daily, weekly }) => ({
    label,
    dailyKey: daily,
    weeklyKey: weekly,
    daily: metering.get(daily),
    weekly: metering.get(weekly),
  }));
}

const byCodeUnits = (a, b) => (a < b ? -1 : a > b ? 1 : 0);

/** The keys that no budget in `budgets` reads, as `[key, value]` pairs sorted by key. */
export function otherKeys(metering, budgets = METERED_BUDGETS) {
  const read = new Set(Object.values(budgets).flatMap(({ daily, weekly }) => [daily, weekly]));
  return [...metering].filter(([key]) => !read.has(key)).sort(([a], [b]) => byCodeUnits(a, b));
}

/**
 * Rows of cells as lines: columns `gap` spaces apart, each as wide as its widest cell. A column that
 * `rightAligned` marks is padded on the left, any other on the right, except a last column, which is
 * not padded, so that no line ends in spaces.
 */
function columnLines(rows, rightAligned, gap = 2) {
  const widths = rows[0].map((_, i) => Math.max(...rows.map((cells) => cells[i].length)));
  const pad = (text, i, last) => (rightAligned[i] ? text.padStart(widths[i]) : last ? text : text.padEnd(widths[i]));
  return rows.map((cells) => cells.map((text, i) => pad(text, i, i === cells.length - 1)).join(" ".repeat(gap)));
}

/** The two lines above the table: whose map it is and when it was read, then the turn it came from. */
export function formatHeader({ account, readAt, tone, scenario, serviceVersion }) {
  const service = serviceVersion ? ` (service ${serviceVersion})` : "";
  return `Chathub metering for ${account}, read ${readAt}\nfrom a ${tone} turn on ${scenario}${service}`;
}

/** The budget rows as a table, the allowances right-aligned, "-" for a key the map doesn't have. */
export function formatBudgetTable(rows) {
  const value = (v) => (v === undefined ? "-" : String(v));
  return columnLines([
    ["Budget", "Daily", "Weekly", "Keys (daily / weekly)"],
    ...rows.map((row) => [row.label, value(row.daily), value(row.weekly), `${row.dailyKey} / ${row.weeklyKey}`]),
  ], [false, true, true, false]).join("\n");
}

/**
 * The other keys under a title, one line each, indented two spaces: the key, then its value,
 * right-aligned in a column of its own, four spaces after the widest key.
 */
export function formatOtherKeys(entries) {
  const lines = entries.length
    ? columnLines(entries.map(([key, value]) => [key, String(value)]), [false, true], 4)
    : ["(none)"];
  return ["Other keys (no budget in METERED_BUDGETS)", ...lines.map((line) => `  ${line}`)].join("\n");
}

/**
 * How a turn failed: its result's value, error code and message, and the connection's error; null
 * when it ended `Success` without an error.
 */
export function failureOf(turn) {
  if (turn.result?.value === "Success" && !turn.error) return null;
  const what = [turn.result?.value ?? "no result", turn.result?.errorCode, turn.error].filter(Boolean).join(", ");
  const message = typeof turn.result?.message === "string" ? turn.result.message.replace(/\s+/g, " ").trim() : "";
  return message ? `${what}: ${message}` : what;
}

/**
 * What to report of a turn on `tone`: how it failed (failureOf), or null when it ended as it should.
 * A turn on DEFAULT_TONE should end in M365's own refusal, which comes from `BotConnection`.
 */
export function reportOf(turn, tone) {
  const refused = tone === DEFAULT_TONE && turn.contentOrigin === "BotConnection" && turn.result?.value !== "Throttled";
  return refused && !turn.error ? null : failureOf(turn);
}

/**
 * One row per entry of a model contract (core's readOfficeAgentContract), in the order given: the
 * proxy's ID for the model, from `ids` by the ID that a turn sends, the contract's state with the
 * reason of a restriction, the entry's count, and the label of the budget that the proxy counts the
 * model's turns on. A part that the entry doesn't have is undefined.
 */
export function contractRows(entries, ids = new Map(), budgets = METERED_BUDGETS) {
  return entries.map((entry) => ({
    model: ids.get(entry.modelId),
    id: entry.modelId,
    state: entry.reason ? `${entry.state} (${entry.reason})` : entry.state,
    left: entry.count?.left,
    total: entry.count?.total,
    period: entry.count ? [entry.count.period, entry.count.unit === "credits" ? "credits" : ""].filter(Boolean).join(" ") : undefined,
    budget: entry.budget ? budgets[entry.budget]?.label : undefined,
  }));
}

/** An app's contract rows under a line that names the app and the time of the ask; "-" for a part that a row doesn't have. */
export function formatContract({ app, askedAt, rows }) {
  const value = (v) => (v === undefined || v === "" ? "-" : String(v));
  const table = columnLines([
    ["Model", "ID", "State", "Left", "Of", "Period", "Budget"],
    ...rows.map((row) => [value(row.model), row.id, value(row.state), value(row.left), value(row.total), value(row.period), value(row.budget)]),
  ], [false, false, false, true, true, false, false]);
  return [`${app}'s model contract, asked ${askedAt}`, ...(rows.length ? table : ["(no entry)"])].join("\n");
}

/**
 * What to say when the history didn't name the conversation of the script's turn, sent at `sentAt`, as
 * deleted: the command that deletes a chat of it, and what else that command deletes. Its time is
 * `sentAt` without the milliseconds: a premium account's history dated 98% of the `Completed` chats from
 * 2026-12-18 on in whole seconds (hypotheses §83 F258), and should it date the turn's own chat so, the
 * command with the milliseconds could leave that chat out.
 */
export function chatLeftMessage(sentAt) {
  const since = `${sentAt.toISOString().slice(0, 19)}Z`;
  return `The history didn't name the conversation of the script's turn as deleted. If the turn left a chat, \`node scripts/delete-conversations.mjs --only chat --since ${since}\` deletes it, and with it every other conversation of M365 Copilot Chat that was answered since then, the user's own and those of a running proxy included. With \`--dry-run\` it counts them and deletes nothing.`;
}

/** The proxy's ID for each model of a backend, as `/v1/models` lists it, by the ID that a turn on it sends. */
function modelIds(backend) {
  return new Map(listModelEntries([backend]).map((entry) => [entry.officeModel, formatModelId(entry)]));
}

function parseOptions(argv) {
  try {
    return parseArgs({ args: argv, options: { tone: { type: "string", default: DEFAULT_TONE }, "contracts-only": { type: "boolean", default: false } } }).values;
  } catch (error) {
    throw new Error(`${error.message}\n${USAGE}`);
  }
}

/**
 * Send the turn and print the map's parts. Returns the exit status that this part asks for. `sent`
 * is told the ID of the turn's conversation, whose chat M365 stores although it is a temporary one, and
 * the time just before the turn was sent.
 */
async function printMap(tone, print, sent) {
  if (!(await turnMayGo())) return EXIT_HELD;
  const token = await getToken();
  const claims = decodeJwt(token);
  sessionLog.info(`Chat turn 0: model=${tone}, isFirst=true, text=${JSON.stringify(PROMPT)}`);
  const sentAt = new Date();
  const r = await oneTurn({
    token, claims, agentId: null, text: PROMPT,
    transport: "chathub", scenario: SCENARIO, licenseType: LICENSE_TYPE, tone,
  });
  if (r.result?.value === "Throttled") sessionLog.info(`Turn result: Throttled${r.result.errorCode ? ` (${r.result.errorCode})` : ""}`);
  sent(r.conversationId, sentAt);
  const readAt = new Date().toISOString();
  const metering = readMetering(r.throttle?.metering);
  // Without a map M365's refusal is reported too, since it says why there is none.
  const failure = metering ? reportOf(r, tone) : failureOf(r);
  if (failure) console.error(`The ${tone} turn on ${SCENARIO} did not succeed: ${failure}`);
  if (!metering) {
    console.error("The turn carried no metering map");
    return 1;
  }
  const account = claims.upn ?? claims.unique_name ?? claims.oid;
  print([
    formatHeader({ account, readAt, tone, scenario: SCENARIO, serviceVersion: r.serviceVersion }),
    formatBudgetTable(budgetRows(metering)),
    formatOtherKeys(otherKeys(metering)),
  ].join("\n\n"));
  return 0;
}

/** Ask an Office app's model contract and print its part. Returns the exit status that this part asks for. */
async function printContract(app, print) {
  const askedAt = new Date().toISOString();
  let entries;
  try {
    entries = await readOfficeAgentContract(app);
  } catch (error) {
    console.error(`${app.name}'s model contract gave no answer: ${error?.message ?? error}`);
    return 1;
  }
  print(formatContract({ app: app.name, askedAt, rows: contractRows(entries, modelIds(app.backend)) }));
  return 0;
}

async function main() {
  const { tone, "contracts-only": contractsOnly } = parseOptions(process.argv.slice(2));
  let printed = false;
  /** Print a part, a blank line after the one before it. */
  const print = (part) => {
    console.log(printed ? `\n${part}` : part);
    printed = true;
  };
  const statuses = [];
  // The chat that the turn leaves in the Copilot history is deleted while the contracts are asked.
  // The script awaits the deletion, so its waits keep the process running: without `keepAlive` Node would end
  // the script at the first wait after the contracts, with exit status 13 and the chat left.
  let chatDeleted = null;
  let turnSentAt = null;
  const deleteChat = (conversationId, sentAt) => {
    turnSentAt = sentAt;
    chatDeleted = deleteChatConversationWhenStored(getToken, conversationId, DELETE_AFTER_MS, { keepAlive: true });
  };
  // A turn that can't be sent (no sign-in, no connection) leaves the contracts to print.
  if (!contractsOnly) statuses.push(await printMap(tone, print, deleteChat).catch((error) => { console.error(error?.message ?? error); return 1; }));
  for (const app of BACKENDS.map(officeAgentFor).filter(Boolean)) statuses.push(await printContract(app, print));
  if (chatDeleted && !(await chatDeleted)) console.error(chatLeftMessage(turnSentAt));
  // The turn budget's hold is what a caller acts on first: it says when to try again.
  process.exitCode = statuses.includes(EXIT_HELD) ? EXIT_HELD : statuses.find((status) => status !== 0) ?? 0;
}

/** Whether Node runs this file as its main script, also when started through a symlink. */
function runAsMain() {
  if (!process.argv[1]) return false;
  try {
    return realpathSync(process.argv[1]) === fileURLToPath(import.meta.url);
  } catch {
    return false;
  }
}

if (runAsMain()) {
  try {
    await main();
  } catch (error) {
    console.error(error?.message ?? error);
    process.exitCode = 1;
  }
}
