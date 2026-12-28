// Prints the account's metering map: the allowances M365 reports the account has left.
//
// The final item of every Chathub turn under the paid scenario (`OfficeWebPaidCopilot` + `Premium`)
// carries `throttling.metering`, a map of `{<key>: {remainingAllowance: n}}` (API doc §5, priority
// access). StreamHub turns carry no such map (API doc §13), so this script always uses Chathub. It
// sends one turn, agent-less, on a tone that no model answers (`Grok_Auto`, core's METERING_ROUTE,
// unless --tone names another), and prints three parts, a blank line apart:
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
// An entry that holds anything but a number in `remainingAllowance` is printed as JSON. The map is
// read after the turn, so with a tone that a budget counts, that budget shows one less than it had
// before the turn. No model answers the default tone: M365 refuses the turn itself, and that is no
// failure here when the turn carries the map. Any other turn that doesn't end `Success`, a throttled
// one among them, is reported on stderr, with its result's value, error code and message, or the
// connection's error. When the turn carried no map, the script exits 1: with `--tone Magic` it sends
// a turn that a model answers.
//
// Usage (inside `nix develop`, from the repository root):
//   node scripts/metering.mjs [--tone <tone>]
//
// Cost: one Chathub turn of about 2 s, which counts towards the account's throttle like any other. It
// lowers no allowance: 109 in a row on a premium account left all 26 keys of its map as they were, and
// 3 on a non-premium account all 61 of its, `TotalTurnUsageDaily` (its turns left today) among them
// (2026-12-22, hypotheses §78 F237). Word's model contract has the lower of a Word model's two counts
// without a turn: `node scripts/office-agent-probe.mjs --contract` prints them for the models of Word's
// picker, and with `claude-opus-5` behind it for Opus 5 and 4.8 too (§78 F239).
//
// The turn and the account's turn budget (core turn-budget.ts):
// - With M365_AVOID_THROTTLING=1 the turn waits until the budget has room for it, as a turn of the
//   proxy does, and the script says on stderr how long that is. When it is longer than the proxy lets
//   a request wait (M365_BUDGET_MAX_WAIT_MIN, 15 minutes; a throttle that still holds, usually), no
//   turn is sent and the script exits 75.
// - With M365_DEBUG=1 the turn is written to the debug log as the proxy writes its own, so a proxy or
//   a bench on the same account counts it. Without it they don't see it.

import { realpathSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { METERED_BUDGETS, METERING_ROUTE, createLogger, decodeJwt, getToken } from "../packages/core/dist/index.mjs";
import { oneTurn } from "./_probe-chat.mjs";
import { EXIT_HELD, turnMayGo } from "./_turn-budget.mjs";

/** The paid scenario, the licence type it is sent with, and the tone that no model answers there. */
export const { scenario: SCENARIO, licenseType: LICENSE_TYPE, tone: DEFAULT_TONE } = METERING_ROUTE;

const PROMPT = "Reply with exactly the single word: pong";

const USAGE = "Usage: node scripts/metering.mjs [--tone <tone>]";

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

function parseOptions(argv) {
  try {
    return parseArgs({ args: argv, options: { tone: { type: "string", default: DEFAULT_TONE } } }).values;
  } catch (error) {
    throw new Error(`${error.message}\n${USAGE}`);
  }
}

async function main() {
  const { tone } = parseOptions(process.argv.slice(2));
  if (!(await turnMayGo())) {
    process.exitCode = EXIT_HELD;
    return;
  }
  const token = await getToken();
  const claims = decodeJwt(token);
  sessionLog.info(`Chat turn 0: model=${tone}, isFirst=true, text=${JSON.stringify(PROMPT)}`);
  const r = await oneTurn({
    token, claims, agentId: null, text: PROMPT,
    transport: "chathub", scenario: SCENARIO, licenseType: LICENSE_TYPE, tone,
  });
  if (r.result?.value === "Throttled") sessionLog.info(`Turn result: Throttled${r.result.errorCode ? ` (${r.result.errorCode})` : ""}`);
  const readAt = new Date().toISOString();
  const metering = readMetering(r.throttle?.metering);
  // Without a map M365's refusal is reported too, since it says why there is none.
  const failure = metering ? reportOf(r, tone) : failureOf(r);
  if (failure) console.error(`The ${tone} turn on ${SCENARIO} did not succeed: ${failure}`);
  if (!metering) throw new Error("The turn carried no metering map");
  const account = claims.upn ?? claims.unique_name ?? claims.oid;
  console.log([
    formatHeader({ account, readAt, tone, scenario: SCENARIO, serviceVersion: r.serviceVersion }),
    formatBudgetTable(budgetRows(metering)),
    formatOtherKeys(otherKeys(metering)),
  ].join("\n\n"));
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
