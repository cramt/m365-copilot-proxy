import { createLogger } from "./log.js";
import { METERED_BUDGETS, exhaustionOfAllowance, forgetPriorityAccessExhaustion, meteredAllowance, type MeteredBudget } from "./priority-access.js";
import { spareTurn } from "./turn-budget.js";

const log = createLogger("metering");

// --- What is left of the allowances that a turn doesn't report --------------------
//
// A turn of an Office app's agent doesn't say what is left of the model's
// allowance, but for some once 90% of it is used. The counts kept here are those
// of the names that METERED_BUDGETS gives an allowance's two periods, which for
// Word's allowances are keys of Chathub's metering map (`…Word`). Four things
// keep them, the first three without a turn sent for them:
//
// - The app's model contract, which a session of the agent asks as the app's pane
//   does (office-agent.ts). It runs no model, the account's throttle doesn't count
//   it, and it has the count of the one of a model's two periods that has fewer
//   turns left (noteAllowanceCount; the last two are measured on Word's contract,
//   docs/hypotheses.md §78 F239). Where the contract has a count of a model, the
//   counts of its allowance come from here: no turn is sent for them, and the
//   other period's count is known only when a map has brought it.
// - The proxy's own turns. Each answered one takes one from its model's daily and
//   its weekly count (noteMeteredTurn), except on PowerPoint's two budgets, whose
//   counts the proxy's turns weren't seen to lower (`ownTurns: false`).
// - The map of every turn that the proxy sends over Chathub for a request
//   (noteMetering): its final item carries `throttling.metering`. A paid-scenario
//   turn's map has Word's allowances beside those of Chathub's own models, and the
//   map of a premium account's included-scenario turn has those of GPT-6.2 Sol
//   alone (docs/hypotheses.md §61 F167), each with both of its counts. Both counts
//   fall together, so with one map of the day the count that the contract doesn't
//   name follows from the one that it names.
// - A turn sent to read a map (session.ts `readMetering`). The account's throttle
//   counts it as it counts any turn, though no model answers it (§78 F237).
//
// So a reading turn is sent only for an allowance that the contract has no count
// of, on a model that the contract serves (office-agent.ts
// `refreshOfficeAgentAllowance`), and then only (readDue):
//
// - on a UTC day on which this process has had no map with the allowance's two
//   keys yet: the daily allowances start again at 00:00 UTC;
// - for counts older than READ_EVERY_MS that the proxy's own turns have changed
//   since, or by which the model is used up: one of the two is 0 and the other
//   isn't.
//
// Two never go within READ_EVERY_MS. None goes while the account is throttled or the
// turn budget has no room for it and a request's turn above the reserve
// (turn-budget.ts `spareTurn`), or again on a UTC day on which one ended without a
// map. None goes for an allowance whose keys the map doesn't have (`inMap: false`,
// the allowances of Excel's agent and of PowerPoint's agent).
//
// Nothing waits for a count. A request acts on what is known when it comes, and a
// count that it has asked for arrives for a later one.

/** The least time between two reading turns, and how old counts get before one confirms them. */
const READ_EVERY_MS = 30 * 60_000;
/** How long a reading turn that the turn budget had no room for isn't tried again. */
const HELD_MS = 60_000;
/** How long after a turn's end every count has it. The contract's had it when asked 0.25 to 0.45 s after the end (docs/hypotheses.md §78 F239). */
const COUNTED_AFTER_MS = 1_000;
const DAY_MS = 24 * 3_600_000;

/** The last count of each key, and when the turn or the ask that brought it was sent. One process serves one account. */
const counts = new Map<string, { left: number; at: number }>();
/** The turns answered this UTC day: on which budget, and from when on every count has each. */
let turns: Array<{ budget: MeteredBudget; counted: number }> = [];
/** A reading turn has been asked for and hasn't ended. */
let reading = false;
/** When the last reading turn was sent, when the last one that brought a map and the last one that ended without one were, and when the turn budget last had no room for one. */
let lastSent = 0;
let lastMap = 0;
let lastMapless = 0;
let lastHeld = 0;

const sameUtcDay = (a: number, b: number) => Math.floor(a / DAY_MS) === Math.floor(b / DAY_MS);
const budgetsOf = (app: string) => (Object.keys(METERED_BUDGETS) as MeteredBudget[]).filter((b) => METERED_BUDGETS[b].app === app);

/**
 * What is left under one of a budget's keys: its last count of `now`'s UTC day, less
 * the proxy's own turns that this count may not have. With `by`, less only those
 * that every count sent for at `by` has. Null without such a count.
 */
function leftOf(budget: MeteredBudget, key: string, now: number, by = Infinity): number | null {
  const count = counts.get(key);
  if (!count || !sameUtcDay(count.at, now)) return null;
  return Math.max(0, count.left - turns.filter((t) => t.budget === budget && t.counted > count.at && t.counted <= by).length);
}

/**
 * Keep a count that a turn or an ask sent at `at` brought. At which moment after
 * that M365 took it isn't known, so of the proxy's own turns that ended about then
 * or later it can have some and not others. When they explain how it differs from
 * what the proxy had, what the proxy had stays. When it is lower than that, turns
 * were sent elsewhere too, and it is taken to have all of the proxy's own: a count
 * that is too high costs a turn that the server refuses, one that is too low has the
 * proxy refuse a turn that the server would answer. Returns the count that was kept.
 */
function keep(budget: MeteredBudget, key: string, left: number, at: number): number {
  const had = leftOf(budget, key, at, at);
  const later = turns.filter((t) => t.budget === budget && t.counted > at).length;
  const kept = had === null || left > had ? left : left >= had - later ? had : left + later;
  counts.set(key, { left: kept, at });
  return kept;
}

/** Whether a count of one of these keys is known that was sent for after `at`. */
const knownSince = (at: number, ...keys: string[]) => keys.some((key) => (counts.get(key)?.at ?? 0) > at);

/**
 * Take the counts of the apps' allowances from the metering map of a turn sent at
 * `sent`. One that was remembered as used up, and has turns left in the map, is
 * forgotten.
 */
export function noteMetering(map: Record<string, number> | null, sent = Date.now()): void {
  for (const budget of Object.keys(METERED_BUDGETS) as MeteredBudget[]) {
    const { app, daily, weekly } = METERED_BUDGETS[budget];
    const left = app ? meteredAllowance(map, budget) : null;
    if (!left) continue;
    for (const [key, n] of [[daily, left.daily], [weekly, left.weekly]] as const) {
      if (n !== undefined && !knownSince(sent, key)) keep(budget, key, n, sent);
    }
    if (left.daily && left.weekly) forgetPriorityAccessExhaustion(budget);
  }
}

/**
 * Take a count that came without a map: what is left of one of a budget's two
 * periods, the one with fewer turns left, for an ask sent at `asked`. An app's
 * model contract has it (office-agent.ts). Each answered turn takes one from both
 * of a budget's counts, so the other count, where a map has brought one, moves by
 * as much as this one differs from what the proxy had for it, and is never below
 * it. A count older than the one already known is ignored.
 */
export function noteAllowanceCount(budget: MeteredBudget, period: "daily" | "weekly", left: number, asked = Date.now()): void {
  const { daily, weekly, label } = METERED_BUDGETS[budget];
  const [key, other] = period === "daily" ? [daily, weekly] : [weekly, daily];
  if (knownSince(asked, key, other)) return;
  const had = leftOf(budget, key, asked, asked);
  const otherHad = leftOf(budget, other, asked, asked);
  const kept = keep(budget, key, left, asked);
  if (otherHad !== null) counts.set(other, { left: Math.max(kept, otherHad + (had === null ? 0 : kept - had)), at: asked });
  if (had !== null && had !== kept) log.info(`${label}: ${left} turns left for the ${period === "daily" ? "day" : "week"} by the model contract, where the proxy had ${had}`);
  if (left > 0) forgetPriorityAccessExhaustion(budget);
}

/**
 * Count one answered turn of an app's model on its budget, unless the budget is
 * one whose count the proxy's turns weren't seen to lower (`ownTurns: false`): 15
 * answered turns on each of PowerPoint's two budgets left the contract's counts
 * at 0 used (docs/hypotheses.md §85 F265).
 */
export function noteMeteredTurn(budget: MeteredBudget, ended = Date.now()): void {
  if (METERED_BUDGETS[budget].ownTurns === false) return;
  turns = turns.filter((t) => sameUtcDay(t.counted, ended));
  turns.push({ budget, counted: ended + COUNTED_AFTER_MS });
}

/**
 * What is left of an app's allowances, by the names that METERED_BUDGETS gives
 * their counts, as far as is known now: the last count of each, less the turns
 * answered since (on a budget with `ownTurns: false`, the last count as it is).
 * Null when nothing sent on this UTC day has brought one: the daily allowances
 * start again at 00:00 UTC.
 */
export function allowancesLeft(app: string, now = Date.now()): Record<string, number> | null {
  const left: Record<string, number> = {};
  for (const budget of budgetsOf(app)) {
    for (const key of [METERED_BUDGETS[budget].daily, METERED_BUDGETS[budget].weekly]) {
      const n = leftOf(budget, key, now);
      if (n !== null) left[key] = n;
    }
  }
  return Object.keys(left).length ? left : null;
}

/** Whether a reading turn is to go now for the counts of a budget that the app's model contract has no count of (see the header). */
function readDue(budget: MeteredBudget, now: number): boolean {
  if (now - lastSent < READ_EVERY_MS || now - lastHeld < HELD_MS || sameUtcDay(lastMapless, now)) return false;
  const { daily, weekly, inMap } = METERED_BUDGETS[budget];
  if (inMap === false) return false; // no map has its keys: a turn would read nothing of it
  const at = Math.min(counts.get(daily)?.at ?? 0, counts.get(weekly)?.at ?? 0);
  // No map of this UTC day had the budget's two keys. One that a reading turn brought has every key the
  // account's map has: a budget without counts after it has none to read.
  if (!sameUtcDay(at, now)) return !sameUtcDay(lastMap, now);
  if (now - at < READ_EVERY_MS) return false;
  if (!counts.get(daily)?.left && !counts.get(weekly)?.left) return false; // two at 0 refuse nothing, and no turn changes them
  return turns.some((t) => t.budget === budget && t.counted > at)
    || exhaustionOfAllowance(budget, { daily: leftOf(budget, daily, now) ?? undefined, weekly: leftOf(budget, weekly, now) ?? undefined }, new Date(now)) !== null;
}

/**
 * Have a budget's counts read with a turn, for a budget that the app's model
 * contract has no count of, when nothing else gives them (see the header):
 * `read` sends the turn and resolves with its map, which noteMetering has had
 * by then, or with null when the turn brought none. Returns at once.
 */
export function refreshAllowances(budget: MeteredBudget, read: () => Promise<Record<string, number> | null>, now = Date.now(), spare: () => boolean = spareTurn): void {
  if (reading || !readDue(budget, now)) return;
  reading = true;
  // On a later tick: the request that asks goes on first.
  setImmediate(() => {
    void (async () => {
      if (!spare()) {
        lastHeld = now;
        log.info("The allowances aren't read now: the account's turn budget is low, or it is throttled");
        return;
      }
      lastSent = now;
      if (await read()) lastMap = now;
      else {
        lastMapless = now;
        log.info("The turn sent for the allowances brought no metering map: none is sent again this UTC day");
      }
    })()
      .catch((err: Error) => log.info(`The allowances weren't read: ${err?.message ?? err}`))
      .finally(() => { reading = false; });
  });
}

/** Forget every count (tests). */
export function resetMetering(): void {
  counts.clear();
  turns = [];
  reading = false;
  lastSent = 0;
  lastMap = 0;
  lastMapless = 0;
  lastHeld = 0;
}
