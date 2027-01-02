// Priority-access exhaustion (the Opus 5.5 and Sonnet 5.5 daily / weekly caps).
//
// Opus 5.5 and Sonnet 5.5 are metered separately from everything else on this
// API. When a budget runs out M365 does NOT throttle, disengage, or return
// empty — it answers the turn with a plain-text refusal on an ordinary bot
// message, verbatim (Opus):
//
//   "You've used your available priority access to the Opus model for today.
//    You can choose another available model or wait until tomorrow to use the
//    Opus model again."
//
//   "You've used your available priority access to the Opus model for the week.
//    You can choose another available model or wait until Monday to use the
//    Opus model again."
//
// That shape is the hazard: it arrives as a successful turn with content, so
// every existing guard (empty-retry, Disengaged fail-fast, throttle) waves it
// through and the client gets a refusal dressed as an answer — the same class
// of failure as the image-quota text in §14 H14.4. Detect it and surface a 429
// instead, with the reset time so a client can back off rather than retry into
// a wall.
//
// Resets happen at midnight UTC: the daily budget at the next UTC midnight, the
// weekly one at the next UTC Monday ("wait until Monday").

/** Which budget ran out. */
export type PriorityAccessWindow = "day" | "week";

export interface PriorityAccessExhaustion {
  window: PriorityAccessWindow;
  /** "account": the account's daily turn limit (`TotalTurnDailyQuotaExhausted`),
   *  which refuses every chat model alike; absent: one model's budget. */
  scope?: "account";
  /** Model named in the refusal, when M365 names one (e.g. "Opus"). */
  model?: string;
  /** When the budget refills (midnight UTC / Monday midnight UTC). */
  resetsAt: Date;
  /** The upstream text, verbatim. */
  message: string;
}

// Anchored on "priority access" + a budget window. Deliberately not matching a
// bare "wait until tomorrow": this must not fire on a model *discussing* usage
// limits, only on M365's own refusal.
const PRIORITY_ACCESS_RE =
  /(?:you.?ve|you have)\s+used\s+(?:up\s+)?(?:all\s+of\s+)?your\s+(?:available\s+)?priority\s+access(?:\s+to\s+the\s+(?<model>[\w.\- ]{1,32}?)\s+model)?\s+for\s+(?:the\s+)?(?<window>today|day|week|this\s+week)\b/i;

/** Next midnight UTC strictly after `from`. */
function nextUtcMidnight(from: Date): Date {
  return new Date(Date.UTC(from.getUTCFullYear(), from.getUTCMonth(), from.getUTCDate() + 1));
}

/** Next Monday 00:00 UTC strictly after `from`. */
function nextUtcMonday(from: Date): Date {
  const daysUntilMonday = ((8 - from.getUTCDay()) % 7) || 7; // Sun=0 → 1, Mon=1 → 7
  return new Date(
    Date.UTC(from.getUTCFullYear(), from.getUTCMonth(), from.getUTCDate() + daysUntilMonday),
  );
}

/**
 * Detect M365's priority-access refusal in a bot reply.
 * Returns null for ordinary content — including prose that merely mentions
 * rate limits — so this is safe to run on every turn.
 */
export function parsePriorityAccessExhaustion(
  text: string | null | undefined,
  now: Date = new Date(),
): PriorityAccessExhaustion | null {
  if (!text) return null;
  const m = text.match(PRIORITY_ACCESS_RE);
  if (!m) return null;
  const raw = (m.groups?.window ?? "").toLowerCase();
  const window: PriorityAccessWindow = raw.includes("week") ? "week" : "day";
  return {
    window,
    model: m.groups?.model?.trim() || undefined,
    resetsAt: window === "week" ? nextUtcMonday(now) : nextUtcMidnight(now),
    message: text.trim(),
  };
}

// The openers the refusal can begin with, normalised. Used to hold back the
// HEAD of a live stream just long enough to tell a refusal from an answer:
// on the streaming path deltas are forwarded as they arrive, so without this
// the refusal text reaches the client before the 429 does — the exact confusion
// the 429 exists to prevent, delivered anyway.
const GATE_PHRASES = [
  "you've used your daily chat limit",
  "you have used your daily chat limit",
  "you've used your available priority access",
  "you've used up all of your priority access",
  "you have used your available priority access",
  "you have used up all of your priority access",
];
const GATE_MAX = Math.max(...GATE_PHRASES.map((p) => p.length));

/**
 * Is `text` still a viable prefix of (or already matching) a priority-access
 * refusal? True means "keep buffering, we can't tell yet"; false means "this is
 * ordinary content, stream it". Releases within ~45 chars in the worst case, so
 * the latency cost on a normal turn is one short delta.
 */
export function couldBePriorityAccessPrefix(text: string): boolean {
  const t = text
    .replace(/[\u2018\u2019]/g, "'") // M365 uses curly apostrophes in these strings
    .trimStart()
    .toLowerCase()
    .slice(0, GATE_MAX);
  if (!t) return true; // nothing decisive yet
  return GATE_PHRASES.some((p) => p.startsWith(t) || t.startsWith(p));
}

/** Seconds until the budget refills, for a `Retry-After` header. */
export function secondsUntilReset(
  exhaustion: PriorityAccessExhaustion,
  now: Date = new Date(),
): number {
  return Math.max(1, Math.ceil((exhaustion.resetsAt.getTime() - now.getTime()) / 1000));
}

// --- What the wire says (docs/hypotheses.md §24 F55) -------------------------
//
// Besides the refusal text, M365 states the exhaustion and the allowances
// outright. The refusal turn's final item carries `result: {value:
// "OutOfCredits", message: <the refusal text>, creditScenario: "TotalTurn"}`,
// and every turn on the paid scenario carries `throttling.metering`, a map of
// `{<budget>: {remainingAllowance: n}}`. Each turn of a metered model takes one
// from its daily and its weekly allowance, whatever its size. Included-scenario
// turns carried no `metering` in October (Opus 4.8 and Sonnet 4.6 aren't
// metered); in November a premium account's carry GPT-6.2 Sol's keys (below).

/** A separately metered model's priority-access budget. The `word-` ones are the
 *  allowances of Word's Copilot agent (word-agent.ts), the `excel-` ones those
 *  of Excel's Copilot agent (excel-agent.ts), and the `powerpoint-` ones those
 *  of PowerPoint's Copilot agent (powerpoint-agent.ts). A budget's name and its
 *  `usageKey` have the app's whole name: a user doesn't type them. The backend's
 *  name, which a user types in a model ID, is the short `ppt` (`app`). */
export type MeteredBudget =
  | "opus" | "sonnet-5.5" | "gpt-6.1-sol" | "gpt-6.2-sol" | "gpt-6.3-astra"
  | "word-opus-5.5" | "word-opus" | "word-sonnet-5.5" | "word-gpt-6.1-sol" | "word-gpt-6.2-sol"
  | "word-gpt-6.2-astra" | "word-gpt-6.3-astra" | "word-gpt-6.3-supernova"
  | "excel-opus-5.5" | "excel-opus" | "excel-sonnet-5.5" | "excel-gpt-6.1-sol" | "excel-gpt-6.2-sol"
  | "powerpoint-opus-5.5" | "powerpoint-sonnet-5.5";

/** Where a budget sits in `throttling.metering`, and what to call it. */
export interface MeteredBudgetKeys {
  label: string;
  /** The middle of its fields in a response's `usage`, where it has any: `x_m365_<usageKey>_daily_remaining`. */
  usageKey: string;
  daily: string;
  weekly: string;
  /** The Office app whose agent counts turns on it, by its backend; absent for a budget of the `chat` backend's. */
  app?: string;
  /** False for a budget whose keys no account's `throttling.metering` has been seen to have: no turn is ever sent to read them (metering.ts). */
  inMap?: false;
  /** False for a budget whose count the proxy's own answered turns weren't seen to lower: its count is what the model contract last named (metering.ts). */
  ownTurns?: false;
}

/**
 * Where each budget sits in `throttling.metering`, and what to call it.
 * - Opus 5.5: `ClaudeOpusQuery75` is the weekly allowance (75, from the Monday
 *   reset) and `ClaudeOpusQueryDaily` the daily one (40) (§24 F55).
 * - Sonnet 5.5: `ClaudeSonnet55QueryDaily` (80) and `ClaudeSonnet55QueryWeekly`
 *   (150), read 79/149 after the first turn (§26). Sonnet 5 lowers neither.
 * - GPT-6.1 Sol: `GPT61SolQueryDaily` (40) and `GPT61SolQueryWeekly` (75). On
 *   a premium account paid-scenario turns lowered them and included-scenario
 *   turns didn't (§27 F67, Oct 6); on 2026-11-28 a StreamHub `officeweb` turn
 *   lowered both by 1 too, and an included-scenario turn still didn't (§66 F188).
 * - GPT-6.2 Sol: `GPT62SolQueryDaily` (40) and `GPT62SolQueryWeekly` (75), in
 *   the paid scenario's map since at least Nov 18 (§45 F121), and in a premium account's
 *   included-scenario maps too (§61 F167). On a premium account on 2026-11-28 a
 *   `Gpt_62_Sol_Reasoning` turn lowered both by 1 on each route tried, the
 *   included scenario's too (§66 F186; re-confirmed 2026-12-15 at n=12 across
 *   both scenarios, §72 F209, and `gpt-6.2-sol` now routes on the paid scenario
 *   for its `2026-06` model).
 * - GPT-6.3 Astra: `GPT63AstraQueryDaily` and `GPT63AstraQueryWeekly`, both 0
 *   in a non-premium account's map on 2026-12-14, where the model is refused
 *   (`PremiumModelUnavailableForLicense`). A premium account's maps had neither
 *   key that day, and its turns on each route lowered no key (§70 F196).
 * - Word's agent (`…Word`, §78 F229): counters apart from those of Chathub's models.
 *   Daily and weekly on a premium account: Opus 5.5 40 and 75, Sonnet 5.5 80 and
 *   150, GPT-6.2 Sol 40 and 75, and 40 and 75 that the agent's IDs `Opus5` and
 *   `Opus45` to `Opus48` share, whose keys name no version. GPT-6.1 Sol's are 40
 *   and 75 too, and the picker's GPT-6.1 Sol entry doesn't lower them: only the
 *   agent's ID `gpt61sol` did. GPT-6.2 Astra's, GPT-6.3 Astra's and GPT-6.3
 *   Supernova's come only in some accounts' maps: at 0 in a non-premium account's
 *   (2026-12-22, whose `ClaudeOpusQuery…Word` were 0 too) and in that of an account
 *   billed in Copilot credits (§73 F214). A premium account's had GPT-6.2 Astra's
 *   on 2026-11-18 (§45 F121, without their counts). The agent's own turns
 *   don't report these, but for some once 90% is used. Word's model contract has
 *   the count of one of the two periods for the first five, and the proxy takes
 *   their counts from it (metering.ts); WORD_MODELS says which model counts on
 *   which.
 * - Excel's agent (`…Excel`, §82 F250): counters apart from Word's counters and from
 *   those of Chathub's models, and no account's map has been seen to have them
 *   (`inMap: false`): the model contract has the count of one of an allowance's two
 *   periods, and nothing has the other. On a premium account, for the day: Opus 5.5 40,
 *   Sonnet 5.5 80, GPT-6.2 Sol 40, GPT-6.1 Sol 40, and 40 that the agent's IDs `Opus5`
 *   and `Opus45` to `Opus48` share. Excel's session names the first four allowances'
 *   units in its flights (`…AugLoop.DailyMeteringUnit.<model ID>`,
 *   `…WeeklyMeteringUnit.<model ID>`), and the names here are those. None of its flights
 *   names the unit of the fifth: its two names here are formed as the names of Word's keys
 *   are (`ClaudeOpusQuery…Word`), and the proxy made them.
 * - PowerPoint's agent (§85): a premium account's model contract names a count of the
 *   day for Sonnet 5.5 (80) and for Opus 5.5 (40), and no account's map has been seen to
 *   have a key for them (`inMap: false`). None of its session's flights names their units:
 *   the names here are formed as the names of Word's keys are, and the proxy made them.
 * Other accounts haven't been read (H66a), so `meteredBudgetOf` maps no model
 * to the GPT-6.x Sol budgets, and none to GPT-6.3 Astra's, whose turns lowered
 * nothing where they were served: these three are here for `usage` and
 * `scripts/metering.mjs`.
 */
export const METERED_BUDGETS: Readonly<Record<MeteredBudget, MeteredBudgetKeys>> = {
  opus: { label: "Opus", usageKey: "opus", daily: "ClaudeOpusQueryDaily", weekly: "ClaudeOpusQuery75" },
  "sonnet-5.5": { label: "Sonnet 5.5", usageKey: "sonnet55", daily: "ClaudeSonnet55QueryDaily", weekly: "ClaudeSonnet55QueryWeekly" },
  "gpt-6.1-sol": { label: "GPT-6.1 Sol", usageKey: "gpt61sol", daily: "GPT61SolQueryDaily", weekly: "GPT61SolQueryWeekly" },
  "gpt-6.2-sol":{ label: "GPT-6.2 Sol", usageKey: "gpt62sol", daily: "GPT62SolQueryDaily", weekly: "GPT62SolQueryWeekly" },
  "gpt-6.3-astra": { label: "GPT-6.3 Astra", usageKey: "gpt63astra", daily: "GPT63AstraQueryDaily", weekly: "GPT63AstraQueryWeekly" },
  "word-opus-5.5": { label: "Word Opus 5.5", usageKey: "word_opus55", daily: "ClaudeOpus55QueryDailyWord", weekly: "ClaudeOpus55QueryWeeklyWord", app: "word" },
  "word-opus": { label: "Word Opus 5, 4.8", usageKey: "word_opus", daily: "ClaudeOpusQueryDailyWord", weekly: "ClaudeOpusQueryWeeklyWord", app: "word" },
  "word-sonnet-5.5": { label: "Word Sonnet 5.5", usageKey: "word_sonnet55", daily: "ClaudeSonnet55DailyWord", weekly: "ClaudeSonnet55WeeklyWord", app: "word" },
  "word-gpt-6.1-sol": { label: "Word GPT-6.1 Sol", usageKey: "word_gpt61sol", daily: "GPT61SolQueryDailyWord", weekly: "GPT61SolQueryWeeklyWord", app: "word" },
  "word-gpt-6.2-sol": { label: "Word GPT-6.2 Sol", usageKey: "word_gpt62sol", daily: "GPT62SolQueryDailyWord", weekly: "GPT62SolQueryWeeklyWord", app: "word" },
  "word-gpt-6.2-astra": { label: "Word GPT-6.2 Astra", usageKey: "word_gpt62astra", daily: "GPT62AstraQueryDailyWord", weekly: "GPT62AstraQueryWeeklyWord", app: "word" },
  "word-gpt-6.3-astra": { label: "Word GPT-6.3 Astra", usageKey: "word_gpt63astra", daily: "GPT63AstraQueryDailyWord", weekly: "GPT63AstraQueryWeeklyWord", app: "word" },
  "word-gpt-6.3-supernova": { label: "Word GPT-6.3 Supernova", usageKey: "word_gpt63supernova", daily: "GPT63SupernovaQueryDailyWord", weekly: "GPT63SupernovaQueryWeeklyWord", app: "word" },
  "excel-opus-5.5": { label: "Excel Opus 5.5", usageKey: "excel_opus55", daily: "ClaudeOpus55QueryDailyExcel", weekly: "ClaudeOpus55QueryWeeklyExcel", app: "excel", inMap: false },
  "excel-opus": { label: "Excel Opus 5", usageKey: "excel_opus", daily: "ClaudeOpusQueryDailyExcel", weekly: "ClaudeOpusQueryWeeklyExcel", app: "excel", inMap: false },
  "excel-sonnet-5.5": { label: "Excel Sonnet 5.5", usageKey: "excel_sonnet55", daily: "ClaudeSonnet55DailyExcel", weekly: "ClaudeSonnet55WeeklyExcel", app: "excel", inMap: false },
  "excel-gpt-6.1-sol": { label: "Excel GPT-6.1 Sol", usageKey: "excel_gpt61sol", daily: "GPT61SolQueryDailyExcel", weekly: "GPT61SolQueryWeeklyExcel", app: "excel", inMap: false },
  "excel-gpt-6.2-sol": { label: "Excel GPT-6.2 Sol", usageKey: "excel_gpt62sol", daily: "GPT62SolQueryDailyExcel", weekly: "GPT62SolQueryWeeklyExcel", app: "excel", inMap: false },
  "powerpoint-opus-5.5": { label: "PowerPoint Opus 5.5", usageKey: "powerpoint_opus55", daily: "ClaudeOpus55QueryDailyPowerPoint", weekly: "ClaudeOpus55QueryWeeklyPowerPoint", app: "ppt", inMap: false, ownTurns: false },
  "powerpoint-sonnet-5.5": { label: "PowerPoint Sonnet 5.5", usageKey: "powerpoint_sonnet55", daily: "ClaudeSonnet55DailyPowerPoint", weekly: "ClaudeSonnet55WeeklyPowerPoint", app: "ppt", inMap: false, ownTurns: false },
};

/** `throttling.metering` as `{budget: remainingAllowance}`; null when absent or empty. */
export function parseMetering(raw: unknown): Record<string, number> | null {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const out: Record<string, number> = {};
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    const n = (v as { remainingAllowance?: unknown } | null)?.remainingAllowance;
    if (typeof n === "number" && Number.isFinite(n)) out[k] = n;
  }
  return Object.keys(out).length ? out : null;
}

/** One budget's allowances in a metering map, when it has them. */
export function meteredAllowance(
  metering: Record<string, number> | null | undefined,
  budget: MeteredBudget,
): { daily?: number; weekly?: number } | null {
  if (!metering) return null;
  const daily = metering[METERED_BUDGETS[budget].daily];
  const weekly = metering[METERED_BUDGETS[budget].weekly];
  if (daily === undefined && weekly === undefined) return null;
  return { ...(daily !== undefined ? { daily } : {}), ...(weekly !== undefined ? { weekly } : {}) };
}

/**
 * What a budget's two counts say of it: used up for the week, or for the day,
 * when that count is 0 and the other isn't. Both at 0 say nothing: Word's agent
 * answered a non-premium account's turns on Opus 5 with both of its keys at 0
 * (docs/hypotheses.md §78 F241), and M365 served a model billed in Copilot
 * credits so (§73 F214). Null then, and when turns are left.
 *
 * Of an Office app's budget one count can be all that is known: the model
 * contract's count, of the period with fewer turns left, less the proxy's turns
 * since, or as it is for a budget with `ownTurns: false` (metering.ts): every map
 * seen had both of a budget's keys or neither. That one count at 0 says that its
 * period is used up.
 */
export function exhaustionOfAllowance(
  budget: MeteredBudget,
  left: { daily?: number; weekly?: number } | null,
  now: Date = new Date(),
): PriorityAccessExhaustion | null {
  if (!left) return null;
  const { daily, weekly, app, label, ownTurns } = METERED_BUDGETS[budget];
  const turnsLeft = (other: number | undefined) => (other === undefined ? app !== undefined : other > 0);
  const day = left.daily === 0 && turnsLeft(left.weekly);
  const week = left.weekly === 0 && turnsLeft(left.daily);
  if (!day && !week) return null;
  const counts = day ? [daily, weekly, left.weekly] as const : [weekly, daily, left.daily] as const;
  const message = counts[2] === undefined
    ? `no turn is left for the ${day ? "day" : "week"} (the model contract's count of ${label}${ownTurns === false ? "" : ", less the proxy's turns since,"} is 0)`
    : `no turn is left for the ${day ? "day" : "week"} (${counts[0]} is 0, ${counts[1]} ${counts[2]})`;
  return day ? { window: "day", resetsAt: nextUtcMidnight(now), message } : { window: "week", resetsAt: nextUtcMonday(now), message };
}

/**
 * The exhaustion a turn reports, from its final `result` and/or its text.
 * `OutOfCredits` is authoritative even if the refusal is ever reworded; the
 * text alone still counts (older builds, and the result is missing on some
 * paths). Null for an ordinary turn.
 */
export function priorityAccessExhaustionOf(
  result: { value: string; message?: string; errorCode?: string; creditScenario?: string } | null | undefined,
  text: string | null | undefined,
  now: Date = new Date(),
): PriorityAccessExhaustion | null {
  const daily = dailyTurnLimitOf(result, text, now);
  if (daily) return daily;
  const fromText = parsePriorityAccessExhaustion(result?.message, now) ?? parsePriorityAccessExhaustion(text, now);
  if (fromText) return fromText;
  if (result?.value !== "OutOfCredits") return null;
  const message = (result.message ?? text ?? "").trim() || "OutOfCredits";
  const window: PriorityAccessWindow = /\bweek|monday/i.test(message) ? "week" : "day";
  return { window, resetsAt: window === "week" ? nextUtcMonday(now) : nextUtcMidnight(now), message };
}

// --- The account's daily turn limit (docs/m365-copilot-api.md §7) ----------
//
// A non-premium account has a daily allowance of turns on the `chat` backend
// (`TotalTurnUsageDaily` in `throttling.metering`), reset at 00:00 UTC. Its size
// differs between accounts: 50 on the Basic account the usage-limit study ran
// on, 999 on a non-premium account in another tenant (docs/hypotheses.md §61
// F167). The account with 999 had 50 a day by 2026-11-29 and 30 by 2026-12-27
// (§86 F272). A premium account reports none. Past it M365 refuses each turn from
// `BotConnection` with `result: {value: "OutOfCredits", errorCode:
// "TotalTurnDailyQuotaExhausted", creditScenario: "TotalTurn"}` and the text
// "You've used your daily chat limit. Please try again tomorrow." On the
// study's account it refused every chat model alike, so it is remembered for
// the whole account, and no fallback model helps. Image generation still
// worked past it.

/** Key the account-wide daily turn limit is remembered under. */
export const DAILY_TURN_LIMIT_KEY = "account:total-turn-daily";

const DAILY_LIMIT_RE = /(?:you.?ve|you have)\s+used\s+your\s+daily\s+chat\s+limit/i;

function dailyTurnLimitOf(
  result: { value: string; message?: string; errorCode?: string } | null | undefined,
  text: string | null | undefined,
  now: Date,
): PriorityAccessExhaustion | null {
  const byCode = result?.value === "OutOfCredits" && result.errorCode === "TotalTurnDailyQuotaExhausted";
  // The refusal has always come with its errorCode, on Chathub and StreamHub. The
  // text alone counts only when the turn didn't succeed: an answer that quotes the
  // refusal (a tool call that edits this file, say) would otherwise 429 every
  // chat model until 00:00 UTC, which is most of a day on a 999-turn account.
  const byText = result?.value !== "Success" && !result?.errorCode && DAILY_LIMIT_RE.test(result?.message ?? text ?? "");
  if (!byCode && !byText) return null;
  const message = (result?.message ?? text ?? "").trim() || "TotalTurnDailyQuotaExhausted";
  return { window: "day", scope: "account", resetsAt: nextUtcMidnight(now), message };
}

// --- Remembering it ----------------------------------------------------------
//
// Once a metered turn has been refused, every further turn on that budget until
// the reset is refused too. Each of those refusals still starts an M365 turn,
// often in a fresh conversation — the thread budget the account throttles on
// (F13) — so the proxy answers them itself until the reset. One process serves
// one account, so this is per-account knowledge. Kept per budget: an Opus wall
// says nothing about Sonnet 5.5's. A model not known to be metered that gets an
// `OutOfCredits` anyway is remembered under its model ID.
const exhaustions = new Map<string, PriorityAccessExhaustion>();

/** Record that the budget under `key` (a MeteredBudget, or a model ID) ran out. */
export function notePriorityAccessExhausted(key: string, e: PriorityAccessExhaustion, now: Date = new Date()): void {
  const known = exhaustions.get(key);
  if (!known || e.resetsAt > known.resetsAt || known.resetsAt <= now) exhaustions.set(key, e);
}

/** The recorded exhaustion under `key`, while it lasts; null once its reset has passed. */
export function activePriorityAccessExhaustion(key: string, now: Date = new Date()): PriorityAccessExhaustion | null {
  const known = exhaustions.get(key);
  if (known && known.resetsAt <= now) exhaustions.delete(key);
  return exhaustions.get(key) ?? null;
}

/** Forget what was recorded under `key`: a later count shows turns left. */
export function forgetPriorityAccessExhaustion(key: string): void {
  exhaustions.delete(key);
}

/** Forget it. For tests. */
export function resetPriorityAccessState(): void {
  exhaustions.clear();
}
