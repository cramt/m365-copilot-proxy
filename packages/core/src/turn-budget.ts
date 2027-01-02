import { closeSync, openSync, readdirSync, readSync, statSync } from "node:fs";
import { homedir } from "node:os";
import { basename, join, resolve } from "node:path";
import { envFlag } from "./env-flags.js";
import { createLogger, fileLoggingEnabled, LOG_PATH } from "./log.js";

const log = createLogger("turn-budget");

// Throttle avoidance, OFF unless M365_AVOID_THROTTLING=1: wait before an
// upstream turn until the account can afford it, so neither a bench sweep nor a
// long pi session trips M365's `PerUserThrottled` (hypotheses §24 F58, §37).
//
// The model (F58): the account holds a bucket of ~100 turns that refills at
// ~1.6 turns a minute; every upstream turn takes one (fresh conversation or
// not, Disengaged included) and the throttle starts when it runs dry. Fitted on
// four premium-account onsets, then predicted three more on both kinds of account
// to within a few turns without refitting — always a little optimistic (the
// throttle came with 6 turns still "left" at worst), hence the reserve.
//
// The turns of Word's agent (office-agent.ts) take from the same bucket,
// one each, and the throttle refuses the turns of both, whichever emptied it. On
// Dec 23 2026 the first `error_user_throttled` of a non-premium account came 15
// turns after the bucket was empty by the parameters above, after 305 turns on
// Word's agent and 37 on Chathub, and on Dec 22, when Chathub turns had emptied a
// premium account's, Word's agent refused its turns too (hypotheses §78
// F238). The turns of Excel's agent and of PowerPoint's agent are counted here in
// the same way; a throttle on them has not been seen (§82, §85). The agent
// runtime's turns (Cowork, Code) don't count here, and neither do the asks of an
// app's model contract (§78 F239).
//
// The proxy writes one `[session] Chat turn` or `[office-agent] <app> turn` line
// per upstream turn, and a line per throttled one, to its debug log when
// M365_DEBUG=1. The replay reads every recently modified debug log under
// ~/.config/opencode-m365 (archives included), plus M365_LOG_FILE, so every
// process on the account that logs agrees on the bucket: the bench, its proxies,
// a pi session's proxy. A proxy that doesn't log counts its own turns in memory.
// A line that is in two files counts once. The turns of several conversations can
// begin in the same millisecond, and their lines can then begin with the same time
// and the same words: each of those lines of one file counts (hypotheses §86 F271).
// The replay starts full only where the bucket was provably full: after a quiet
// stretch of capacity/refill minutes (~1 h). It reads back 6 h, then 24 h, then
// 72 h until it finds one, and starts EMPTY if it doesn't. (Starting full 6 h
// back is wrong for anything busy for longer than that: once its opening burst
// left the window the replay handed those ~70 turns back, the bench stopped
// waiting, and the premium account throttled 6 h 11 min into a sweep run with
// M365_AVOID_THROTTLING —
// hypotheses §30.) Turns it can't see don't count: a proxy run without
// M365_DEBUG on another process, the web client, another host on the same
// account. The reserve absorbs some of that.
//
// After a throttled turn it also waits for HOLD minutes: M365 refuses every turn
// until the throttle ends, and a refilled bucket doesn't end it — on 2026-10-05 a
// premium account was still throttled 60 min after its only throttled turn, with
// nothing sent in between and ~96 turns back in the bucket, while non-premium
// accounts were served again 57 and 60 min after their last (F58). An end 60-75
// min after the FIRST throttled turn fits every case timed so far, with or without
// turns sent meanwhile (#237), hence 75. The hold counts from the LAST throttled
// turn, so it can end later than the throttle, but not earlier.
//
// Two users: the bench waits before each task for the turns a whole task may
// take (scripts/bench/turn-budget.mjs), and the proxy waits before each
// upstream turn for one (awaitTurnBudget). Both keep the same reserve, so a
// task the bench let start never waits inside the proxy.
//
// Env: M365_AVOID_THROTTLING=1 (turn the waiting on), M365_BUDGET_CAPACITY (100
//   turns), M365_BUDGET_REFILL (1.6 turns/min), M365_BUDGET_RESERVE (20 turns kept
//   back), M365_BUDGET_HOLD_MIN (75), M365_BUDGET_MAX_WAIT_MIN (15: the longest
//   the proxy holds a streamed request; longer waits get a 429),
//   M365_BUDGET_LOGS (more log files or dirs, `:`-separated; phase-sweep adds its
//   archive), M365_LOG_FILE (as the logger reads it: relative to
//   ~/.config/opencode-m365).

export interface BudgetConfig {
  capacity: number;
  refillPerMin: number;
  reserve: number;
  holdMin: number;
  /** How far back the logs are read first; budgetStatus reads 4x further, up to maxWindowMin, until the window holds a quiet stretch. */
  windowMin: number;
  maxWindowMin?: number;
  /** The longest the proxy holds a streamed request waiting (awaitTurnBudget). */
  maxWaitMin: number;
  enabled: boolean;
  dirs: string[];
}

export interface BudgetEvent {
  t: number;
  kind: "turn" | "throttled";
  /** With `nth`, identifies the event across files: the same log line seen in two files counts once. */
  line: string;
  /**
   * Which one this is of the lines with this `line` that follow each other among a file's lines of
   * one time, when it isn't the first: 1 for the second, and so on (parseEvents). `line` is the start
   * of the turn's log line, its time and its first words, so two turns that begin in the same
   * millisecond can have the same one: two turns of the `chat` backend do, and so do two turns of one
   * Office app's agent with the same number. Each of them is a turn (§86 F271). Two such turns that
   * two proxies, each with a log file, begin in the same millisecond still count as one turn: the
   * two files then have the same `line` with the same number, as they do for one line that is in
   * both.
   */
  nth?: number;
}

/**
 * What the numbering of a file's lines (`nth`) needs of the part of the file that was read before:
 * the time at the start of the last line that had one, as the log writes it; how many of the lines
 * of that time began with each event's `line`, a line that was written twice counted once; and the
 * file's last line, whole.
 */
export interface LinesRead {
  stamp: string;
  counts: Map<string, number>;
  last: string;
}

export interface BudgetState {
  level: number;
  turns: number;
  lastThrottle: number | null;
  settled: boolean;
  since: number;
}

export interface BudgetDecision {
  ok: boolean;
  waitMs: number;
  want: number;
  reason: "refill" | "throttle hold";
}

const num = (v: string | undefined, d: number) => (v !== undefined && v !== "" && Number.isFinite(Number(v)) ? Number(v) : d);

const CONFIG_DIR = join(homedir(), ".config", "opencode-m365");
/** The furthest back the replay reads (72 h). */
const MAX_WINDOW_MIN = 4320;

export function budgetConfig(env: Record<string, string | undefined> = process.env): BudgetConfig {
  return {
    capacity: num(env.M365_BUDGET_CAPACITY, 100),
    refillPerMin: num(env.M365_BUDGET_REFILL, 1.6),
    reserve: num(env.M365_BUDGET_RESERVE, 20),
    holdMin: num(env.M365_BUDGET_HOLD_MIN, 75),
    windowMin: 360,
    maxWindowMin: MAX_WINDOW_MIN,
    maxWaitMin: num(env.M365_BUDGET_MAX_WAIT_MIN, 15),
    enabled: envFlag("M365_AVOID_THROTTLING", false, env),
    dirs: [
      CONFIG_DIR,
      ...(env.M365_LOG_FILE ? [resolve(CONFIG_DIR, env.M365_LOG_FILE)] : []),
      ...(env.M365_BUDGET_LOGS ?? "").split(":").filter(Boolean),
    ],
  };
}

const EVENT = /^\[(\d{4}-\d\d-\d\dT[\d:.]+Z)\] \[\w+\] \[(?:session\] (?:(Chat turn)|Turn result: Throttled)|office-agent\] \w+ turn \d+(?:(:)| ended: Throttled \(error_user_throttled\)))/gm;
const LOG_FILE = /debug.*\.log$/;
const SKIP_DIR = /^(browser-profile|node_modules)$|frames/;

// The start of any line that begins as the proxy's lines do. Its first group is the line's time.
const STAMP = /^\[(\d{4}-\d\d-\d\dT[\d:.]+Z)\] \[\w+\] \[/gm;

/**
 * Turn and throttle events in log text. `read` has what the numbering needs of the same file's text
 * before this one, and is updated to the end of this text.
 *
 * The proxy writes its lines in the order of their times, so the lines of one millisecond follow
 * each other. Among such lines, each line that the event pattern matches is numbered on from the
 * first with the same matched text (`nth`): of the lines of turns, those are the turns of several
 * conversations that began in that millisecond. A line with another time ends the numbering. The
 * debug log also has texts of several lines, a prompt or a reply, and a client that sends lines of
 * a debug log has them copied there: a copy gets its number by its place among the text's lines of
 * its time, one of the log's own lines of that time has the same number, and the replay counts the
 * two as one. The same whole line twice in a row counts as one line that was written twice, and
 * gets one number: a proxy writes each line twice when `M365_LOG_STDOUT=1` is set and its standard
 * output is appended to its log file. Two turns of one millisecond can have the same whole line,
 * with the same text in two conversations: a line of the first turn is then between the two, the
 * `Routing:` line of a turn of the `chat` backend or the line of the signal of an agent's turn
 * (`WS send:`), and each of the two turns counts.
 *
 * Known cases that are counted wrong:
 * - A logged text can have more lines with the same time and words, with no line of another time
 *   between them, than the log had, as a prompt can that has a line in a message and again in a
 *   reply that quotes it. The budget then counts as many turns as the text has such lines there,
 *   the same line twice in a row counted as one.
 * - A copy, in a logged text, of a turn's line that none of the logs has, as a line of another
 *   account's log, counts as a turn, and such a copy of a throttled turn's line as a throttle.
 * - Two lines of one millisecond with the same matched text and a line of another time between them
 *   count as one: two proxies that write to one file can write their lines in that order, and a
 *   logged text can have such a line in it.
 * - Two turns of one millisecond with the same whole line and no line between them count as one.
 * - A line that was written twice counts as two turns where another line of its time is between the
 *   two copies: standard output that reaches the log file through a pipe (`| tee -a`) can arrive
 *   after the log's next line.
 */
export function parseEvents(text: string, read: LinesRead = { stamp: "", counts: new Map(), last: "" }): BudgetEvent[] {
  const out: BudgetEvent[] = [];
  const stamps = text.matchAll(STAMP);
  let stamp = stamps.next();
  // Updates `read` with the times of the lines up to the one at `index`, that line included.
  const readLinesTo = (index: number) => {
    for (; !stamp.done && (stamp.value.index ?? 0) <= index; stamp = stamps.next()) {
      if (stamp.value[1] === read.stamp) continue;
      read.stamp = stamp.value[1]!;
      read.counts.clear();
    }
  };
  for (const m of text.matchAll(EVENT)) {
    const at = m.index ?? 0;
    readLinesTo(at);
    const lineEnd = text.indexOf("\n", at);
    const whole = text.slice(at, lineEnd < 0 ? text.length : lineEnd);
    const lineBefore = at === 0 ? read.last : text.slice(text.lastIndexOf("\n", at - 2) + 1, at - 1);
    const had = read.counts.get(m[0]) ?? 0;
    const writtenTwice = had > 0 && whole === lineBefore;
    const nth = writtenTwice ? had - 1 : had;
    if (!writtenTwice) read.counts.set(m[0], had + 1);
    out.push({ t: Date.parse(m[1]!), kind: m[2] ?? m[3] ? "turn" : "throttled", line: m[0], ...(nth ? { nth } : {}) });
  }
  readLinesTo(text.length);
  if (text) {
    const end = text.endsWith("\n") ? text.length - 1 : text.length;
    read.last = text.slice(text.lastIndexOf("\n", end - 1) + 1, end);
  }
  return out;
}

/** Debug logs under `dirs` modified since `sinceMs`. A file named in `dirs` counts whatever its name. */
export function findLogs(dirs: string[], sinceMs: number, depth = 3): string[] {
  const out: string[] = [];
  const isRecent = (p: string) => { try { return statSync(p).mtimeMs >= sinceMs; } catch { return false; } };
  const walk = (p: string, d: number) => {
    if (d > depth) return;
    let entries;
    try { entries = readdirSync(p, { withFileTypes: true }); } catch { return; }
    for (const e of entries) {
      if (SKIP_DIR.test(e.name)) continue;
      const q = join(p, e.name);
      let isDir = e.isDirectory();
      if (e.isSymbolicLink()) { try { isDir = statSync(q).isDirectory(); } catch { continue; } }
      if (isDir) walk(q, d + 1);
      else if (LOG_FILE.test(e.name) && isRecent(q)) out.push(q);
    }
  };
  for (const d of dirs) {
    const p = resolve(d);
    let st;
    try { st = statSync(p); } catch { continue; }
    if (st.isFile()) { if (st.mtimeMs >= sinceMs) out.push(p); }
    else if (st.isDirectory()) walk(p, 0);
  }
  return [...new Set(out)];
}

// The cache keeps copies of the strings that it needs of a read. Each string that parseEvents returns
// or leaves in `read` is a part of the text that it read, and the engine keeps a whole text for as
// long as a part of it is in use. Without the copies the cache would hold the text of each file's
// last read, also of a read without an event, and the text of each read that has an event which the
// cache still keeps: after a file's first read that is the whole file.
const ownString = (s: string) => Buffer.from(s, "utf8").toString("utf8");
const ownStrings = (read: LinesRead): LinesRead => ({
  stamp: ownString(read.stamp),
  counts: new Map([...read.counts].map(([line, n]) => [ownString(line), n])),
  last: ownString(read.last),
});
const ownEvent = (event: BudgetEvent): BudgetEvent => ({ ...event, line: ownString(event.line) });

// The proxy replays the logs before every turn, and a debug log only grows, so
// each file is read once and then only from where the last read stopped.
interface CachedLog { ino: number; size: number; mtimeMs: number; offset: number; keptFrom: number; read: LinesRead; events: BudgetEvent[] }
const logCache = new Map<string, CachedLog>();

/**
 * The events in one log file at or after `keepFrom`, reading only what was
 * appended since the last call. A line still being written waits for the next
 * read; a file that shrank or was replaced is read again from the start.
 */
export function readLogEvents(path: string, keepFrom = 0): BudgetEvent[] {
  let st;
  try { st = statSync(path); } catch { logCache.delete(path); return []; }
  let c = logCache.get(path);
  if (c && c.ino === st.ino && c.size === st.size && c.mtimeMs === st.mtimeMs && c.keptFrom <= keepFrom) {
    return c.events.filter((e) => e.t >= keepFrom);
  }
  if (!c || c.ino !== st.ino || st.size < c.offset || keepFrom < c.keptFrom) {
    c = { ino: st.ino, size: 0, mtimeMs: 0, offset: 0, keptFrom: keepFrom, read: { stamp: "", counts: new Map(), last: "" }, events: [] };
  }
  let fd: number | undefined;
  try {
    fd = openSync(path, "r");
    const buf = Buffer.alloc(st.size - c.offset);
    const n = readSync(fd, buf, 0, buf.length, c.offset);
    const end = buf.subarray(0, n).lastIndexOf(0x0a) + 1;
    // The numbering goes on from where the last read stopped. It works on a copy of what that read
    // left, so the cache changes only once the whole part is parsed.
    const read: LinesRead = { stamp: c.read.stamp, counts: new Map(c.read.counts), last: c.read.last };
    const fresh = parseEvents(buf.toString("utf8", 0, end), read).map(ownEvent);
    c = {
      ino: st.ino, size: st.size, mtimeMs: st.mtimeMs, offset: c.offset + end, keptFrom: keepFrom, read: ownStrings(read),
      events: [...c.events, ...fresh].filter((e) => e.t >= keepFrom),
    };
  } catch {
    return c.events.filter((e) => e.t >= keepFrom);
  } finally {
    if (fd !== undefined) closeSync(fd);
  }
  logCache.set(path, c);
  return c.events;
}

/**
 * Replay events through the bucket and report it at `nowMs`. Pure.
 * Only events since `nowMs - windowMin` count; the logs hold every one of those.
 * A bucket left alone for capacity/refill minutes is full whatever came before,
 * so the replay starts full at the end of the LAST quiet stretch that long
 * (`settled`). A window busy throughout says nothing about where the bucket
 * stood when it opened, so the replay then starts there EMPTY, and
 * `settled: false` asks for a longer window. The same log line seen in two
 * files counts once, and each of the lines that a file has for the turns of one
 * millisecond counts (`nth`).
 */
export function replay(events: BudgetEvent[], nowMs: number, cfg: Pick<BudgetConfig, "windowMin" | "capacity" | "refillPerMin">): BudgetState {
  const start = nowMs - cfg.windowMin * 60_000;
  const fullAfterMs = (cfg.capacity / cfg.refillPerMin) * 60_000;
  const seen = new Set<string>();
  const key = (e: BudgetEvent) => (e.nth ? `${e.line}\n${e.nth}` : e.line);
  const evs = events
    .filter((e) => e.t >= start && e.t <= nowMs && !seen.has(key(e)) && seen.add(key(e)))
    .sort((a, b) => a.t - b.t);
  // A throttle before the quiet stretch still holds: the hold outlasts the refill.
  const lastThrottle = evs.reduce<number | null>((t, e) => (e.kind === "throttled" ? e.t : t), null);
  let first = -1;
  for (let i = evs.length; i >= 0; i--) {
    const gapStart = i > 0 ? evs[i - 1]!.t : start;
    const gapEnd = i < evs.length ? evs[i]!.t : nowMs;
    if (gapEnd - gapStart >= fullAfterMs) { first = i; break; }
  }
  const settled = first >= 0;
  let level = settled ? cfg.capacity : 0;
  const since = settled ? (first < evs.length ? evs[first]!.t : nowMs) : start;
  let last = since, turns = 0;
  for (const e of evs.slice(settled ? first : 0)) {
    level = Math.min(cfg.capacity, level + ((e.t - last) / 60_000) * cfg.refillPerMin);
    last = e.t;
    if (e.kind === "turn") { level -= 1; turns++; }
    else level = Math.min(level, 0);
  }
  level = Math.min(cfg.capacity, level + ((nowMs - last) / 60_000) * cfg.refillPerMin);
  return { level, turns, lastThrottle, settled, since };
}

/**
 * Whether something needing `need` turns may start now, and if not, how long
 * until it may (assuming nothing else spends turns meanwhile).
 */
export function decide(state: Pick<BudgetState, "level" | "lastThrottle">, need: number, nowMs: number, cfg: Pick<BudgetConfig, "reserve" | "holdMin" | "refillPerMin">): BudgetDecision {
  const want = need + cfg.reserve;
  const holdUntil = state.lastThrottle == null ? 0 : state.lastThrottle + cfg.holdMin * 60_000;
  const refillMs = state.level >= want ? 0 : ((want - state.level) / cfg.refillPerMin) * 60_000;
  const waitMs = Math.max(holdUntil - nowMs, refillMs, 0);
  const reason = holdUntil > nowMs && holdUntil - nowMs >= refillMs ? "throttle hold" : "refill";
  return { ok: waitMs === 0, waitMs, want, reason };
}

/**
 * The bucket at `nowMs`, read back as far as it takes to find where it was last
 * full (see replay). `extra` are events no log holds (the proxy's own, see below).
 */
export function budgetStatus(nowMs = Date.now(), cfg: BudgetConfig = budgetConfig(), extra: BudgetEvent[] = []): BudgetState & { logs: number; windowMin: number } {
  const maxWindowMin = Math.max(cfg.windowMin, cfg.maxWindowMin ?? cfg.windowMin);
  const keepFrom = nowMs - maxWindowMin * 60_000;
  for (let windowMin = cfg.windowMin; ; windowMin = Math.min(windowMin * 4, maxWindowMin)) {
    const logs = findLogs(cfg.dirs, nowMs - windowMin * 60_000);
    const events = logs.flatMap((f) => readLogEvents(f, keepFrom));
    const st = replay([...events, ...extra], nowMs, { ...cfg, windowMin });
    if (st.settled || windowMin >= maxWindowMin) return { ...st, logs: logs.length, windowMin };
  }
}

// --- The proxy's wait before each turn (awaitTurnBudget) ---

/** awaitTurnBudget refused to wait that long: a throttle hold, or a refill past the request's limit. */
export class TurnBudgetHold extends Error {
  constructor(
    readonly reason: BudgetDecision["reason"],
    readonly waitMs: number,
    readonly lastThrottle: number | null,
  ) {
    super(reason === "throttle hold"
      ? `M365 throttled this account at ${new Date(lastThrottle!).toISOString()}; holding new turns for ~${Math.ceil(waitMs / 60_000)} more min, until the throttle should have ended`
      : `the account's turn budget needs ~${Math.ceil(waitMs / 60_000)} min to refill before the next turn`);
    this.name = "TurnBudgetHold";
  }
}

// This process's turns, recorded where session.ts and office-agent.ts log them. Counted only when
// this process doesn't write a debug log (otherwise the log already holds them).
const ownEvents: BudgetEvent[] = [];
// Turns let through but not yet started: the token, an image upload or the agent
// lookup can come in between. Counted until the turn is recorded, so a request
// deciding meanwhile sees it.
const grants: number[] = [];
const GRANT_TTL_MS = 5 * 60_000;
let ownSeq = 0;
// Requests waiting to decide, in arrival order. The first is deciding (and may
// be sleeping on the bucket); the rest wait for it. `go` moves one to the front.
interface InLine { go: () => void }
const line: InLine[] = [];

function pruneOwn(nowMs: number): void {
  const keepFrom = nowMs - MAX_WINDOW_MIN * 60_000;
  while (ownEvents.length && ownEvents[0]!.t < keepFrom) ownEvents.shift();
  while (grants.length && grants[0]! < nowMs - GRANT_TTL_MS) grants.shift();
}

/** An upstream turn starting. CopilotSession.chat calls it where it logs `Chat turn`, and OfficeAgentSession where it logs its own. */
export function recordTurn(nowMs = Date.now()): void {
  grants.shift();
  ownEvents.push({ t: nowMs, kind: "turn", line: `own:${ownSeq++}` });
  pruneOwn(nowMs);
}

/** A turn that the account's throttle refused. session.ts and office-agent.ts call it where they log one. */
export function recordThrottle(nowMs = Date.now()): void {
  ownEvents.push({ t: nowMs, kind: "throttled", line: `own:${ownSeq++}` });
}

/**
 * The bucket as the proxy sees it: the logs, this process's grants, and its own
 * turns unless `logged` says its debug log already holds them.
 */
export function proxyBudgetStatus(nowMs = Date.now(), cfg: BudgetConfig = budgetConfig(), logged = fileLoggingEnabled()): ReturnType<typeof budgetStatus> {
  pruneOwn(nowMs);
  const extra: BudgetEvent[] = [
    ...(logged ? [] : ownEvents),
    ...grants.map((t, i) => ({ t, kind: "turn" as const, line: `grant:${t}:${i}` })),
  ];
  const dirs = logged && !cfg.dirs.includes(LOG_PATH) ? [...cfg.dirs, LOG_PATH] : cfg.dirs;
  return budgetStatus(nowMs, { ...cfg, dirs }, extra);
}

/**
 * Whether a turn that no request needs (metering.ts) may go now: the bucket has it
 * and a request's turn above the reserve, so that the request doesn't wait for the
 * bucket because of it, and no throttle holds. Asked whether or not
 * M365_AVOID_THROTTLING is set, since such a turn can be left out. One that may go
 * counts from here on, as one that awaitTurnBudget lets through.
 */
export function spareTurn(nowMs = Date.now(), cfg: BudgetConfig = budgetConfig()): boolean {
  const { ok } = decide(proxyBudgetStatus(nowMs, cfg), 2, nowMs, cfg);
  if (ok) grants.push(nowMs);
  return ok;
}

/** Only for tests: forget this process's turns and grants. */
export function resetTurnBudget(): void {
  ownEvents.length = 0;
  grants.length = 0;
  logCache.clear();
  line.length = 0;
}

const abortableSleep = (ms: number, signal?: AbortSignal) => new Promise<void>((res, rej) => {
  if (signal?.aborted) return rej(signal.reason);
  const t = setTimeout(() => { signal?.removeEventListener("abort", onAbort); res(); }, ms);
  const onAbort = () => { clearTimeout(t); rej(signal!.reason); };
  signal?.addEventListener("abort", onAbort, { once: true });
});

const fmtWait = (ms: number) => (ms >= 90_000 ? `${(ms / 60_000).toFixed(1)} min` : `${Math.round(ms / 1000)} s`);

export interface AwaitTurnBudgetOptions {
  /** Aborts the wait (the client went away). */
  signal?: AbortSignal;
  /** Wait at most this long in total, and never past cfg.maxWaitMin; longer waits throw TurnBudgetHold. */
  maxWaitMs?: number;
  cfg?: BudgetConfig;
  /** Whether this process's turns reach its debug log (default: M365_DEBUG / M365_TRACE). */
  logged?: boolean;
  now?: () => number;
  sleep?: (ms: number, signal?: AbortSignal) => Promise<void>;
}

/**
 * Before an upstream turn: wait until the account can afford one more turn plus
 * the reserve (see the header). A no-op unless M365_AVOID_THROTTLING is set.
 * Throws TurnBudgetHold instead of waiting longer than `maxWaitMs` — in a
 * throttle hold, typically — so the caller can answer 429 without sending a turn
 * that M365 would refuse anyway. Requests decide one at a time, so two
 * can't both take the last turn above the reserve. The wait counts from the
 * call, time behind other requests included, and the signal and the limit end it
 * there too: a request queued behind a long wait leaves the line at its own
 * limit, and one whose client went away doesn't keep its place (#77).
 */
export async function awaitTurnBudget(opts: AwaitTurnBudgetOptions = {}): Promise<{ waitedMs: number }> {
  const cfg = opts.cfg ?? budgetConfig();
  if (!cfg.enabled) return { waitedMs: 0 };
  const now = opts.now ?? Date.now;
  const maxWaitMs = Math.min(cfg.maxWaitMin * 60_000, opts.maxWaitMs ?? Infinity);
  const t0 = now();
  const me: InLine = { go: () => {} };
  const front = new Promise<void>((res) => { me.go = res; });
  line.push(me);
  try {
    if (line[0] !== me && !(await untilFront(front, maxWaitMs, opts.signal))) {
      const at = now();
      const ahead = line.indexOf(me);
      const st = proxyBudgetStatus(at, cfg, opts.logged);
      // What the requests ahead and this one need; at least the front's next re-read.
      const d = decide(st, 1 + ahead, at, cfg);
      log.info(`Turn budget: ${fmtWait(at - t0)} in line behind ${ahead} other request(s), bucket ~${st.level.toFixed(0)}/${cfg.capacity} — more than this request may wait (${fmtWait(maxWaitMs)}), answering 429`);
      throw new TurnBudgetHold(d.reason, Math.max(d.waitMs, 15_000), st.lastThrottle);
    }
    return await waitForTurn(cfg, opts, t0, maxWaitMs);
  } finally {
    const i = line.indexOf(me);
    if (i >= 0) line.splice(i, 1);
    if (i === 0) line[0]?.go();
  }
}

/**
 * Resolves true once this request is at the front of the line, false if `ms`
 * pass first; rejects when `signal` aborts. A real timer: the requests ahead own
 * the clock (their sleeps), and this one must leave whatever they do.
 */
function untilFront(front: Promise<void>, ms: number, signal?: AbortSignal): Promise<boolean> {
  return new Promise<boolean>((res, rej) => {
    if (signal?.aborted) return rej(signal.reason);
    const done = (settle: () => void) => { clearTimeout(t); signal?.removeEventListener("abort", onAbort); settle(); };
    const onAbort = () => done(() => rej(signal!.reason));
    const t = setTimeout(() => done(() => res(false)), Math.min(ms, 2 ** 31 - 1));
    signal?.addEventListener("abort", onAbort, { once: true });
    void front.then(() => done(() => res(true)));
  });
}

async function waitForTurn(cfg: BudgetConfig, opts: AwaitTurnBudgetOptions, t0: number, maxWaitMs: number): Promise<{ waitedMs: number }> {
  const now = opts.now ?? Date.now;
  const sleep = opts.sleep ?? abortableSleep;
  let announced = false;
  for (;;) {
    opts.signal?.throwIfAborted();
    const at = now();
    const st = proxyBudgetStatus(at, cfg, opts.logged);
    const d = decide(st, 1, at, cfg);
    if (d.ok) {
      grants.push(at);
      if (announced || at - t0 >= 1000) log.info(`Turn budget: sending after a ${fmtWait(at - t0)} wait (bucket ~${st.level.toFixed(0)}/${cfg.capacity})`);
      return { waitedMs: at - t0 };
    }
    if (at - t0 + d.waitMs > maxWaitMs) {
      log.info(`Turn budget: bucket ~${st.level.toFixed(0)}/${cfg.capacity}, ${d.reason} needs ~${fmtWait(d.waitMs)} — more than this request may wait (${fmtWait(maxWaitMs)}), answering 429`);
      throw new TurnBudgetHold(d.reason, d.waitMs, st.lastThrottle);
    }
    if (!announced) {
      log.info(`Turn budget: bucket ~${st.level.toFixed(0)}/${cfg.capacity} turns, need 1 + reserve ${cfg.reserve}` +
        `${d.reason === "throttle hold" ? `, throttled at ${new Date(st.lastThrottle!).toISOString()}` : ""} — waiting ~${fmtWait(d.waitMs)} (${d.reason})`);
      announced = true;
    }
    // Re-read the logs at least every 15 s: something else may be spending turns.
    await sleep(Math.min(Math.max(d.waitMs, 1000), 15_000), opts.signal);
  }
}
