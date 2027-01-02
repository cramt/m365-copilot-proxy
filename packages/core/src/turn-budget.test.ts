import { afterEach, describe, expect, it, vi } from "vitest";
import { appendFileSync, copyFileSync, mkdtempSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  awaitTurnBudget,
  budgetConfig,
  parseEvents,
  proxyBudgetStatus,
  readLogEvents,
  recordThrottle,
  recordTurn,
  resetTurnBudget,
  spareTurn,
  TurnBudgetHold,
  type BudgetConfig,
  type LinesRead,
} from "./turn-budget.js";

// The model itself (replay, decide, the window search) is tested in
// scripts/bench/turn-budget.test.mjs, against the built package. This covers
// what the proxy adds: reading logs as they grow, and waiting before a turn.

const T0 = Date.parse("2026-10-12T08:00:00.000Z");
const iso = (ms: number) => new Date(ms).toISOString();
const turnLine = (ms: number, n = 0) => `[${iso(ms)}] [INFO] [session] Chat turn ${n}: model=claude-sonnet, isFirst=false, text="x"\n`;
const throttleLine = (ms: number) => `[${iso(ms)}] [INFO] [session] Turn result: Throttled (PerUserThrottled)\n`;

function logDir(lines: string[] = []): { dir: string; file: string } {
  const dir = mkdtempSync(join(tmpdir(), "turn-budget-"));
  const file = join(dir, "debug.log");
  writeFileSync(file, lines.join(""));
  return { dir, file };
}

const cfgFor = (dir: string, over: Partial<BudgetConfig> = {}): BudgetConfig => ({
  capacity: 100, refillPerMin: 1.6, reserve: 20, holdMin: 75, windowMin: 360, maxWindowMin: 4320,
  maxWaitMin: 15, enabled: true, dirs: [dir], ...over,
});

/** A fake clock whose sleeps advance it. */
function clock(start = T0) {
  const c = { t: start, slept: [] as number[] };
  return {
    c,
    // As a proxy without M365_DEBUG: its own turns are counted from memory, and
    // its real debug log isn't read.
    logged: false,
    now: () => c.t,
    sleep: async (ms: number, signal?: AbortSignal) => { signal?.throwIfAborted(); c.slept.push(ms); c.t += ms; },
  };
}

afterEach(() => { vi.useRealTimers(); resetTurnBudget(); });

describe("readLogEvents", () => {
  it("reads only what was appended since the last read", () => {
    const { file } = logDir([turnLine(T0), turnLine(T0 + 1000, 1)]);
    expect(readLogEvents(file)).toHaveLength(2);
    appendFileSync(file, turnLine(T0 + 2000, 2) + throttleLine(T0 + 3000));
    const evs = readLogEvents(file);
    expect(evs.map((e) => e.kind)).toEqual(["turn", "turn", "turn", "throttled"]);
    expect(evs.at(-1)!.t).toBe(T0 + 3000);
  });

  it("holds back a line still being written until its newline arrives", () => {
    const { file } = logDir([turnLine(T0)]);
    const partial = turnLine(T0 + 1000, 1);
    appendFileSync(file, partial.slice(0, 20)); // the timestamp isn't even complete
    expect(readLogEvents(file)).toHaveLength(1);
    appendFileSync(file, partial.slice(20));
    expect(readLogEvents(file).map((e) => e.t)).toEqual([T0, T0 + 1000]);
  });

  it("reads a file that shrank from the start again", () => {
    const { file } = logDir([turnLine(T0), turnLine(T0 + 1000, 1), turnLine(T0 + 2000, 2)]);
    expect(readLogEvents(file)).toHaveLength(3);
    writeFileSync(file, turnLine(T0 + 5000));
    expect(readLogEvents(file).map((e) => e.t)).toEqual([T0 + 5000]);
  });

  it("drops events older than keepFrom, and reads again when asked for older ones", () => {
    const { file } = logDir([turnLine(T0), turnLine(T0 + 60_000, 1)]);
    expect(readLogEvents(file, T0 + 30_000).map((e) => e.t)).toEqual([T0 + 60_000]);
    expect(readLogEvents(file, T0).map((e) => e.t)).toEqual([T0, T0 + 60_000]);
  });

  it("returns nothing for a file that's gone", () => {
    const { dir, file } = logDir([turnLine(T0)]);
    expect(readLogEvents(file)).toHaveLength(1);
    rmSync(dir, { recursive: true });
    expect(readLogEvents(file)).toEqual([]);
  });

  // The lines of the turns of several conversations, as the proxy writes them: alike up to the turn's number.
  const chat = (ms: number, who: string) => `[${iso(ms)}] [INFO] [session] Chat turn 0: model=gpt-5.5, isFirst=true, text="<conversation_id>${who}</conversation_id>"\n`;
  const routing = (ms: number) => `[${iso(ms)}] [INFO] [session] Routing: tone=Gpt_5_5_Chat, scenario=OfficeWebIncludedCopilot, licenseType=Starter, transport=chathub\n`;
  const word = (ms: number, who: string) => `[${iso(ms)}] [INFO] [office-agent] Word turn 0: selectedModel=Auto, cid=new, text="${who}" (1 chars)\n`;
  const nths = (file: string) => readLogEvents(file).map((e) => e.nth ?? 0);

  it("numbers the lines of one millisecond that begin alike, also over two reads (§86 F271)", () => {
    const { file } = logDir([chat(T0, "a"), routing(T0), chat(T0, "b"), routing(T0), word(T0, "c"), chat(T0 + 5000, "d")]);
    expect(nths(file)).toEqual([0, 1, 0, 0]);
    // An event that is the first with its line has no `nth`.
    expect(readLogEvents(file).map((e) => "nth" in e)).toEqual([false, true, false, false]);
    // The second read begins among the lines of one millisecond.
    appendFileSync(file, routing(T0 + 5000) + chat(T0 + 5000, "e") + chat(T0 + 5000, "f") + word(T0 + 5001, "g") + word(T0 + 5001, "h"));
    expect(nths(file)).toEqual([0, 1, 0, 0, 1, 2, 0, 1]);
  });

  it("counts a copy of lines in a logged text with the lines that it copies: a prompt or a reply that has lines of a debug log", () => {
    // A client sends what `grep "Chat turn" debug.log` printed, and the proxy logs the prompt and the reply.
    // The prompt has the lines in a message and again in a reply that quotes them, so the second copy
    // begins at a line with an earlier time than the last line with a time before it.
    const quoted = chat(T0, "a") + chat(T0, "b") + chat(T0 + 1000, "c");
    const prompt = `[${iso(T0 + 60_000)}] [DEBUG] [handler] Formatted prompt: <user>\n${quoted}</user>\n<assistant>\nThe lines are:\n${quoted}</assistant>\n`;
    const reply = `[${iso(T0 + 70_000)}] [DEBUG] [session] Final response: These are the lines:\n${quoted}`;
    const lines = [chat(T0, "a"), routing(T0), chat(T0, "b"), chat(T0 + 1000, "c"), prompt, chat(T0 + 60_000, "d"), reply];
    const { dir, file } = logDir(lines);
    // The 4 turns, 2 of them of one millisecond, and the 9 copies, each with the number of the line that it copies.
    expect(nths(file)).toEqual([0, 1, 0, 0, 1, 0, 0, 1, 0, 0, 0, 1, 0]);
    expect(proxyBudgetStatus(T0 + 80_000, cfgFor(dir), false).turns).toBe(4);
    // The same when the texts come in a later read, with two turns of that read's own millisecond.
    resetTurnBudget();
    const grown = logDir(lines.slice(0, 4));
    expect(readLogEvents(grown.file)).toHaveLength(3);
    appendFileSync(grown.file, prompt + chat(T0 + 60_000, "d") + chat(T0 + 60_000, "e") + reply);
    expect(nths(grown.file)).toEqual([0, 1, 0, 0, 1, 0, 0, 1, 0, 0, 1, 0, 1, 0]);
    expect(proxyBudgetStatus(T0 + 80_000, cfgFor(grown.dir), false).turns).toBe(5);
  });

  it("counts a copy with its line also when the log has it less than a second after the line", () => {
    const prompt = `[${iso(T0 + 200)}] [DEBUG] [handler] Formatted prompt: <user>\n${chat(T0, "a")}${chat(T0, "b")}</user>\n`;
    const { dir, file } = logDir([chat(T0, "a"), chat(T0, "b"), prompt, chat(T0 + 300, "c")]);
    expect(nths(file)).toEqual([0, 1, 0, 1, 0]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(3);
  });

  it("numbers the lines after a logged text as before it, whatever times the text's lines begin with", () => {
    // A text with a line whose time is no time, and one with a time of a later year.
    const odd = `[${iso(T0 + 1000)}] [DEBUG] [handler] Formatted prompt: <user>\n` +
      `[2026-99-99T00:00:00.000Z] [INFO] [session] Chat turn 0: model=x, isFirst=true, text="p"\n` +
      `[2099-01-01T00:00:00.000Z] [INFO] [session] Chat turn 0: model=x, isFirst=true, text="q"\n</user>\n`;
    const old = `[${iso(T0 + 3000)}] [DEBUG] [session] Final response: the lines were:\n${chat(T0, "a")}${chat(T0, "b")}`;
    const { dir, file } = logDir([chat(T0, "a"), chat(T0, "b"), odd, chat(T0 + 2000, "c"), chat(T0 + 2000, "d"), old]);
    // The line whose time is no time is no event, and the one of a later year is one that no window has.
    expect(nths(file)).toEqual([0, 1, 0, 0, 1, 0, 1]);
    expect(proxyBudgetStatus(T0 + 4000, cfgFor(dir), false).turns).toBe(4);
    // A line of a text that begins with a time and not as the proxy's lines do doesn't end the numbering.
    const other = `[${iso(T0)}] [DEBUG] [session] Final response: the log says:\n[${iso(T0 - 60_000)}] started\n`;
    expect(nths(logDir([chat(T0, "a"), other, chat(T0, "b")]).file)).toEqual([0, 1]);
  });

  it("counts two turns of one millisecond whose whole lines are the same: the same text in two conversations", () => {
    // A conversation's later turn has no conversation's ID in its line, and the first one's `Routing:` line is between the two.
    const again = (ms: number) => `[${iso(ms)}] [INFO] [session] Chat turn 1: model=gpt-5.5, isFirst=false, text="<user>\\nAdd 7.\\n</user>"\n`;
    const { dir, file } = logDir([again(T0), routing(T0), again(T0), routing(T0), again(T0), routing(T0)]);
    expect(nths(file)).toEqual([0, 1, 2]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(3);
    // Two first turns on Word's agent with the same text: the line of the first one's signal is between the two.
    resetTurnBudget();
    const signal = (ms: number) => `[${iso(ms)}] [DEBUG] [augloop] WS send: {"cv":"x.1","ops":[{"parentPath":["Signal","AugLoop_OfficeAgent_OfficeAgentSignal"]}]}\n`;
    const agents = logDir([word(T0, "c"), signal(T0), word(T0, "c"), signal(T0)]);
    expect(nths(agents.file)).toEqual([0, 1]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(agents.dir), false).turns).toBe(2);
  });

  // Two turns of one millisecond with the same whole line and no line between them count as one in the same way.
  it("gives one number to a whole line that comes twice in a row: a line that was written twice", () => {
    const twice = [chat(T0, "a"), chat(T0, "a"), routing(T0), routing(T0), chat(T0, "é…"), chat(T0, "é…")];
    const { dir, file } = logDir(twice);
    expect(nths(file)).toEqual([0, 0, 1, 1]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(2);
    // Also when the second of the two comes in the next read: the cache keeps the first one, whose
    // text has characters outside ASCII, as the file has it.
    resetTurnBudget();
    const grown = logDir(twice.slice(0, 5));
    expect(nths(grown.file)).toEqual([0, 0, 1]);
    appendFileSync(grown.file, chat(T0, "é…") + chat(T0, "c"));
    expect(nths(grown.file)).toEqual([0, 0, 1, 1, 2]);
    // A line that only begins with the whole line before it, or that is the beginning of that line, is another line.
    const one = chat(T0, "a").slice(0, -1);
    expect(nths(logDir([`${one} and more\n`, `${one}\n`, `${one} and more\n`]).file)).toEqual([0, 1, 2]);
  });

  it("ends the numbering at a line with another time, so two lines of one millisecond around such a line count as one", () => {
    // Two proxies that write to one file can write their lines in this order.
    const { dir, file } = logDir([chat(T0, "a"), routing(T0 + 1), chat(T0, "b")]);
    expect(nths(file)).toEqual([0, 0]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(1);
    // Also when the line with the other time is the last line of a read.
    resetTurnBudget();
    const grown = logDir([chat(T0, "a"), routing(T0 + 1)]);
    expect(nths(grown.file)).toEqual([0]);
    appendFileSync(grown.file, chat(T0, "b"));
    expect(nths(grown.file)).toEqual([0, 0]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(grown.dir), false).turns).toBe(1);
  });

  it("counts a copy as one more turn when a logged text has a line twice, with no line of another time between, and the log had it once", () => {
    // A prompt that has the line in a message and again in a reply that quotes it. The log had the line once.
    const prompt = `[${iso(T0 + 60_000)}] [DEBUG] [handler] Formatted prompt: <user>\n${chat(T0, "a")}</user>\n<assistant>\nThe line is:\n${chat(T0, "a")}</assistant>\n`;
    const { dir, file } = logDir([chat(T0, "a"), routing(T0), prompt]);
    expect(nths(file)).toEqual([0, 0, 1]);
    expect(proxyBudgetStatus(T0 + 70_000, cfgFor(dir), false).turns).toBe(2);
  });

  it("keeps the last line of a text whole, with and without a line end after it", () => {
    const line = chat(T0, "a").slice(0, -1);
    for (const text of [line, `${line}\n`, `${routing(T0)}${line}`]) {
      const read: LinesRead = { stamp: "", counts: new Map(), last: "" };
      parseEvents(text, read);
      expect(read.last).toBe(line);
    }
    // A line that was written twice is one line also where the text ends without a line end.
    expect(parseEvents(`${line}\n${line}`).map((e) => e.nth ?? 0)).toEqual([0, 0]);
  });

  it("keeps the file's last line over a read that ends before the next line does", () => {
    const { dir, file } = logDir([chat(T0, "a")]);
    expect(nths(file)).toEqual([0]);
    // The same line again, a line that was written twice, in two writes: the read between them has none of it.
    appendFileSync(file, chat(T0, "a").slice(0, 40));
    expect(nths(file)).toEqual([0]);
    appendFileSync(file, chat(T0, "a").slice(40));
    expect(nths(file)).toEqual([0, 0]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(1);
  });

  it("numbers a file's lines from the file's start again when the file is read again for earlier events", () => {
    const { file } = logDir([chat(T0, "a"), chat(T0, "b")]);
    expect(readLogEvents(file, T0 + 1)).toEqual([]);
    expect(nths(file)).toEqual([0, 1]);
  });

  it("numbers a file's lines from the file's start again when the file shrank, and when another file has taken its name", () => {
    const { dir, file } = logDir([chat(T0, "a"), chat(T0, "b"), chat(T0, "c")]);
    writeFileSync(join(dir, "debug-copy.log"), chat(T0, "a"));
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(3);
    // The file now has only its first line, which the second file has too.
    writeFileSync(file, chat(T0, "a"));
    expect(nths(file)).toEqual([0]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(1);
    // Also when another file takes its name, as when the logger cuts the oldest lines from its log. The file
    // here is longer than what was read of the first one: its lines from where that read stopped would otherwise
    // be read with the old numbering.
    const cut = logDir([chat(T0 - 1000, "x"), chat(T0, "a")]).file;
    expect(nths(cut)).toEqual([0, 0]);
    writeFileSync(`${cut}.tmp`, chat(T0, "b") + chat(T0, "c") + chat(T0, "d"));
    renameSync(`${cut}.tmp`, cut);
    expect(nths(cut)).toEqual([0, 1, 2]);
  });
});

describe("turns that begin in the same millisecond (§86 F271)", () => {
  const chat = (ms: number, who: string) => `[${iso(ms)}] [INFO] [session] Chat turn 0: model=gpt-5.5, isFirst=true, text="<conversation_id>${who}</conversation_id>"\n`;

  it("count once each, and once each too when a second file has the same lines", () => {
    // Seven conversations: the turns of four began in one millisecond, and those of two in the next.
    const { dir, file } = logDir([chat(T0, "a"), chat(T0, "b"), chat(T0, "c"), chat(T0, "g"), chat(T0 + 1, "d"), chat(T0 + 1, "e"), chat(T0 + 500, "f")]);
    expect(proxyBudgetStatus(T0 + 1000, cfgFor(dir), false).turns).toBe(7);
    // The same log under another name, and a part of it under a third name.
    copyFileSync(file, join(dir, "debug-copy.log"));
    writeFileSync(join(dir, "debug-part.log"), chat(T0, "a") + chat(T0 + 500, "f"));
    resetTurnBudget();
    const st = proxyBudgetStatus(T0 + 1000, cfgFor(dir), false);
    expect(st.logs).toBe(3);
    expect(st.turns).toBe(7);
    expect(Math.round(st.level)).toBe(93);
  });
});

describe("the turns of an Office app's agent (§78 F238)", () => {
  const line = (ms: number, text: string) => `[${iso(ms)}] [INFO] [office-agent] ${text}\n`;

  it("count as the `chat` backend's do: one per turn sent, and the account's own throttle", () => {
    const { file } = logDir([
      turnLine(T0),
      line(T0 + 1000, "Word turn 0: selectedModel=Auto, cid=new, text=\"hi\" (2 chars)"),
      line(T0 + 2000, "Word turn 0 ended: Success, 4 chars; of its model's turns 37 left today, 43 left this week"),
      line(T0 + 3000, "Word turn 1: selectedModel=Auto, cid=c1, text=\"hi\" (2 chars)"),
      line(T0 + 4000, "Word turn 1 ended: Throttled (error_user_throttled), 0 chars"),
      line(T0 + 5000, "Word turn 2: selectedModel=Auto, cid=c1, text=\"hi\" (2 chars)"),
      line(T0 + 6000, "Word turn 2 ended: Throttled (error_llm_scenario_throttled), 0 chars"), // not the account's
      line(T0 + 7000, "Turn 3 of Word's agent: nothing came for it in 60 s — sending it again"),
      line(T0 + 8000, "Word turn 3: sent again on a new session"),
    ]);
    expect(readLogEvents(file).map((e) => [(e.t - T0) / 1000, e.kind])).toEqual([[0, "turn"], [1, "turn"], [3, "turn"], [4, "throttled"], [5, "turn"], [8, "turn"]]);
  });
});

describe("awaitTurnBudget", () => {
  it("reads its limit from M365_BUDGET_MAX_WAIT_MIN", () => {
    expect(budgetConfig({}).maxWaitMin).toBe(15);
    expect(budgetConfig({ M365_BUDGET_MAX_WAIT_MIN: "90" }).maxWaitMin).toBe(90);
  });

  it("reads M365_AVOID_THROTTLING's off spellings as off, not as any non-zero value (#197)", () => {
    for (const value of ["0", "false", "off", "no"]) {
      expect(budgetConfig({ M365_AVOID_THROTTLING: value }).enabled).toBe(false);
    }
    for (const value of ["1", "true", "on", "yes"]) {
      expect(budgetConfig({ M365_AVOID_THROTTLING: value }).enabled).toBe(true);
    }
  });

  it("is a no-op unless enabled", async () => {
    const { dir } = logDir();
    const res = await awaitTurnBudget({ cfg: cfgFor(dir, { enabled: false }), logged: false, sleep: () => { throw new Error("slept"); } });
    expect(res.waitedMs).toBe(0);
  });

  it("lets a turn through at once with room above the reserve", async () => {
    const { dir } = logDir();
    const k = clock();
    expect((await awaitTurnBudget({ cfg: cfgFor(dir), logged: k.logged, now: k.now, sleep: k.sleep })).waitedMs).toBe(0);
    expect(k.c.slept).toEqual([]);
  });

  it("waits on a drained bucket until it holds one turn plus the reserve, re-reading every 15 s", async () => {
    // 85 turns in the 85 s before T0: the bucket is at ~17, short of 1 + 20.
    const { dir } = logDir(Array.from({ length: 85 }, (_, i) => turnLine(T0 - 85_000 + i * 1000, i)));
    const k = clock();
    const res = await awaitTurnBudget({ cfg: cfgFor(dir), logged: k.logged, now: k.now, sleep: k.sleep });
    expect(k.c.slept.every((ms) => ms <= 15_000)).toBe(true);
    // ~4 turns short at 1.6/min: about two and a half minutes.
    expect(res.waitedMs).toBeGreaterThan(2 * 60_000);
    expect(res.waitedMs).toBeLessThan(3 * 60_000);
  });

  it("counts a turn it let through before it starts, so the next request waits for it", async () => {
    // At exactly 21 turns: room for one, not two.
    const { dir } = logDir(Array.from({ length: 79 }, (_, i) => turnLine(T0 - 79 + i, i)));
    const k = clock();
    const cfg = cfgFor(dir);
    await awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep });
    expect(k.c.slept).toEqual([]);
    await awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep });
    expect(k.c.slept.length).toBeGreaterThan(0); // waited for the first one's turn
    // The grant is consumed when the turn starts, not counted twice.
    const before = proxyBudgetStatus(k.now(), cfg, false).turns;
    recordTurn(k.now());
    expect(proxyBudgetStatus(k.now(), cfg, false).turns).toBe(before);
  });

  it("decides one request at a time", async () => {
    const { dir } = logDir(Array.from({ length: 79 }, (_, i) => turnLine(T0 - 79 + i, i)));
    const k = clock();
    const cfg = cfgFor(dir);
    const [a, b] = await Promise.all([
      awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep }),
      awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep }),
    ]);
    expect(a.waitedMs).toBe(0);
    expect(b.waitedMs).toBeGreaterThan(0);
  });

  it("counts its own turns when it writes no log, and leaves them to the log when it does", async () => {
    // Years back, so the real debug log `logged` adds holds nothing in the window.
    const at = Date.parse("2020-01-01T00:00:00.000Z");
    const { dir } = logDir();
    const cfg = cfgFor(dir);
    for (let i = 0; i < 85; i++) recordTurn(at - 85 + i);
    const st = proxyBudgetStatus(at, cfg, false);
    expect(st.turns).toBe(85);
    expect(st.level).toBeLessThan(21);
    expect(proxyBudgetStatus(at, cfg, true).turns).toBe(0);
  });

  it("answers a throttle hold with TurnBudgetHold instead of waiting it out", async () => {
    const { dir } = logDir([turnLine(T0 - 10 * 60_000), throttleLine(T0 - 10 * 60_000)]);
    const k = clock();
    const err = await awaitTurnBudget({ cfg: cfgFor(dir), logged: k.logged, now: k.now, sleep: k.sleep }).catch((e) => e);
    expect(err).toBeInstanceOf(TurnBudgetHold);
    expect(err.reason).toBe("throttle hold");
    expect(Math.round(err.waitMs / 60_000)).toBe(65);
    expect(err.lastThrottle).toBe(T0 - 10 * 60_000);
    expect(k.c.slept).toEqual([]); // never slept on a wait it would refuse anyway
  });

  it("sees a throttle this process recorded", async () => {
    const { dir } = logDir();
    recordTurn(T0 - 1000);
    recordThrottle(T0 - 1000);
    const k = clock();
    const err = await awaitTurnBudget({ cfg: cfgFor(dir), logged: k.logged, now: k.now, sleep: k.sleep }).catch((e) => e);
    expect(err).toBeInstanceOf(TurnBudgetHold);
    expect(err.reason).toBe("throttle hold");
  });

  it("waits out the end of a hold that fits in the request's limit", async () => {
    const { dir } = logDir([throttleLine(T0 - 70 * 60_000)]);
    const k = clock();
    const res = await awaitTurnBudget({ cfg: cfgFor(dir), logged: k.logged, now: k.now, sleep: k.sleep });
    expect(Math.round(res.waitedMs / 60_000)).toBe(5);
  });

  it("refuses a refill longer than the request may wait, and the limit is the smaller of the two", async () => {
    // An empty bucket: 21 turns at 1.6/min is ~13 min, inside 15 but not inside 2.
    const { dir } = logDir(Array.from({ length: 100 }, (_, i) => turnLine(T0 - 100 + i, i)));
    const k = clock();
    const err = await awaitTurnBudget({ cfg: cfgFor(dir), maxWaitMs: 2 * 60_000, logged: k.logged, now: k.now, sleep: k.sleep }).catch((e) => e);
    expect(err).toBeInstanceOf(TurnBudgetHold);
    expect(err.reason).toBe("refill");
    const err2 = await awaitTurnBudget({ cfg: cfgFor(dir, { maxWaitMin: 1 }), maxWaitMs: 60 * 60_000, logged: k.logged, now: k.now, sleep: k.sleep }).catch((e) => e);
    expect(err2).toBeInstanceOf(TurnBudgetHold);
    const res = await awaitTurnBudget({ cfg: cfgFor(dir), logged: k.logged, now: k.now, sleep: k.sleep });
    expect(res.waitedMs).toBeGreaterThan(12 * 60_000);
  });

  it("stops waiting when the client goes away, and lets the next request decide", async () => {
    const { dir } = logDir(Array.from({ length: 90 }, (_, i) => turnLine(T0 - 90 + i, i)));
    const k = clock();
    const ac = new AbortController();
    const cfg = cfgFor(dir);
    const waiting = awaitTurnBudget({ cfg, logged: false, now: k.now, signal: ac.signal, sleep: (ms, signal) => new Promise((_, rej) => signal?.addEventListener("abort", () => rej(signal.reason))) });
    ac.abort(new Error("client gone"));
    await expect(waiting).rejects.toThrow("client gone");
    const res = await awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep });
    expect(res.waitedMs).toBeGreaterThan(0);
  });
});

describe("spareTurn", () => {
  it("lets a turn that no request needs go with room above the reserve, whether or not M365_AVOID_THROTTLING is on", () => {
    for (const enabled of [true, false]) {
      const { dir } = logDir([turnLine(T0 - 5 * 60_000)]);
      expect(spareTurn(T0, cfgFor(dir, { enabled })), `enabled ${enabled}`).toBe(true);
    }
  });

  it("leaves a request's turn above the reserve", () => {
    // 100 turns, 20 of them the reserve: after 79 in the last second one is left for a request, after 78 two.
    const { dir: one } = logDir(Array.from({ length: 79 }, (_, i) => turnLine(T0 - 1000 + i, i)));
    expect(spareTurn(T0, cfgFor(one, { enabled: true }))).toBe(false);
    const { dir: two } = logDir(Array.from({ length: 78 }, (_, i) => turnLine(T0 - 1000 + i, i)));
    expect(spareTurn(T0, cfgFor(two, { enabled: true }))).toBe(true);
  });

  it("holds it back on a low bucket and while a throttle holds", () => {
    const { dir: drained } = logDir(Array.from({ length: 85 }, (_, i) => turnLine(T0 - 60_000 + i * 500, i)));
    expect(spareTurn(T0, cfgFor(drained, { enabled: false }))).toBe(false);
    const { dir: throttled } = logDir([throttleLine(T0 - 74 * 60_000)]);
    expect(spareTurn(T0, cfgFor(throttled, { enabled: false }))).toBe(false);
    expect(spareTurn(T0 + 2 * 60_000, cfgFor(throttled, { enabled: false }))).toBe(true);
  });

  it("counts the turn it permits, so that its record isn't taken for that of a request's turn let through before it", async () => {
    const cfg = cfgFor(logDir([turnLine(T0 - 5 * 60_000)]).dir, { enabled: true });
    const level = () => Math.round(proxyBudgetStatus(T0, cfg, false).level);
    const before = level();
    await awaitTurnBudget({ cfg, logged: false, now: () => T0 });
    expect(spareTurn(T0, cfg)).toBe(true);
    expect(level()).toBe(before - 2);
    recordTurn(T0);
    expect(level()).toBe(before - 2);
    recordTurn(T0);
    expect(level()).toBe(before - 2);
  });
});

describe("awaitTurnBudget's line (#77)", () => {
  // 85 turns in the 85 s before T0: ~2.3 min to the first turn, ~37 s more to the next.
  const drained = () => logDir(Array.from({ length: 85 }, (_, i) => turnLine(T0 - 85_000 + i * 1000, i)));

  /** A front request whose sleep hangs until `release`, which also moves the clock past its wait. */
  function heldFront(k: ReturnType<typeof clock>, cfg: BudgetConfig) {
    let release!: () => void;
    const gate = new Promise<void>((res) => { release = () => { k.c.t += 10 * 60_000; res(); }; });
    const done = awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: () => gate });
    return { done, release };
  }

  const settled = async (p: Promise<unknown>) => {
    let out = false;
    void p.then(() => { out = true; }, () => { out = true; });
    for (let i = 0; i < 20; i++) await Promise.resolve();
    return out;
  };

  it("counts the time behind another request toward its own wait and limit", async () => {
    const { dir } = drained();
    const cfg = cfgFor(dir);
    // Both arrive at T0: the clock moves only once the first call has returned its promise.
    const later = (k: ReturnType<typeof clock>) => async (ms: number, signal?: AbortSignal) => { await null; await k.sleep(ms, signal); };
    const k = clock();
    const [a, b] = await Promise.all([
      awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: later(k) }),
      awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: later(k) }),
    ]);
    expect(Math.round(a.waitedMs / 1000)).toBe(140);
    expect(Math.round((b.waitedMs - a.waitedMs) / 100) / 10).toBe(37.5); // one more turn's refill, on top of a's wait
    // 37.5 s from the front fits in 2.75 min; with the 140 s in line it doesn't.
    resetTurnBudget();
    const k2 = clock();
    const [, err] = await Promise.all([
      awaitTurnBudget({ cfg, logged: k2.logged, now: k2.now, sleep: later(k2) }),
      awaitTurnBudget({ cfg, maxWaitMs: 2.75 * 60_000, logged: k2.logged, now: k2.now, sleep: later(k2) }).catch((e) => e),
    ]);
    expect(err).toBeInstanceOf(TurnBudgetHold);
    expect(err.reason).toBe("refill");
  });

  it("leaves the line at its own limit while the request ahead keeps waiting", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const { dir } = drained();
    const cfg = cfgFor(dir);
    const k = clock();
    const front = heldFront(k, cfg);
    const queued = awaitTurnBudget({ cfg, maxWaitMs: 2 * 60_000, logged: k.logged, now: k.now, sleep: k.sleep }).catch((e) => e);
    await vi.advanceTimersByTimeAsync(2 * 60_000 - 1);
    expect(await settled(queued)).toBe(false);
    await vi.advanceTimersByTimeAsync(1);
    const err = await queued;
    expect(err).toBeInstanceOf(TurnBudgetHold);
    expect(err.reason).toBe("refill");
    // The 429's Retry-After covers both turns: the front's and its own.
    expect(err.waitMs).toBeGreaterThan(2.5 * 60_000);
    front.release();
    expect((await front.done).waitedMs).toBe(10 * 60_000);
    // Its leaving didn't break the line for the next request.
    expect((await awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep })).waitedMs).toBe(0);
  });

  it("leaves the line at once when its client goes away, and the next one still waits for the front", async () => {
    const { dir } = drained();
    const cfg = cfgFor(dir);
    const k = clock();
    const front = heldFront(k, cfg);
    const ac = new AbortController();
    const gone = awaitTurnBudget({ cfg, signal: ac.signal, logged: k.logged, now: k.now, sleep: k.sleep });
    const next = awaitTurnBudget({ cfg, logged: k.logged, now: k.now, sleep: k.sleep });
    ac.abort(new Error("client gone"));
    await expect(gone).rejects.toThrow("client gone");
    expect(await settled(next)).toBe(false); // didn't jump ahead of the front, which is still deciding
    expect(k.c.slept).toEqual([]);
    front.release();
    expect((await front.done).waitedMs).toBe(10 * 60_000);
    expect((await next).waitedMs).toBe(10 * 60_000); // decided only once the front had
  });
});
