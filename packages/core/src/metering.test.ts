import { afterEach, describe, expect, it, vi } from "vitest";
import { allowancesLeft, noteAllowanceCount, noteMeteredTurn, noteMetering, refreshAllowances, resetMetering } from "./metering.js";
import { activePriorityAccessExhaustion, notePriorityAccessExhausted, resetPriorityAccessState } from "./priority-access.js";

// Wednesday 2026-12-23, 10:00 UTC.
const T0 = Date.parse("2026-12-23T10:00:00.000Z");
const MIN = 60_000;

/** The `…Word` keys of a premium account's map, with one of a model of Chathub's. */
const MAP = {
  ClaudeOpusQueryDaily: 40,
  ClaudeOpus55QueryDailyWord: 38,
  ClaudeOpus55QueryWeeklyWord: 44,
  ClaudeOpusQueryDailyWord: 40,
  ClaudeOpusQueryWeeklyWord: 44,
  ClaudeSonnet55DailyWord: 78,
  ClaudeSonnet55WeeklyWord: 98,
};

afterEach(() => {
  resetMetering();
  resetPriorityAccessState();
});

describe("allowancesLeft", () => {
  it("is null until a map has come, then the app's keys as the map had them, without the others", () => {
    expect(allowancesLeft("word", T0)).toBeNull();
    noteMetering(null, T0);
    expect(allowancesLeft("word", T0)).toBeNull();
    noteMetering(MAP, T0);
    const { ClaudeOpusQueryDaily: _, ...word } = MAP;
    expect(allowancesLeft("word", T0 + MIN)).toEqual(word);
    expect(allowancesLeft("excel", T0 + MIN)).toBeNull();
    expect(allowancesLeft("ppt", T0 + MIN)).toBeNull();
  });

  it("subtracts the turns answered since the map's turn was sent, from the daily and the weekly count of their budget", () => {
    noteMeteredTurn("word-opus-5.5", T0 - 1000); // the map has it
    noteMetering(MAP, T0);
    noteMeteredTurn("word-opus-5.5", T0 + 1000);
    noteMeteredTurn("word-opus-5.5", T0 + 2000);
    noteMeteredTurn("word-sonnet-5.5", T0 + 3000);
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject({
      ClaudeOpus55QueryDailyWord: 36, ClaudeOpus55QueryWeeklyWord: 42,
      ClaudeSonnet55DailyWord: 77, ClaudeSonnet55WeeklyWord: 97,
      ClaudeOpusQueryDailyWord: 40, ClaudeOpusQueryWeeklyWord: 44,
    });
    // The next map has them all.
    noteMetering({ ...MAP, ClaudeOpus55QueryDailyWord: 35, ClaudeOpus55QueryWeeklyWord: 41 }, T0 + 2 * MIN);
    expect(allowancesLeft("word", T0 + 3 * MIN)).toMatchObject({ ClaudeOpus55QueryDailyWord: 35, ClaudeOpus55QueryWeeklyWord: 41 });
  });

  it("goes no lower than 0", () => {
    noteMetering({ ClaudeOpus55QueryDailyWord: 1, ClaudeOpus55QueryWeeklyWord: 30 }, T0);
    noteMeteredTurn("word-opus-5.5", T0 + 1000);
    noteMeteredTurn("word-opus-5.5", T0 + 2000);
    expect(allowancesLeft("word", T0 + MIN)).toEqual({ ClaudeOpus55QueryDailyWord: 0, ClaudeOpus55QueryWeeklyWord: 28 });
  });

  it("keeps what an earlier map had of a key that a later one hasn't got", () => {
    noteMetering(MAP, T0);
    noteMetering({ DeepResearch: 100, GPT62SolQueryDaily: 40 }, T0 + MIN); // an included-scenario map
    expect(allowancesLeft("word", T0 + 2 * MIN)).toMatchObject({ ClaudeOpus55QueryDailyWord: 38 });
  });

  it("doesn't use an earlier UTC day's counts", () => {
    noteMetering(MAP, T0);
    expect(allowancesLeft("word", Date.parse("2026-12-23T23:59:59Z"))).not.toBeNull();
    expect(allowancesLeft("word", Date.parse("2026-12-24T00:00:01Z"))).toBeNull();
  });
});

// §78 F239: a map asked for as a turn ended came 2.2 s later without the turn.
describe("a count, and the proxy's own turns that ended about when it was asked for", () => {
  const OPUS = "word-opus-5.5" as const;
  const opus = (daily: number, weekly: number) => ({ ClaudeOpus55QueryDailyWord: daily, ClaudeOpus55QueryWeeklyWord: weekly });

  it.each([
    ["just before", -200],
    ["just after", 200],
    ["while its own turn ran", 20_000],
  ])("has a turn that ended %s, or hasn't: what the proxy had stays", (_, ms) => {
    for (const map of [opus(38, 44), opus(37, 43)]) {
      resetMetering();
      noteMetering(MAP, T0); // 38 and 44
      noteMeteredTurn(OPUS, T0 + MIN + ms);
      noteMetering(map, T0 + MIN);
      expect(allowancesLeft("word", T0 + 2 * MIN)).toMatchObject(opus(37, 43));
    }
  });

  it("replaces what the proxy had when those turns don't explain it", () => {
    noteMetering(MAP, T0);
    noteMeteredTurn(OPUS, T0 + MIN);
    noteMetering(opus(30, 36), T0 + MIN); // others were answered elsewhere, and the proxy's own is taken to be in the count
    expect(allowancesLeft("word", T0 + 2 * MIN)).toMatchObject(opus(30, 36));
    noteMeteredTurn(OPUS, T0 + 3 * MIN + 2_000);
    noteMetering(opus(40, 75), T0 + 3 * MIN); // the allowances started again, before that turn
    expect(allowancesLeft("word", T0 + 4 * MIN)).toMatchObject(opus(39, 74));
  });

  it("holds for the model contract's count too", () => {
    noteMetering(MAP, T0);
    noteMeteredTurn(OPUS, T0 + 11_000);
    noteAllowanceCount(OPUS, "daily", 37, T0 + 10_000); // asked before the turn ended, taken after it
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject(opus(37, 43));
    noteAllowanceCount(OPUS, "daily", 37, T0 + 12_500);
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject(opus(37, 43));
    // A turn made elsewhere, and one of the proxy's own that ended half a second before the ask, which has both.
    noteMeteredTurn(OPUS, T0 + 20_000);
    noteAllowanceCount(OPUS, "daily", 35, T0 + 20_500);
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject(opus(35, 41));
  });

  it("is of the UTC day that it was asked for on", () => {
    const nextDay = Date.parse("2026-12-24T00:00:00Z");
    noteMetering(opus(0, 30), nextDay - 100); // arrived after 00:00 UTC
    expect(allowancesLeft("word", nextDay + 5000)).toBeNull();
    noteMetering(opus(40, 30), nextDay + 6000);
    expect(allowancesLeft("word", nextDay + 7000)).toEqual(opus(40, 30));
  });

  it("doesn't replace one that was asked for later, key by key", () => {
    noteAllowanceCount(OPUS, "daily", 36, T0 + 1000);
    noteMetering(MAP, T0); // sent before the contract was asked, arrived after it
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject(opus(36, 44));
  });
});

describe("a used-up allowance the server's refusal was remembered for", () => {
  const refused = { window: "day" as const, resetsAt: new Date(Date.now() + 3_600_000), message: "used up" };

  it("is forgotten when a later map shows turns left for the day and the week", () => {
    notePriorityAccessExhausted("word-opus-5.5", refused);
    noteMetering({ ClaudeOpus55QueryDailyWord: 0, ClaudeOpus55QueryWeeklyWord: 30 });
    expect(activePriorityAccessExhaustion("word-opus-5.5")).not.toBeNull();
    noteMetering({ ClaudeOpus55QueryDailyWord: 40, ClaudeOpus55QueryWeeklyWord: 0 });
    expect(activePriorityAccessExhaustion("word-opus-5.5")).not.toBeNull();
    noteMetering({ ClaudeOpus55QueryDailyWord: 40, ClaudeOpus55QueryWeeklyWord: 30 });
    expect(activePriorityAccessExhaustion("word-opus-5.5")).toBeNull();
  });

  it("stays when it is of the `chat` backend's budgets: M365's refusal decides there", () => {
    notePriorityAccessExhausted("opus", refused);
    noteMetering({ ClaudeOpusQueryDaily: 40, ClaudeOpusQuery75: 74 });
    expect(activePriorityAccessExhaustion("opus")).not.toBeNull();
  });
});

describe("noteAllowanceCount: a count that came without a map", () => {
  const OPUS = "word-opus-5.5" as const;

  it("sets the count of its period, and moves the other one by as much as it differs from what the proxy had", () => {
    noteMetering(MAP, T0); // 38 for the day, 44 for the week
    noteMeteredTurn(OPUS, T0 + 1000); // the proxy has 37 and 43
    noteAllowanceCount(OPUS, "daily", 35, T0 + 2000); // two more were answered elsewhere
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject({
      ClaudeOpus55QueryDailyWord: 35, ClaudeOpus55QueryWeeklyWord: 41,
      ClaudeSonnet55DailyWord: 78, ClaudeSonnet55WeeklyWord: 98,
    });
  });

  it("has the turns answered before it was asked for, and not those answered after", () => {
    noteMetering(MAP, T0);
    noteMeteredTurn(OPUS, T0 + 1000);
    noteAllowanceCount(OPUS, "daily", 37, T0 + 5000);
    expect(allowancesLeft("word", T0 + 5500)).toMatchObject({ ClaudeOpus55QueryDailyWord: 37, ClaudeOpus55QueryWeeklyWord: 43 });
    noteMeteredTurn(OPUS, T0 + 6000);
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject({ ClaudeOpus55QueryDailyWord: 36, ClaudeOpus55QueryWeeklyWord: 42 });
  });

  it("is the week's when the week has fewer turns left", () => {
    noteMetering({ GPT62SolQueryDailyWord: 37, GPT62SolQueryWeeklyWord: 32 }, T0);
    noteAllowanceCount("word-gpt-6.2-sol", "weekly", 30, T0 + 1000);
    expect(allowancesLeft("word", T0 + MIN)).toEqual({ GPT62SolQueryDailyWord: 35, GPT62SolQueryWeeklyWord: 30 });
  });

  it("never leaves the other count below it: it is of the period with fewer turns left", () => {
    noteMetering(MAP, T0);
    noteAllowanceCount(OPUS, "weekly", 40, T0 + 1000);
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject({ ClaudeOpus55QueryDailyWord: 40, ClaudeOpus55QueryWeeklyWord: 40 });
  });

  it("is all that is known of its budget until a map comes", () => {
    noteAllowanceCount(OPUS, "daily", 38, T0);
    expect(allowancesLeft("word", T0 + 1000)).toEqual({ ClaudeOpus55QueryDailyWord: 38 });
    noteMetering(MAP, T0 + 2000);
    expect(allowancesLeft("word", T0 + 3000)).toMatchObject({ ClaudeOpus55QueryDailyWord: 38, ClaudeOpus55QueryWeeklyWord: 44 });
  });

  it("is ignored when it is older than what is known", () => {
    noteMetering(MAP, T0 + 2000);
    noteAllowanceCount(OPUS, "daily", 30, T0 + 1000); // asked before the map came, answered after it
    expect(allowancesLeft("word", T0 + MIN)).toMatchObject({ ClaudeOpus55QueryDailyWord: 38, ClaudeOpus55QueryWeeklyWord: 44 });
  });

  it("doesn't move the other period's count of an earlier UTC day", () => {
    noteMetering(MAP, T0);
    const nextDay = Date.parse("2026-12-24T00:05:00Z");
    noteAllowanceCount(OPUS, "daily", 40, nextDay);
    expect(allowancesLeft("word", nextDay + 1000)).toEqual({ ClaudeOpus55QueryDailyWord: 40 });
  });

  it("has a remembered refusal forgotten when it shows turns left", () => {
    const refused = { window: "day" as const, resetsAt: new Date(Date.now() + 3_600_000), message: "used up" };
    notePriorityAccessExhausted(OPUS, refused);
    noteAllowanceCount(OPUS, "daily", 0, T0);
    expect(activePriorityAccessExhaustion(OPUS)).not.toBeNull();
    noteAllowanceCount(OPUS, "daily", 3, T0 + 1000);
    expect(activePriorityAccessExhaustion(OPUS)).toBeNull();
  });
});

describe("refreshAllowances", () => {
  const OPUS = "word-opus-5.5" as const;
  const spare = () => true;
  /** Let the read that a refresh put off run, and end. */
  const settle = async () => { for (let i = 0; i < 3; i++) await new Promise((r) => setImmediate(r)); };
  /** A reading turn as session.ts sends it: its map has reached noteMetering when it resolves. */
  const reading = (map: Record<string, number> | null = MAP) => {
    let now = T0;
    const read = vi.fn(async () => { noteMetering(map, now); return map; });
    /** Ask at `at`, and return how many reading turns have gone by then. */
    const at = async (t: number, budget: Parameters<typeof refreshAllowances>[0] = OPUS) => {
      now = t;
      refreshAllowances(budget, read, t, spare);
      await settle();
      return read.mock.calls.length;
    };
    return { read, at };
  };

  it("returns before anything is sent, and sends one read at a time", async () => {
    let fail = (_: Error) => {};
    const read = vi.fn(() => new Promise<null>((_, reject) => { fail = reject; }));
    refreshAllowances(OPUS, read, T0, spare);
    expect(read).not.toHaveBeenCalled();
    await settle();
    expect(read).toHaveBeenCalledTimes(1);
    refreshAllowances(OPUS, read, T0 + 40 * MIN, spare); // the first has not ended
    await settle();
    expect(read).toHaveBeenCalledTimes(1);
    fail(new Error("the connection closed"));
    await settle();
    refreshAllowances(OPUS, read, T0 + 41 * MIN, spare);
    await settle();
    expect(read).toHaveBeenCalledTimes(2);
  });

  it("reads once on a UTC day on which no count of the budget has come, and again the next day", async () => {
    const { at } = reading();
    expect(await at(T0)).toBe(1);
    expect(await at(T0 + 31 * MIN)).toBe(1);
    expect(await at(T0 + 31 * MIN, "word-sonnet-5.5")).toBe(1); // the map had every budget's keys
    expect(await at(T0 + 10 * 60 * MIN)).toBe(1);
    expect(await at(Date.parse("2026-12-24T00:00:01Z"))).toBe(2);
  });

  it("doesn't read for an allowance whose keys no map has, on any day, and keeps the contract's count of it", async () => {
    const { at } = reading();
    for (const budget of ["excel-opus-5.5", "excel-opus", "excel-sonnet-5.5", "excel-gpt-6.2-sol", "excel-gpt-6.1-sol", "powerpoint-opus-5.5", "powerpoint-sonnet-5.5"] as const) {
      expect(await at(T0, budget), budget).toBe(0);
    }
    expect(await at(Date.parse("2026-12-24T00:00:01Z"), "excel-opus-5.5")).toBe(0);
    expect(await at(Date.parse("2026-12-24T00:00:01Z"), "powerpoint-opus-5.5")).toBe(0);
    // One of Word's budgets is still read for.
    expect(await at(Date.parse("2026-12-24T00:00:02Z"), OPUS)).toBe(1);
    // The contract's count of one period is what is known of it, less the turns answered since.
    const t = Date.parse("2026-12-24T01:00:00Z");
    noteAllowanceCount("excel-opus-5.5", "daily", 37, t);
    noteMeteredTurn("excel-opus-5.5", t + MIN);
    expect(allowancesLeft("excel", t + 2 * MIN)).toEqual({ ClaudeOpus55QueryDailyExcel: 36 });
    expect(allowancesLeft("word", t + 2 * MIN)).not.toHaveProperty("ClaudeOpus55QueryDailyExcel");
    // An allowance of PowerPoint's agent is what its contract last named: the proxy's own turns weren't seen to
    // lower it (hypotheses §85 F265). Each app has the counts of its allowances alone.
    noteAllowanceCount("powerpoint-sonnet-5.5", "daily", 80, t);
    noteMeteredTurn("powerpoint-sonnet-5.5", t + MIN);
    expect(allowancesLeft("ppt", t + 2 * MIN)).toEqual({ ClaudeSonnet55DailyPowerPoint: 80 });
    expect(allowancesLeft("excel", t + 2 * MIN)).toEqual({ ClaudeOpus55QueryDailyExcel: 36 });
  });

  it("doesn't read when a request's Chathub turn has brought the day's map", async () => {
    const { at } = reading();
    noteMetering(MAP, T0);
    expect(await at(T0 + MIN)).toBe(0);
  });

  it("isn't put off by a map without the budget's keys", async () => {
    const { at } = reading();
    noteMetering({ DeepResearch: 100, GPT62SolQueryDaily: 40 }, T0); // an included-scenario map
    expect(await at(T0 + MIN)).toBe(1);
  });

  it("doesn't read again on a day whose reading brought no key of the budget", async () => {
    const { at } = reading();
    expect(await at(T0, "word-gpt-6.2-astra")).toBe(1); // the account's map has no key of it
    expect(await at(T0 + 31 * MIN, "word-gpt-6.2-astra")).toBe(1);
    expect(await at(Date.parse("2026-12-24T00:00:01Z"), "word-gpt-6.2-astra")).toBe(2);
  });

  it("reads again 30 minutes after a read that failed", async () => {
    const failing = vi.fn(async (): Promise<null> => { throw new Error("offline"); });
    refreshAllowances(OPUS, failing, T0, spare);
    await settle();
    expect(allowancesLeft("word", T0)).toBeNull();
    const { at } = reading();
    expect(await at(T0 + 29 * MIN)).toBe(0);
    expect(await at(T0 + 30 * MIN)).toBe(1);
  });

  it("doesn't read again on a day on which a read ended without a map", async () => {
    const { at } = reading(null);
    expect(await at(T0)).toBe(1);
    expect(await at(T0 + 31 * MIN)).toBe(1);
    noteMetering(MAP, T0 + 32 * MIN); // a request's Chathub turn brought one
    noteMeteredTurn(OPUS, T0 + 33 * MIN);
    expect(await at(T0 + 5 * 60 * MIN)).toBe(1);
    expect(await at(Date.parse("2026-12-24T00:00:01Z"))).toBe(2);
  });

  it("leaves 30 minutes between two reads across 00:00 UTC too", async () => {
    const { at } = reading();
    expect(await at(Date.parse("2026-12-23T23:50:00Z"))).toBe(1);
    expect(await at(Date.parse("2026-12-24T00:00:01Z"))).toBe(1);
    expect(await at(Date.parse("2026-12-24T00:20:00Z"))).toBe(2);
  });

  it("has counts that the proxy's own turns changed confirmed after 30 minutes", async () => {
    const { at } = reading();
    noteMetering(MAP, T0);
    expect(await at(T0 + 5 * 60 * MIN)).toBe(0); // no turn since the map: nothing to confirm
    noteMeteredTurn(OPUS, T0 + 5 * 60 * MIN);
    expect(await at(T0 + 5 * 60 * MIN + 1000, "word-sonnet-5.5")).toBe(0); // another budget's turn
    expect(await at(T0 + 5 * 60 * MIN + 1000)).toBe(1);
  });

  it("takes any count of the last 30 minutes as confirmation: the map of a request's Chathub turn, or the contract's", async () => {
    const { at } = reading();
    noteMetering(MAP, T0);
    noteMeteredTurn(OPUS, T0 + MIN);
    expect(await at(T0 + 29 * MIN)).toBe(0);
    noteMetering({ ...MAP, ClaudeOpus55QueryDailyWord: 37, ClaudeOpus55QueryWeeklyWord: 43 }, T0 + 29 * MIN);
    noteMeteredTurn(OPUS, T0 + 30 * MIN);
    expect(await at(T0 + 58 * MIN)).toBe(0);
    noteAllowanceCount(OPUS, "daily", 36, T0 + 58 * MIN);
    noteMeteredTurn(OPUS, T0 + 59 * MIN);
    expect(await at(T0 + 87 * MIN)).toBe(0);
    expect(await at(T0 + 88 * MIN)).toBe(1);
  });

  it("has counts confirmed by which the model is used up", async () => {
    const { at } = reading();
    noteMetering({ ...MAP, ClaudeOpus55QueryDailyWord: 0, ClaudeSonnet55DailyWord: 0, ClaudeSonnet55WeeklyWord: 0 }, T0);
    noteMeteredTurn("word-sonnet-5.5", T0 + MIN);
    expect(await at(T0 + 29 * MIN)).toBe(0);
    expect(await at(T0 + 30 * MIN, "word-sonnet-5.5")).toBe(0); // both counts at 0 refuse nothing, and stay there
    expect(await at(T0 + 30 * MIN)).toBe(1);
  });

  it("sends nothing while the account's turn budget is low or the account is throttled, and asks the budget again a minute later", async () => {
    const read = vi.fn(async () => MAP);
    const low = vi.fn(() => false);
    refreshAllowances(OPUS, read, T0, low);
    await settle();
    refreshAllowances(OPUS, read, T0 + 59_000, low);
    await settle();
    expect(low).toHaveBeenCalledTimes(1);
    expect(read).not.toHaveBeenCalled();
    refreshAllowances(OPUS, read, T0 + 60_000, spare);
    await settle();
    expect(read).toHaveBeenCalledTimes(1);
  });
});
