import { describe, it, expect, afterEach } from "vitest";
import {
  activePriorityAccessExhaustion,
  couldBePriorityAccessPrefix,
  DAILY_TURN_LIMIT_KEY,
  exhaustionOfAllowance,
  METERED_BUDGETS,
  notePriorityAccessExhausted,
  meteredAllowance,
  parseMetering,
  parsePriorityAccessExhaustion,
  priorityAccessExhaustionOf,
  resetPriorityAccessState,
  secondsUntilReset,
} from "./priority-access.js";

// Wednesday 2026-09-16T22:30:00Z — mid-week, late in the UTC day, so a naive
// local-time implementation would compute the wrong reset.
const WED = new Date("2026-09-16T22:30:00Z");

const DAILY =
  "You've used your available priority access to the Opus model for today. You can choose another available model or wait until tomorrow to use the Opus model again.";
const WEEKLY =
  "You've used your available priority access to the Opus model for the week. You can choose another available model or wait until Monday to use the Opus model again.";

describe("parsePriorityAccessExhaustion", () => {
  it("detects the daily cap and names the model", () => {
    const r = parsePriorityAccessExhaustion(DAILY, WED)!;
    expect(r.window).toBe("day");
    expect(r.model).toBe("Opus");
  });

  it("detects the weekly cap", () => {
    expect(parsePriorityAccessExhaustion(WEEKLY, WED)!.window).toBe("week");
  });

  it("resets the daily budget at the next midnight UTC", () => {
    const r = parsePriorityAccessExhaustion(DAILY, WED)!;
    expect(r.resetsAt.toISOString()).toBe("2026-09-17T00:00:00.000Z");
  });

  it("resets the weekly budget at the next Monday midnight UTC", () => {
    const r = parsePriorityAccessExhaustion(WEEKLY, WED)!;
    expect(r.resetsAt.toISOString()).toBe("2026-09-21T00:00:00.000Z");
    expect(r.resetsAt.getUTCDay()).toBe(1);
  });

  it("rolls a Monday-hit weekly cap to the NEXT Monday, not today", () => {
    const mon = new Date("2026-09-21T09:00:00Z"); // a Monday
    const r = parsePriorityAccessExhaustion(WEEKLY, mon)!;
    expect(r.resetsAt.toISOString()).toBe("2026-09-28T00:00:00.000Z");
  });

  it("handles a Sunday weekly cap (next day is Monday)", () => {
    const sun = new Date("2026-09-20T23:00:00Z");
    expect(parsePriorityAccessExhaustion(WEEKLY, sun)!.resetsAt.toISOString())
      .toBe("2026-09-21T00:00:00.000Z");
  });

  it("does not fire on ordinary content, including prose about rate limits", () => {
    expect(parsePriorityAccessExhaustion("The hostname is web-prod-01.")).toBeNull();
    expect(parsePriorityAccessExhaustion("This API is rate limited; wait until tomorrow and retry.")).toBeNull();
    expect(parsePriorityAccessExhaustion("Priority access to premium models is a licensing concept.")).toBeNull();
    expect(parsePriorityAccessExhaustion("")).toBeNull();
    expect(parsePriorityAccessExhaustion(null)).toBeNull();
  });

  it("tolerates wording drift (no model named, 'used up all of your')", () => {
    const r = parsePriorityAccessExhaustion(
      "You have used up all of your priority access for this week.",
      WED,
    )!;
    expect(r.window).toBe("week");
    expect(r.model).toBeUndefined();
  });

  it("finds the refusal even when it trails other text", () => {
    expect(parsePriorityAccessExhaustion(`Sorry — ${DAILY}`, WED)!.window).toBe("day");
  });
});

describe("secondsUntilReset", () => {
  it("counts down to the reset and never returns zero", () => {
    const r = parsePriorityAccessExhaustion(DAILY, WED)!;
    expect(secondsUntilReset(r, WED)).toBe(90 * 60); // 22:30Z → 00:00Z
    expect(secondsUntilReset(r, new Date("2026-09-17T00:00:00Z"))).toBe(1);
  });
});

describe("couldBePriorityAccessPrefix (stream-head gate)", () => {
  it("holds while the head is still a viable prefix of the refusal", () => {
    for (const head of ["", "You", "You'", "You've used", "You've used your available"]) {
      expect(couldBePriorityAccessPrefix(head), head).toBe(true);
    }
  });

  it("holds through M365's curly apostrophe", () => {
    expect(couldBePriorityAccessPrefix("You\u2019ve used your available")).toBe(true);
  });

  it("releases as soon as the head diverges", () => {
    for (const head of ["pong", "You should run npm install", "You've got mail", "The hostname is"]) {
      expect(couldBePriorityAccessPrefix(head), head).toBe(false);
    }
  });

  it("stays held once the full refusal opener has matched", () => {
    expect(couldBePriorityAccessPrefix(DAILY)).toBe(true);
    expect(couldBePriorityAccessPrefix(WEEKLY)).toBe(true);
  });
});

// The final item's throttling block of a paid-scenario Opus turn, verbatim
// (2026-10-05 00:01Z, the first Opus 5.5 turn after the weekly reset; §24 F55).
const METERING = {
  DeepResearch: { remainingAllowance: 100 },
  ClaudeOpusQuery: { remainingAllowance: 100 },
  ClaudeOpusQuery75: { remainingAllowance: 74 },
  ClaudeOpusQueryDev: { remainingAllowance: 5 },
  ClaudeOpusQueryC1: { remainingAllowance: 0 },
  ClaudeOpusQueryDaily: { remainingAllowance: 39 },
  ClaudeOpusQueryHourlyDev: { remainingAllowance: 2 },
  ClaudeOpusQueryWeeklyWord: { remainingAllowance: 75 },
  ClaudeOpusQueryDailyWord: { remainingAllowance: 40 },
};

describe("parseMetering / meteredAllowance", () => {
  it("flattens the metering map and picks out the Opus daily and weekly allowances", () => {
    const m = parseMetering(METERING)!;
    expect(m.ClaudeOpusQuery75).toBe(74);
    expect(m.DeepResearch).toBe(100);
    expect(meteredAllowance(m, "opus")).toEqual({ daily: 39, weekly: 74 });
  });

  it("picks out Sonnet 5.5's allowances, apart from Opus's (§26)", () => {
    // Read off a Sonnet 5.5 turn on 2026-10-06, after its first turn of the week.
    const m = parseMetering({
      ...METERING,
      ClaudeSonnet55QueryDaily: { remainingAllowance: 79 },
      ClaudeSonnet55QueryWeekly: { remainingAllowance: 149 },
    })!;
    expect(meteredAllowance(m, "sonnet-5.5")).toEqual({ daily: 79, weekly: 149 });
    expect(meteredAllowance(m, "opus")).toEqual({ daily: 39, weekly: 74 });
    expect(meteredAllowance(parseMetering(METERING), "sonnet-5.5")).toBeNull();
  });

  it("picks out GPT-6.1 Sol's and GPT-6.2 Sol's allowances apart, not their …Word keys (§27 F67, §45 F121)", () => {
    // A premium account's paid-scenario map on 2026-11-28, GPT-6.1 Sol's daily key lowered to tell them apart.
    const m = parseMetering({
      ...METERING,
      GPT61SolQueryDaily: { remainingAllowance: 38 },
      GPT61SolQueryDailyWord: { remainingAllowance: 40 },
      GPT61SolQueryWeekly: { remainingAllowance: 75 },
      GPT61SolQueryWeeklyWord: { remainingAllowance: 75 },
      GPT62SolQueryDaily: { remainingAllowance: 40 },
      GPT62SolQueryDailyWord: { remainingAllowance: 40 },
      GPT62SolQueryWeekly: { remainingAllowance: 72 },
      GPT62SolQueryWeeklyWord: { remainingAllowance: 75 },
    })!;
    expect(meteredAllowance(m, "gpt-6.1-sol")).toEqual({ daily: 38, weekly: 75 });
    expect(meteredAllowance(m, "gpt-6.2-sol")).toEqual({ daily: 40, weekly: 72 });
    expect(meteredAllowance(m, "opus")).toEqual({ daily: 39, weekly: 74 });
    expect(meteredAllowance(parseMetering(METERING), "gpt-6.1-sol")).toBeNull();
    expect(meteredAllowance(parseMetering(METERING), "gpt-6.2-sol")).toBeNull();
  });

  it("reads GPT-6.3 Astra's allowances where the map has them, and none where it hasn't (§70 F196)", () => {
    // A non-premium account's map on 2026-12-14 carried both keys at 0; a premium account's had neither.
    const m = parseMetering({
      ...METERING,
      GPT63AstraQueryDaily: { remainingAllowance: 0 },
      GPT63AstraQueryWeekly: { remainingAllowance: 0 },
    })!;
    expect(meteredAllowance(m, "gpt-6.3-astra")).toEqual({ daily: 0, weekly: 0 });
    expect(meteredAllowance(m, "opus")).toEqual({ daily: 39, weekly: 74 });
    expect(meteredAllowance(parseMetering(METERING), "gpt-6.3-astra")).toBeNull();
  });

  it("picks out the allowances of Word's agent, each apart from the `chat` backend's of the same model (§78 F229)", () => {
    // The `…Word` keys of a premium account's map on 2026-12-22.
    const m = parseMetering(Object.fromEntries(Object.entries({
      ClaudeOpusQueryDaily: 40, ClaudeOpusQuery75: 74,
      ClaudeOpus55QueryDailyWord: 38, ClaudeOpus55QueryWeeklyWord: 44,
      ClaudeOpusQueryDailyWord: 40, ClaudeOpusQueryWeeklyWord: 44,
      ClaudeSonnet55DailyWord: 78, ClaudeSonnet55WeeklyWord: 98,
      GPT61SolQueryDailyWord: 40, GPT61SolQueryWeeklyWord: 73,
      GPT62SolQueryDailyWord: 37, GPT62SolQueryWeeklyWord: 32,
    }).map(([k, n]) => [k, { remainingAllowance: n }])))!;
    expect(meteredAllowance(m, "opus")).toEqual({ daily: 40, weekly: 74 });
    expect(meteredAllowance(m, "word-opus-5.5")).toEqual({ daily: 38, weekly: 44 });
    expect(meteredAllowance(m, "word-opus")).toEqual({ daily: 40, weekly: 44 });
    expect(meteredAllowance(m, "word-sonnet-5.5")).toEqual({ daily: 78, weekly: 98 });
    expect(meteredAllowance(m, "word-gpt-6.1-sol")).toEqual({ daily: 40, weekly: 73 });
    expect(meteredAllowance(m, "word-gpt-6.2-sol")).toEqual({ daily: 37, weekly: 32 });
    // The keys that only some accounts' maps have.
    for (const b of ["word-gpt-6.2-astra", "word-gpt-6.3-astra", "word-gpt-6.3-supernova"] as const) expect(meteredAllowance(m, b), b).toBeNull();
    const other = { GPT62AstraQueryDailyWord: 0, GPT62AstraQueryWeeklyWord: 0, GPT63AstraQueryDailyWord: 0, GPT63AstraQueryWeeklyWord: 0, GPT63SupernovaQueryDailyWord: 0, GPT63SupernovaQueryWeeklyWord: 0 };
    for (const b of ["word-gpt-6.2-astra", "word-gpt-6.3-astra", "word-gpt-6.3-supernova"] as const) expect(meteredAllowance(other, b), b).toEqual({ daily: 0, weekly: 0 });
  });

  it("gives every budget keys and a usage name of its own", () => {
    const all = Object.values(METERED_BUDGETS);
    expect(new Set(all.flatMap((b) => [b.daily, b.weekly])).size).toBe(all.length * 2);
    expect(new Set(all.map((b) => b.usageKey)).size).toBe(all.length);
    expect(new Set(all.map((b) => b.label)).size).toBe(all.length);
    // The `…Word` keys, and no other, belong to Word's agent.
    for (const b of all) expect([b.daily, b.weekly].every((k) => k.endsWith("Word")), b.label).toBe(b.app === "word");
    // The same for the `…PowerPoint` keys and PowerPoint's agent, which has two allowances.
    for (const b of all) expect([b.daily, b.weekly].every((k) => k.endsWith("PowerPoint")), b.label).toBe(b.app === "ppt");
    expect(all.filter((b) => b.app === "ppt").map((b) => b.usageKey).sort()).toEqual(["powerpoint_opus55", "powerpoint_sonnet55"]);
  });

  it("returns null when there is nothing to read (included scenario: no metering)", () => {
    expect(parseMetering(undefined)).toBeNull();
    expect(parseMetering({})).toBeNull();
    expect(parseMetering({ X: { remainingAllowance: "3" } })).toBeNull();
    expect(meteredAllowance(null, "opus")).toBeNull();
    expect(meteredAllowance({ DeepResearch: 100 }, "opus")).toBeNull();
  });
});

describe("exhaustionOfAllowance (a budget's two counts)", () => {
  it("is used up for the day or for the week when that count alone is 0", () => {
    expect(exhaustionOfAllowance("word-opus-5.5", { daily: 0, weekly: 12 }, WED)).toMatchObject({ window: "day", resetsAt: new Date("2026-09-17T00:00:00.000Z") });
    expect(exhaustionOfAllowance("word-opus-5.5", { daily: 40, weekly: 0 }, WED)).toMatchObject({ window: "week", resetsAt: new Date("2026-09-21T00:00:00.000Z") });
    expect(exhaustionOfAllowance("word-opus-5.5", { daily: 0, weekly: 12 }, WED)!.message).toContain("ClaudeOpus55QueryDailyWord is 0");
  });

  it("says nothing when turns are left, or when both are 0", () => {
    // Both at 0 is an account without an allowance of the model, or one that uses up both at once: the server says which.
    for (const left of [{ daily: 3, weekly: 12 }, { daily: 3 }, { weekly: 12 }, { daily: 0, weekly: 0 }, {}, null]) {
      expect(exhaustionOfAllowance("word-opus-5.5", left, WED), JSON.stringify(left)).toBeNull();
      expect(exhaustionOfAllowance("excel-opus-5.5", left, WED), JSON.stringify(left)).toBeNull();
      expect(exhaustionOfAllowance("powerpoint-opus-5.5", left, WED), JSON.stringify(left)).toBeNull();
    }
  });

  it("is used up by the one count that is known of an Office app's budget: the count of the model contract", () => {
    // The contract has the count of the period with fewer turns left, and without a map nothing has the other
    // (docs/hypotheses.md §78 F239, §82 F250).
    for (const budget of ["word-opus-5.5", "excel-opus-5.5", "powerpoint-opus-5.5", "powerpoint-sonnet-5.5"] as const) {
      expect(exhaustionOfAllowance(budget, { daily: 0 }, WED), budget).toMatchObject({ window: "day", resetsAt: new Date("2026-09-17T00:00:00.000Z") });
      expect(exhaustionOfAllowance(budget, { weekly: 0 }, WED), budget).toMatchObject({ window: "week", resetsAt: new Date("2026-09-21T00:00:00.000Z") });
      expect(exhaustionOfAllowance(budget, { daily: 0, weekly: 12 }, WED), budget).toMatchObject({ window: "day" });
    }
    expect(exhaustionOfAllowance("excel-opus", { daily: 0 }, WED)!.message).toBe("no turn is left for the day (the model contract's count of Excel Opus 5, less the proxy's turns since, is 0)");
    expect(exhaustionOfAllowance("word-opus", { weekly: 0 }, WED)!.message).toBe("no turn is left for the week (the model contract's count of Word Opus 5, 4.8, less the proxy's turns since, is 0)");
    // PowerPoint's allowances: the proxy's own turns weren't seen to lower the contract's count, and the message doesn't say that they did.
    expect(exhaustionOfAllowance("powerpoint-sonnet-5.5", { daily: 0 }, WED)!.message).toBe("no turn is left for the day (the model contract's count of PowerPoint Sonnet 5.5 is 0)");
  });

  it("says nothing by one count alone of a budget of the `chat` backend", () => {
    for (const left of [{ daily: 0 }, { weekly: 0 }]) expect(exhaustionOfAllowance("opus", left, WED), JSON.stringify(left)).toBeNull();
    expect(exhaustionOfAllowance("opus", { daily: 0, weekly: 12 }, WED)).toMatchObject({ window: "day" });
  });
});

describe("priorityAccessExhaustionOf (result + text)", () => {
  it("reads the OutOfCredits result's message", () => {
    const r = priorityAccessExhaustionOf({ value: "OutOfCredits", message: WEEKLY }, "", WED)!;
    expect(r.window).toBe("week");
    expect(r.resetsAt.toISOString()).toBe("2026-09-21T00:00:00.000Z");
  });

  it("trusts OutOfCredits even if the refusal is ever reworded", () => {
    const r = priorityAccessExhaustionOf({ value: "OutOfCredits", message: "Opus is unavailable until tomorrow." }, "", WED)!;
    expect(r.window).toBe("day");
    expect(r.resetsAt.toISOString()).toBe("2026-09-17T00:00:00.000Z");
    expect(priorityAccessExhaustionOf({ value: "OutOfCredits", message: "back on Monday" }, "", WED)!.window).toBe("week");
  });

  it("still catches the text alone, and ignores ordinary turns", () => {
    expect(priorityAccessExhaustionOf({ value: "Success" }, DAILY, WED)!.window).toBe("day");
    expect(priorityAccessExhaustionOf({ value: "Success" }, "Done.", WED)).toBeNull();
    expect(priorityAccessExhaustionOf(null, null, WED)).toBeNull();
  });
});

describe("remembering an exhaustion until its reset", () => {
  afterEach(() => resetPriorityAccessState());

  it("is active until the reset, then forgotten", () => {
    const e = parsePriorityAccessExhaustion(DAILY, WED)!;
    notePriorityAccessExhausted("opus", e, WED);
    expect(activePriorityAccessExhaustion("opus", new Date("2026-09-16T23:59:00Z"))).toBe(e);
    expect(activePriorityAccessExhaustion("opus", new Date("2026-09-17T00:00:01Z"))).toBeNull();
  });

  it("keeps the later reset when the weekly wall follows the daily one", () => {
    const day = parsePriorityAccessExhaustion(DAILY, WED)!;
    const week = parsePriorityAccessExhaustion(WEEKLY, WED)!;
    notePriorityAccessExhausted("opus", week, WED);
    notePriorityAccessExhausted("opus", day, WED);
    expect(activePriorityAccessExhaustion("opus", new Date("2026-09-18T00:00:00Z"))?.window).toBe("week");
  });

  it("keeps each budget's wall to itself — Opus running out says nothing about Sonnet 5.5", () => {
    const e = parsePriorityAccessExhaustion(DAILY, WED)!;
    notePriorityAccessExhausted("opus", e, WED);
    expect(activePriorityAccessExhaustion("sonnet-5.5", WED)).toBeNull();
    expect(activePriorityAccessExhaustion("gpt-6-sol", WED)).toBeNull();
    notePriorityAccessExhausted("gpt-6-sol", e, WED);
    expect(activePriorityAccessExhaustion("gpt-6-sol", WED)).toBe(e);
  });
});

describe("the account's daily turn limit (TotalTurnDailyQuotaExhausted, §7)", () => {
  const LIMIT = "You\u2019ve used your daily chat limit. Please try again tomorrow.";
  const RESULT = { value: "OutOfCredits", message: LIMIT, errorCode: "TotalTurnDailyQuotaExhausted", creditScenario: "TotalTurn" };
  afterEach(() => resetPriorityAccessState());

  it("is account-scoped and resets at the next midnight UTC", () => {
    const r = priorityAccessExhaustionOf(RESULT, LIMIT, WED)!;
    expect(r.scope).toBe("account");
    expect(r.window).toBe("day");
    expect(r.resetsAt.toISOString()).toBe("2026-09-17T00:00:00.000Z");
  });

  it("goes by the error code, and by the text when the result is missing", () => {
    expect(priorityAccessExhaustionOf({ ...RESULT, message: "reworded" }, "", WED)!.scope).toBe("account");
    expect(priorityAccessExhaustionOf(null, LIMIT, WED)!.scope).toBe("account");
  });

  it("reads the text alone only on a turn that didn't succeed", () => {
    const answer = `That message means: ${LIMIT} It resets at 00:00 UTC.`;
    expect(priorityAccessExhaustionOf({ value: "Success", message: answer }, answer, WED)).toBeNull();
    expect(priorityAccessExhaustionOf({ value: "InternalError" }, LIMIT, WED)!.scope).toBe("account");
  });

  it("leaves a model's priority-access cap model-scoped", () => {
    expect(priorityAccessExhaustionOf({ value: "OutOfCredits", message: DAILY }, "", WED)!.scope).toBeUndefined();
  });

  it("holds the stream head while it could still be the refusal", () => {
    expect(couldBePriorityAccessPrefix("You\u2019ve used your da")).toBe(true);
    expect(couldBePriorityAccessPrefix("You\u2019ve used your daily chat limit.")).toBe(true);
  });

  it("is remembered under the account key", () => {
    notePriorityAccessExhausted(DAILY_TURN_LIMIT_KEY, priorityAccessExhaustionOf(RESULT, "", WED)!, WED);
    expect(activePriorityAccessExhaustion(DAILY_TURN_LIMIT_KEY, WED)?.scope).toBe("account");
  });
});
