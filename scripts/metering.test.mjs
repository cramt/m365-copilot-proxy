// metering.mjs's offline parts: reading the metering map, the two lines above the table, the budget
// table, the list of the other keys, the table of a model contract and what stderr says about a
// failed turn and about a chat that may be left. No M365 turns.
import { describe, expect, it } from "vitest";
import { METERED_BUDGETS } from "../packages/core/dist/index.mjs";
import { datedAt, parseOptions, selectConversations } from "./delete-conversations.mjs";
import {
  DEFAULT_TONE, allowanceOf, budgetRows, chatLeftMessage, contractRows, failureOf, formatBudgetTable, formatContract, formatHeader, formatOtherKeys, otherKeys,
  readMetering, reportOf,
} from "./metering.mjs";

// The budgets as METERED_BUDGETS lists them on 2026-11-27, so that a budget added there later doesn't
// change these tests.
const BUDGETS = {
  opus: { label: "Opus", usageKey: "opus", daily: "ClaudeOpusQueryDaily", weekly: "ClaudeOpusQuery75" },
  "sonnet-5.5": { label: "Sonnet 5.5", usageKey: "sonnet55", daily: "ClaudeSonnet55QueryDaily", weekly: "ClaudeSonnet55QueryWeekly" },
};

/** A raw `throttling.metering` map with the given allowances left. */
const raw = (allowances) =>
  Object.fromEntries(Object.entries(allowances).map(([key, n]) => [key, { remainingAllowance: n }]));

describe("readMetering", () => {
  it("maps each key to its remainingAllowance, in the order M365 sent them", () => {
    const metering = readMetering(raw({ DeepResearch: 100, ClaudeOpusQuery75: 61, ImageAnalysis: 0 }));
    expect([...metering]).toEqual([["DeepResearch", 100], ["ClaudeOpusQuery75", 61], ["ImageAnalysis", 0]]);
  });

  it("keeps an entry of another shape as JSON instead of dropping it", () => {
    const metering = readMetering({
      WithReset: { remainingAllowance: 3, resetAt: "2026-11-28T00:00:00Z" },
      Text: { remainingAllowance: "3" },
      Empty: {},
      Null: null,
      Bare: 7,
    });
    expect(Object.fromEntries(metering)).toEqual({
      WithReset: '{"remainingAllowance":3,"resetAt":"2026-11-28T00:00:00Z"}',
      Text: '{"remainingAllowance":"3"}',
      Empty: "{}",
      Null: "null",
      Bare: "7",
    });
    expect(allowanceOf({ remainingAllowance: 0 })).toBe(0);
  });

  it("is null when the turn carried no map or an empty one", () => {
    for (const none of [undefined, null, {}, [], "metering", 5]) expect(readMetering(none)).toBeNull();
  });
});

describe("budgetRows and otherKeys", () => {
  const metering = readMetering(raw({
    ImageGeneration: 100,
    ClaudeOpusQuery75: 61,
    ClaudeSonnet55QueryWeekly: 147,
    ClaudeOpusQueryDaily: 40,
    TotalTurnUsageDaily: 49,
    ClaudeOpusQuery: 100,
  }));

  it("gives one row per budget the map has, with undefined for the one key of the two it doesn't have", () => {
    expect(budgetRows(metering, BUDGETS)).toEqual([
      { label: "Opus", dailyKey: "ClaudeOpusQueryDaily", weeklyKey: "ClaudeOpusQuery75", daily: 40, weekly: 61 },
      { label: "Sonnet 5.5", dailyKey: "ClaudeSonnet55QueryDaily", weeklyKey: "ClaudeSonnet55QueryWeekly", daily: undefined, weekly: 147 },
    ]);
  });

  it("leaves out a budget with neither key in the map", () => {
    const none = readMetering(raw({ ClaudeSonnet55QueryDaily: 80, ClaudeSonnet55QueryWeekly: 150 }));
    expect(budgetRows(none, BUDGETS).map((row) => row.label)).toEqual(["Sonnet 5.5"]);
  });

  it("reads METERED_BUDGETS by default: the Word budgets of the account's own map, and no other", () => {
    const labels = (allowances) => budgetRows(readMetering(raw(allowances))).map((row) => row.label);
    const all = Object.fromEntries(Object.values(METERED_BUDGETS).flatMap((b) => [[b.daily, 1], [b.weekly, 1]]));
    expect(labels(all)).toEqual(Object.values(METERED_BUDGETS).map((b) => b.label));
    // A premium account's map on 2026-12-22 has no key of these three, and a non-premium account's has them at 0.
    const { GPT62AstraQueryDailyWord: _a, GPT62AstraQueryWeeklyWord: _b, GPT63AstraQueryDailyWord: _c, GPT63AstraQueryWeeklyWord: _d, GPT63SupernovaQueryDailyWord: _e, GPT63SupernovaQueryWeeklyWord: _f, ...premium } = all;
    expect(labels(all).filter((l) => !labels(premium).includes(l))).toEqual(["Word GPT-6.2 Astra", "Word GPT-6.3 Astra", "Word GPT-6.3 Supernova"]);
    expect(labels({ GPT63SupernovaQueryDailyWord: 0, GPT63SupernovaQueryWeeklyWord: 0 })).toEqual(["Word GPT-6.3 Supernova"]);
  });

  it("lists every key that no budget reads, sorted by key", () => {
    expect(otherKeys(metering, BUDGETS)).toEqual([
      ["ClaudeOpusQuery", 100],
      ["ImageGeneration", 100],
      ["TotalTurnUsageDaily", 49],
    ]);
  });
});

describe("formatBudgetTable", () => {
  it("prints the budgets with the allowances right-aligned, two spaces between columns", () => {
    const metering = readMetering(raw({
      ClaudeOpusQueryDaily: 40, ClaudeOpusQuery75: 61, ClaudeSonnet55QueryDaily: 80, ClaudeSonnet55QueryWeekly: 147,
    }));
    expect(formatBudgetTable(budgetRows(metering, BUDGETS)).split("\n")).toEqual([
      "Budget      Daily  Weekly  Keys (daily / weekly)",
      "Opus           40      61  ClaudeOpusQueryDaily / ClaudeOpusQuery75",
      "Sonnet 5.5     80     147  ClaudeSonnet55QueryDaily / ClaudeSonnet55QueryWeekly",
    ]);
  });

  it("prints - for a key the map doesn't have, and widens a column for a wider value", () => {
    const metering = readMetering(raw({ ClaudeOpusQueryDaily: 12345678, ClaudeSonnet55QueryWeekly: 147 }));
    expect(formatBudgetTable(budgetRows(metering, BUDGETS)).split("\n")).toEqual([
      "Budget         Daily  Weekly  Keys (daily / weekly)",
      "Opus        12345678       -  ClaudeOpusQueryDaily / ClaudeOpusQuery75",
      "Sonnet 5.5         -     147  ClaudeSonnet55QueryDaily / ClaudeSonnet55QueryWeekly",
    ]);
  });
});

describe("formatHeader", () => {
  const reading = { account: "user@contoso.com", readAt: "2026-11-28T04:11:21.641Z", tone: "Magic", scenario: "OfficeWebPaidCopilot" };

  it("names the account and the time of the reading, then the tone, the scenario and the service version", () => {
    expect(formatHeader({ ...reading, serviceVersion: "1.0.03611.67938" }).split("\n")).toEqual([
      "Chathub metering for user@contoso.com, read 2026-11-28T04:11:21.641Z",
      "from a Magic turn on OfficeWebPaidCopilot (service 1.0.03611.67938)",
    ]);
  });

  it("leaves the service version out when the turn's result names none", () => {
    expect(formatHeader({ ...reading, serviceVersion: null }).split("\n")).toEqual([
      "Chathub metering for user@contoso.com, read 2026-11-28T04:11:21.641Z",
      "from a Magic turn on OfficeWebPaidCopilot",
    ]);
  });
});

describe("formatOtherKeys", () => {
  it("lists each key, indented two spaces, then its value right-aligned four spaces after the widest key", () => {
    const entries = [["ClaudeOpusQuery", 100], ["ClaudeOpusQueryC1", 0], ["FileReference", 999], ["TotalTurnUsageDaily", 49]];
    expect(formatOtherKeys(entries).split("\n")).toEqual([
      "Other keys (no budget in METERED_BUDGETS)",
      "  ClaudeOpusQuery        100",
      "  ClaudeOpusQueryC1        0",
      "  FileReference          999",
      "  TotalTurnUsageDaily     49",
    ]);
  });

  it("widens the value column for a value printed as JSON", () => {
    expect(formatOtherKeys([["A", 5], ["Odd", "{}"]]).split("\n")).toEqual([
      "Other keys (no budget in METERED_BUDGETS)",
      "  A       5",
      "  Odd    {}",
    ]);
  });

  it("says so when there are none", () => {
    expect(formatOtherKeys([]).split("\n")).toEqual(["Other keys (no budget in METERED_BUDGETS)", "  (none)"]);
  });
});

describe("contractRows and formatContract", () => {
  // Entries as core's readOfficeAgentContract gives them: three of a picker, and two outside it.
  const entries = [
    { modelId: "sonnet-id", base: "claude-sonnet-5.5", state: "available", credits: false, budget: "sonnet-5.5", count: { period: "daily", unit: "turns", used: 2, total: 80, left: 78 } },
    { modelId: "fable-id", base: "claude-fable-5.2", state: "disabled_by_billing", reason: "billing_access_denied: not_entitled", credits: true },
    { modelId: "sol-id", base: "gpt-6.1-sol", state: "available", credits: false },
    { modelId: "Opus5", base: "claude-opus-5", state: "disabled_by_usage", reason: "opus_turn_limit", credits: false, budget: "opus", count: { period: "weekly", unit: "turns", used: 75, total: 75, left: 0 } },
    { modelId: "astra-id", state: "disabled_by_usage", reason: "credit_exhausted", credits: true, count: { period: "monthly", unit: "credits", used: 500, total: 500, left: 0 } },
  ];
  const ids = new Map([["sonnet-id", "claude-sonnet-5.5(word)"], ["fable-id", "claude-fable-5.2(word)_credit"], ["sol-id", "gpt-6.1-sol(word)"], ["Opus5", "claude-opus-5(word)"]]);

  it("gives one row per entry, in the order given: the proxy's ID, the state with its reason, the count and the budget's label", () => {
    expect(contractRows(entries, ids, BUDGETS)).toEqual([
      { model: "claude-sonnet-5.5(word)", id: "sonnet-id", state: "available", left: 78, total: 80, period: "daily", budget: "Sonnet 5.5" },
      { model: "claude-fable-5.2(word)_credit", id: "fable-id", state: "disabled_by_billing (billing_access_denied: not_entitled)", left: undefined, total: undefined, period: undefined, budget: undefined },
      { model: "gpt-6.1-sol(word)", id: "sol-id", state: "available", left: undefined, total: undefined, period: undefined, budget: undefined },
      { model: "claude-opus-5(word)", id: "Opus5", state: "disabled_by_usage (opus_turn_limit)", left: 0, total: 75, period: "weekly", budget: "Opus" },
      { model: undefined, id: "astra-id", state: "disabled_by_usage (credit_exhausted)", left: 0, total: 500, period: "monthly credits", budget: undefined },
    ]);
  });

  it("reads METERED_BUDGETS by default, and knows no proxy ID without a list", () => {
    const [row] = contractRows([{ modelId: "Opus55", state: "available", credits: false, budget: "excel-opus-5.5", count: { period: "daily", unit: "turns", used: 7, total: 40, left: 33 } }]);
    expect(row).toEqual({ model: undefined, id: "Opus55", state: "available", left: 33, total: 40, period: "daily", budget: METERED_BUDGETS["excel-opus-5.5"].label });
  });

  it("prints the rows under the app and the time of the ask, the counts right-aligned, - for what a row doesn't have", () => {
    expect(formatContract({ app: "Word", askedAt: "2026-12-22T03:16:02.118Z", rows: contractRows(entries, ids, BUDGETS) }).split("\n")).toEqual([
      "Word's model contract, asked 2026-12-22T03:16:02.118Z",
      "Model                          ID         State                                                      Left   Of  Period           Budget",
      "claude-sonnet-5.5(word)        sonnet-id  available                                                    78   80  daily            Sonnet 5.5",
      "claude-fable-5.2(word)_credit  fable-id   disabled_by_billing (billing_access_denied: not_entitled)     -    -  -                -",
      "gpt-6.1-sol(word)              sol-id     available                                                     -    -  -                -",
      "claude-opus-5(word)            Opus5      disabled_by_usage (opus_turn_limit)                           0   75  weekly           Opus",
      "-                              astra-id   disabled_by_usage (credit_exhausted)                          0  500  monthly credits  -",
    ]);
  });

  it("says so when the contract answered with no entry", () => {
    expect(formatContract({ app: "Excel", askedAt: "2026-12-27T09:00:00.000Z", rows: [] })).toBe("Excel's model contract, asked 2026-12-27T09:00:00.000Z\n(no entry)");
  });
});

describe("chatLeftMessage", () => {
  const message = chatLeftMessage(new Date("2026-12-28T11:02:11.950Z"));

  it("gives a command that takes the turn's chat, also when the history dates it in whole seconds", () => {
    const [, command] = message.match(/`node scripts\/delete-conversations\.mjs ([^`]+)`/);
    const options = parseOptions(command.split(" "));
    expect(options).toEqual({ only: ["chat"], since: Date.parse("2026-12-28T11:02:11Z"), dryRun: false, yes: false });
    const ofTurn = { conversationId: "turn", tone: DEFAULT_TONE, createTimeUtc: Date.parse("2026-12-28T11:02:11Z") };
    const before = { conversationId: "before", tone: "Magic", createTimeUtc: Date.parse("2026-12-28T11:02:10Z") };
    expect(datedAt(ofTurn)).toBeLessThan(Date.parse("2026-12-28T11:02:11.950Z"));
    expect(selectConversations({ chat: [ofTurn, before], apps: {}, others: [] }, options)).toEqual([{ name: "chat", chats: [ofTurn] }]);
  });

  it("says that the command deletes the other conversations answered since then too, and how to count them first", () => {
    expect(message).toContain("and with it every other conversation of M365 Copilot Chat that was answered since then, the user's own and those of a running proxy included.");
    expect(message).toContain("With `--dry-run` it counts them and deletes nothing.");
  });
});

describe("failureOf", () => {
  it("is null for a turn that ended Success, whatever it answered", () => {
    expect(failureOf({ result: { value: "Success" }, fullText: "pong", error: null })).toBeNull();
    expect(failureOf({ result: { value: "Success", serviceVersion: "1.0.03611.67938" }, fullText: "", error: null })).toBeNull();
  });

  it("gives the result's value, error code and message for any other result", () => {
    const result = {
      value: "OutOfCredits",
      errorCode: "TotalTurnDailyQuotaExhausted",
      message: "You've used your daily chat limit.\nPlease try again tomorrow.",
      creditScenario: "TotalTurn",
    };
    expect(failureOf({ result, error: null })).toBe(
      "OutOfCredits, TotalTurnDailyQuotaExhausted: You've used your daily chat limit. Please try again tomorrow.",
    );
    expect(failureOf({ result: { value: "Throttled" }, error: null })).toBe("Throttled");
  });

  it("gives the connection's error, with or without a result", () => {
    expect(failureOf({ result: null, error: "timeout" })).toBe("no result, timeout");
    expect(failureOf({ result: { value: "Success" }, error: "socket hang up" })).toBe("Success, socket hang up");
  });
});

describe("reportOf", () => {
  // As M365 answered the default tone on 2026-12-22, on a premium and on a non-premium account.
  const refusal = { result: { value: "InvalidRequest", errorCode: "InputTokenLimitExceeded", message: "Sorry, I wasn't able to respond to that." }, contentOrigin: "BotConnection", error: null };
  const unlicensed = { result: { value: "ForbiddenRequest", errorCode: "InvalidCopilotLicense" }, contentOrigin: "BotConnection", error: null };
  const throttled = { result: { value: "Throttled", errorCode: "PerUserThrottled" }, contentOrigin: "BotConnection", error: null };

  it("takes M365's own refusal of the default tone as the end it should have", () => {
    expect(reportOf(refusal, DEFAULT_TONE)).toBeNull();
    expect(reportOf(unlicensed, DEFAULT_TONE)).toBeNull();
  });

  it("reports a throttled turn, a broken connection, and any failure of another tone", () => {
    expect(reportOf(throttled, DEFAULT_TONE)).toBe("Throttled, PerUserThrottled");
    expect(reportOf({ result: null, contentOrigin: null, error: "timeout" }, DEFAULT_TONE)).toBe("no result, timeout");
    expect(reportOf(unlicensed, "Magic")).toBe("ForbiddenRequest, InvalidCopilotLicense");
    expect(reportOf({ result: { value: "Success" }, contentOrigin: "DeepLeo", error: null }, "Magic")).toBeNull();
  });
});
