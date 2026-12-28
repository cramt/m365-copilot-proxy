import { describe, expect, it, afterEach, vi } from "vitest";
import {
  AGENT_CLAUDE_TONES,
  AGENTLESS_TOOL_TONES,
  getAvailableModels,
  getScenarioForModel,
  getScenarioForTone,
  getStreamHubScenario,
  getToneForModel,
  getTransport,
  getTransportForModel,
  getTurnRouting,
  INCLUDED_SCENARIO_MODELS,
  isIncludedOpusModel,
  meteredBudgetOf,
  PRIORITY_ACCESS_FALLBACK_ENV,
  isSonnet5Model,
  isSonnet55Model,
  isAgentRouteAlive,
  isPremiumOnlyModel,
  noteAgentRouteAlive,
  noteAgentRouteDead,
  PAID_SCENARIO_TONES,
  PREMIUM_ONLY_AGENT_TONES,
  requestUsesAgent,
  resetAgentRoutes,
  STREAMHUB_MODELS,
  thinkingLevelFor,
  thinkingLevelsForModel,
  toneUsesToolAgent,
  toolRequestUsesAgent,
} from "./copilot.js";
import { priorityAccessFallbackModel } from "./backends.js";

const INCLUDED = { scenario: "OfficeWebIncludedCopilot", licenseType: "Starter" };
const PAID = { scenario: "OfficeWebPaidCopilot", licenseType: "Premium" };

describe("Sonnet routing — one tone, two models", () => {
  // `Claude_Sonnet` is Sonnet 4.6 on the included scenario and Sonnet 5.5 on
  // the paid one; `Claude_Sonnet_5` is Sonnet 5 on the paid one and Sonnet 4.6
  // on the included one (tone-probe 2026-10-06), so the model ID has to pick.
  afterEach(() => {
    delete process.env.M365_SCENARIO;
  });

  it("sends claude-sonnet-5.5 to the shared tone under the paid scenario", () => {
    expect(getToneForModel("claude-sonnet-5.5")).toBe("Claude_Sonnet");
    expect(getScenarioForModel("claude-sonnet-5.5")).toEqual(PAID);
    expect(getAvailableModels()).toContain("claude-sonnet-5.5");
  });

  it("sends claude-sonnet-5 to its own tone, which is paid", () => {
    expect(getToneForModel("claude-sonnet-5")).toBe("Claude_Sonnet_5");
    expect(getScenarioForModel("claude-sonnet-5")).toEqual(PAID);
    expect(getScenarioForTone("Claude_Sonnet_5")).toEqual(PAID);
    expect(getAvailableModels()).toContain("claude-sonnet-5");
  });

  it("keeps every other Sonnet ID on the included scenario (Sonnet 4.6)", () => {
    for (const id of ["claude", "claude-sonnet", "claude-sonnet-4.5", "claude-sonnet-4.6"]) {
      expect(getToneForModel(id)).toBe("Claude_Sonnet");
      expect(getScenarioForModel(id)).toEqual(INCLUDED);
    }
  });

  it("does NOT move the Claude_Sonnet tone itself onto the paid scenario", () => {
    // That would silently turn `claude-sonnet` into Sonnet 5.5 as well.
    expect(getScenarioForTone("Claude_Sonnet")).toEqual(INCLUDED);
  });

  it("routes unmapped Sonnet 5.5 strings a client may send to Sonnet 5.5, not 4.6 or 5", () => {
    for (const id of ["claude-sonnet-5.5[1m]", "claude-sonnet-5-5-20261001", "Claude-Sonnet-5.5", "claude-sonnet-5_5"]) {
      expect(getToneForModel(id)).toBe("Claude_Sonnet");
      expect(isSonnet55Model(id)).toBe(true);
      expect(isSonnet5Model(id)).toBe(false);
      expect(getScenarioForModel(id)).toEqual(PAID);
    }
  });

  it("sends claude-sonnet-5.6 and the strings a client may send for it to the paid Claude_Sonnet, not 4.6 or 5 (§80)", () => {
    // Since 2026-12-22 the paid scenario's Claude_Sonnet self-IDs as Sonnet 5.6 on some premium accounts (§80 F246).
    for (const id of ["claude-sonnet-5.6", "claude-sonnet-5.6[1m]", "claude-sonnet-5-6-20261222", "Claude-Sonnet-5.6"]) {
      expect(getToneForModel(id)).toBe("Claude_Sonnet");
      expect(isSonnet55Model(id)).toBe(true);
      expect(isSonnet5Model(id)).toBe(false);
      expect(getScenarioForModel(id)).toEqual(PAID);
    }
    expect(getAvailableModels()).toContain("claude-sonnet-5.6");
  });

  it("routes unmapped Sonnet 5 strings a client may send to Sonnet 5, not 4.6 or 5.5", () => {
    for (const id of ["claude-sonnet-5[1m]", "claude-sonnet-5-20260115", "Claude-Sonnet-5"]) {
      expect(getToneForModel(id)).toBe("Claude_Sonnet_5");
      expect(isSonnet5Model(id)).toBe(true);
      expect(isSonnet55Model(id)).toBe(false);
      expect(getScenarioForModel(id)).toEqual(PAID);
    }
  });

  it("does not mistake older Sonnet names for Sonnet 5 or 5.5", () => {
    for (const id of ["claude-sonnet-4-5-20250929", "claude-3-5-sonnet", "claude-sonnet-4.5", "claude-sonnet-50", "claude-sonnet-5.50", "claude-sonnet-5.1"]) {
      expect(isSonnet5Model(id)).toBe(false);
      expect(isSonnet55Model(id)).toBe(false);
      expect(getScenarioForModel(id)).toEqual(INCLUDED);
    }
  });

  it("never treats a non-Sonnet tone as Sonnet 5 or 5.5, whatever the string says", () => {
    expect(isSonnet5Model("claude-opus-5")).toBe(false);
    expect(isSonnet5Model("gpt-sonnet-5")).toBe(false); // resolves to magic, not a Claude tone
    expect(isSonnet55Model("gpt-sonnet-5.5")).toBe(false);
  });

  it("still derives the paid scenario from the tone for Opus and GPT-6", () => {
    expect(getScenarioForModel("claude-opus")).toEqual(PAID);
    expect(getScenarioForModel("claude-opus-5[1m]")).toEqual(PAID);
    expect(getScenarioForModel("gpt-6-think-deeper")).toEqual(PAID);
    expect(getScenarioForModel("gpt-5.5-think-deeper")).toEqual(INCLUDED);
  });

  it("lets the env override win for model routing too", () => {
    process.env.M365_SCENARIO = "SomeOtherScenario";
    expect(getScenarioForModel("claude-sonnet").scenario).toBe("SomeOtherScenario");
    expect(getScenarioForModel("claude-sonnet-5").scenario).toBe("SomeOtherScenario");
    expect(getScenarioForModel("claude-sonnet-5.5").scenario).toBe("SomeOtherScenario");
  });
});

describe("GPT-5.6 model routing", () => {
  it("maps the advertised model ID to the live-validated reasoning tone", () => {
    expect(getToneForModel("gpt-5.6-think-deeper")).toBe("Gpt_5_6_Reasoning");
    expect(getAvailableModels()).toContain("gpt-5.6-think-deeper");
  });

  it("maps both chat IDs to Gpt_5_6_Chat, mirroring the GPT-5.5 naming", () => {
    // The web client calls this one "GPT 5.6 Quick response", so `-quick` is
    // the alias a user reaches for; bare `gpt-5.6` follows `gpt-5.5`.
    expect(getToneForModel("gpt-5.6")).toBe("Gpt_5_6_Chat");
    expect(getToneForModel("gpt-5.6-quick")).toBe("Gpt_5_6_Chat");
    expect(getAvailableModels()).toContain("gpt-5.6");
    expect(getAvailableModels()).toContain("gpt-5.6-quick");
  });

  it("requests NO paid scenario for the chat tone — it serves on the included one", () => {
    // It was entitlement-gated (BotConnection on included, DeepLeo on paid),
    // which §12.15 misread as a dead route. The gate has since lifted, so
    // asking for the paid scenario here would be a bypass attempt, not a fix.
    expect(getScenarioForTone("Gpt_5_6_Chat")).toEqual({
      scenario: "OfficeWebIncludedCopilot",
      licenseType: "Starter",
    });
  });
});

describe("GPT-6 routing", () => {
  it("maps the advertised model ID to the reasoning tone", () => {
    expect(getToneForModel("gpt-6-think-deeper")).toBe("Gpt_6_Reasoning");
    expect(getAvailableModels()).toContain("gpt-6-think-deeper");
  });

  it("advertises no chat variant — Gpt_6_Chat is rejected by the validator", () => {
    // A rejected tone must never be reachable: it errors the whole turn rather
    // than degrading to prose, so shipping an ID that resolves to it would be a
    // model that can only ever fail.
    const advertisedTones = getAvailableModels().map(getToneForModel);
    expect(advertisedTones).not.toContain("Gpt_6_Chat");
  });
});

describe("which tool requests carry the tool agent", () => {
  const usesAgent = (model: string) => toneUsesToolAgent(getToneForModel(model));

  it("keeps GPT-6 off the agent — it was a dead route with it attached (#41)", () => {
    expect(AGENTLESS_TOOL_TONES.has("Gpt_6_Reasoning")).toBe(true);
    expect(usesAgent("gpt-6-think-deeper")).toBe(false);
  });

  it("keeps every Claude model but Opus off the agent, mapped or not", () => {
    for (const id of ["claude", "claude-sonnet", "claude-sonnet-5", "claude-sonnet-5.5", "claude-sonnet-5[1m]", "claude-sonnet-think-deeper", "claude-haiku-9"]) {
      expect(usesAgent(id)).toBe(false);
    }
  });

  it("gives both Opus models the agent — agent-less, Opus 4.8 works in its own sandbox (§24, §36)", () => {
    expect(AGENT_CLAUDE_TONES.has("Claude_Opus")).toBe(true);
    for (const id of ["claude-opus", "claude-opus-5", "claude-opus-5.5", "claude-opus-4.8", "claude-opus-4.5", "claude-opus-5[1m]", "claude-opus-4-8-20261001"]) {
      expect(usesAgent(id)).toBe(true);
    }
  });

  it("still gives the GPT-5.x and default models the agent — they won't act without it", () => {
    for (const id of ["m365-copilot", "quick", "think-deeper", "gpt-5.2", "gpt-5.4", "gpt-5.5", "gpt-5.5-think-deeper", "gpt-5.6", "gpt-5.6-think-deeper"]) {
      expect(usesAgent(id)).toBe(true);
    }
  });
});

describe("GPT-6 Sol routing (#23)", () => {
  afterEach(() => {
    resetAgentRoutes();
    delete process.env.M365_FORCE_AGENT;
  });

  it("maps gpt-6-sol to Gpt_6_Sol_Reasoning on the INCLUDED scenario", () => {
    expect(getToneForModel("gpt-6-sol")).toBe("Gpt_6_Sol_Reasoning");
    expect(getAvailableModels()).toContain("gpt-6-sol");
    expect(PAID_SCENARIO_TONES.has("Gpt_6_Sol_Reasoning")).toBe(false);
    expect(getScenarioForModel("gpt-6-sol")).toEqual(INCLUDED);
  });

  it("doesn't advertise Gpt_6_Sol_Chat — it serves the GPT-5 chat model", () => {
    expect(getAvailableModels().map(getToneForModel)).not.toContain("Gpt_6_Sol_Chat");
  });

  it("tries the agent first: it serves with it on a premium account", () => {
    expect(PREMIUM_ONLY_AGENT_TONES.has("Gpt_6_Sol_Reasoning")).toBe(true);
    expect(toneUsesToolAgent("Gpt_6_Sol_Reasoning")).toBe(true);
  });

  it("goes agent-less once the account's agent route proved dead, and only for that tone", () => {
    noteAgentRouteDead("Gpt_6_Sol_Reasoning");
    expect(toneUsesToolAgent("Gpt_6_Sol_Reasoning")).toBe(false);
    expect(toneUsesToolAgent("Gpt_5_5_Reasoning")).toBe(true);
    resetAgentRoutes();
    expect(toneUsesToolAgent("Gpt_6_Sol_Reasoning")).toBe(true);
  });

  it("won't mark a route dead once it has answered — a later InternalError is a transient", () => {
    // A premium account produced the dead route's exact wire state mid-conversation (§23).
    noteAgentRouteAlive("Gpt_6_Sol_Reasoning");
    expect(isAgentRouteAlive("Gpt_6_Sol_Reasoning")).toBe(true);
    expect(noteAgentRouteDead("Gpt_6_Sol_Reasoning")).toBe(false);
    expect(toneUsesToolAgent("Gpt_6_Sol_Reasoning")).toBe(true);
    resetAgentRoutes();
    expect(isAgentRouteAlive("Gpt_6_Sol_Reasoning")).toBe(false);
    expect(noteAgentRouteDead("Gpt_6_Sol_Reasoning")).toBe(true);
  });

  it("lets M365_FORCE_AGENT=1 / =0 override the rule either way", () => {
    noteAgentRouteDead("Gpt_6_Sol_Reasoning");
    process.env.M365_FORCE_AGENT = "1";
    expect(toolRequestUsesAgent("Gpt_6_Sol_Reasoning")).toBe(true);
    expect(toolRequestUsesAgent("Claude_Sonnet")).toBe(true);
    process.env.M365_FORCE_AGENT = "0";
    expect(toolRequestUsesAgent("Gpt_5_5_Reasoning")).toBe(false);
    delete process.env.M365_FORCE_AGENT;
    expect(toolRequestUsesAgent("Gpt_5_5_Reasoning")).toBe(true);
    expect(toolRequestUsesAgent("Gpt_6_Sol_Reasoning")).toBe(false);
  });

  it("reads M365_FORCE_AGENT's on/off spellings, and leaves anything else to the per-tone rule (#197)", () => {
    try {
      for (const value of ["1", "true", "on", "yes"]) {
        process.env.M365_FORCE_AGENT = value;
        expect(toolRequestUsesAgent("Claude_Sonnet")).toBe(true);
        expect(toolRequestUsesAgent("Gpt_6_Sol_Reasoning")).toBe(true);
      }
      for (const value of ["0", "false", "off", "no"]) {
        process.env.M365_FORCE_AGENT = value;
        expect(toolRequestUsesAgent("Gpt_5_5_Reasoning")).toBe(false);
      }
      // A value that says neither is the third state: the tone decides.
      process.env.M365_FORCE_AGENT = "sometimes";
      expect(toolRequestUsesAgent("Gpt_5_5_Reasoning")).toBe(true);
      expect(toolRequestUsesAgent("Claude_Sonnet")).toBe(false);
    } finally {
      delete process.env.M365_FORCE_AGENT;
    }
  });
});

describe("GPT-6.1 Sol routing (§27)", () => {
  afterEach(() => {
    resetAgentRoutes();
  });

  it("maps gpt-6.1-sol to Gpt_61_Sol_Reasoning on the INCLUDED scenario, unmetered", () => {
    expect(getToneForModel("gpt-6.1-sol")).toBe("Gpt_61_Sol_Reasoning");
    expect(getAvailableModels()).toContain("gpt-6.1-sol");
    expect(PAID_SCENARIO_TONES.has("Gpt_61_Sol_Reasoning")).toBe(false);
    expect(getScenarioForModel("gpt-6.1-sol")).toEqual(INCLUDED);
    expect(meteredBudgetOf("gpt-6.1-sol")).toBeNull();
  });

  it("takes the agent until its route proves dead, learned per tone", () => {
    expect(PREMIUM_ONLY_AGENT_TONES.has("Gpt_61_Sol_Reasoning")).toBe(true);
    expect(toneUsesToolAgent("Gpt_61_Sol_Reasoning")).toBe(true);
    noteAgentRouteDead("Gpt_61_Sol_Reasoning");
    expect(toneUsesToolAgent("Gpt_61_Sol_Reasoning")).toBe(false);
    expect(toneUsesToolAgent("Gpt_6_Sol_Reasoning")).toBe(true);
  });
});

describe("GPT-6.2 Sol and Astra, GPT-6 Astra, Claude Fable (§45, §72)", () => {
  afterEach(() => {
    resetAgentRoutes();
    delete process.env.M365_SCENARIO;
    delete process.env.M365_TRANSPORT;
  });

  it("routes GPT-6.2 Sol, GPT-6.2 Astra and GPT-6 Astra on the paid scenario, with no budget in meteredBudgetOf", () => {
    // Paid: GPT-6.2 Sol (`2026-06`) and GPT-6.2 Astra (`2026-05`) downgrade to a `2025-12` model
    // on the included scenario (§72 F207/F208); GPT-6 Astra gives the BotConnection apology on
    // included (F121, §72). A non-premium account is refused all three on the included scenario
    // and served no model on the paid scenario (§61 F171, §72 F209).
    // On a premium account a GPT-6.2 Sol turn lowers GPT62SolQuery* on both scenarios (§66 F186,
    // §72 F209); other accounts haven't been read (H66a), so no model maps to that budget.
    for (const [id, tone] of [
      ["gpt-6.2-sol", "Gpt_62_Sol_Reasoning"],
      ["gpt-6.2-astra", "Gpt_62_Astra_Reasoning"],
      ["gpt-6-astra", "Gpt_6_Astra_Reasoning"],
    ] as const) {
      expect(PAID_SCENARIO_TONES.has(tone)).toBe(true);
      expect(getScenarioForModel(id)).toEqual(PAID);
      expect(getScenarioForTone(tone)).toEqual(PAID);
      expect(getTurnRouting(id)).toEqual({ transport: "chathub", ...PAID });
      expect(meteredBudgetOf(id)).toBeNull();
    }
  });

  it("lets M365_SCENARIO override GPT-6.2 Sol and GPT-6.2 Astra routing", () => {
    process.env.M365_SCENARIO = "OfficeWebIncludedCopilot";
    for (const id of ["gpt-6.2-sol", "gpt-6.2-astra"]) {
      expect(getScenarioForModel(id).scenario).toBe("OfficeWebIncludedCopilot");
      expect(getTurnRouting(id)).toEqual({
        transport: "chathub",
        scenario: "OfficeWebIncludedCopilot",
        licenseType: "Premium",
      });
    }
  });

  it("goes under StreamHub's pair over StreamHub without the agent for GPT-6.2 Sol and Astra", () => {
    process.env.M365_TRANSPORT = "streamhub";
    for (const id of ["gpt-6.2-sol", "gpt-6.2-astra"]) {
      expect(STREAMHUB_MODELS.has(id)).toBe(false);
      expect(getTurnRouting(id)).toEqual({ transport: "streamhub", ...getStreamHubScenario() });
      expect(requestUsesAgent(id, true)).toBe(false);
    }
  });

  it("sends tool requests for GPT-6.2 Sol, GPT-6.2 Astra and GPT-6 Astra with the agent (§72 F209)", () => {
    resetAgentRoutes();
    for (const [id, tone] of [
      ["gpt-6.2-sol", "Gpt_62_Sol_Reasoning"],
      ["gpt-6.2-astra", "Gpt_62_Astra_Reasoning"],
      ["gpt-6-astra", "Gpt_6_Astra_Reasoning"],
    ] as const) {
      expect(AGENTLESS_TOOL_TONES.has(tone)).toBe(false);
      expect(PREMIUM_ONLY_AGENT_TONES.has(tone)).toBe(false);
      expect(toneUsesToolAgent(tone)).toBe(true);
      expect(requestUsesAgent(id, true)).toBe(true);
      expect(requestUsesAgent(id, false)).toBe(false);
    }
  });

  it("sends a Fable-labelled ID to Claude_Fable rather than to Sonnet, and keeps it agent-less", () => {
    for (const id of ["claude-fable", "claude-fable-5.1", "claude-fable-5-1-20261101"]) {
      expect(getToneForModel(id)).toBe("Claude_Fable");
    }
    expect(getScenarioForModel("claude-fable")).toEqual(INCLUDED);
    expect(toneUsesToolAgent("Claude_Fable")).toBe(false);
  });
});

describe("GPT-6.3 Astra (§70, §73)", () => {
  it("routes gpt-6.3-astra on the paid scenario, with no budget in meteredBudgetOf", () => {
    // The included scenario answered without working the problem out at every thinking level;
    // the paid one reasoned and honoured them (§73). Its metering keys read 0 on an account
    // billed in credits and the turns were served (§73), and a premium account's map has none (F196).
    expect(getAvailableModels()).toContain("gpt-6.3-astra");
    expect(getToneForModel("gpt-6.3-astra")).toBe("Gpt_63_Astra_Reasoning");
    expect(PAID_SCENARIO_TONES.has("Gpt_63_Astra_Reasoning")).toBe(true);
    expect(getScenarioForModel("gpt-6.3-astra")).toEqual(PAID);
    expect(meteredBudgetOf("gpt-6.3-astra")).toBeNull();
  });

  it("sends its tool requests with the agent, which served it on both scenarios (F197)", () => {
    resetAgentRoutes();
    expect(AGENTLESS_TOOL_TONES.has("Gpt_63_Astra_Reasoning")).toBe(false);
    expect(PREMIUM_ONLY_AGENT_TONES.has("Gpt_63_Astra_Reasoning")).toBe(false);
    expect(toneUsesToolAgent("Gpt_63_Astra_Reasoning")).toBe(true);
    expect(requestUsesAgent("gpt-6.3-astra", true)).toBe(true);
    expect(requestUsesAgent("gpt-6.3-astra", false)).toBe(false);
  });
});

describe("thinking levels (§73)", () => {
  it("passes an effort the tone takes, lowercased; minimal and none as low, Codex's ultra as the highest", () => {
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", "max")).toBe("max");
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", " XHigh ")).toBe("xhigh");
    expect(thinkingLevelFor("Claude_Fable", "medium")).toBe("medium");
    expect(thinkingLevelFor("Claude_Fable", "minimal")).toBe("low");
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", "none")).toBe("low");
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", "ultra")).toBe("max");
  });

  it("sends nothing without an effort, for a value that isn't one, or for a tone without levels", () => {
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", undefined)).toBeNull();
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", "")).toBeNull();
    expect(thinkingLevelFor("Gpt_63_Astra_Reasoning", "turbo")).toBeNull();
    expect(thinkingLevelFor("Gpt_62_Astra_Reasoning", "max")).toBeNull();
    expect(thinkingLevelFor("Claude_Opus", "ultra")).toBeNull();
  });

  it("lists a model's levels by its tone", () => {
    expect(thinkingLevelsForModel("gpt-6.3-astra")).toEqual(["low", "medium", "high", "xhigh", "max"]);
    expect(thinkingLevelsForModel("claude-fable")).toEqual(["low", "medium", "high", "xhigh", "max"]);
    expect(thinkingLevelsForModel("gpt-6.2-astra")).toEqual([]);
  });
});

describe("GPT-6.2 (§71)", () => {
  afterEach(() => {
    delete process.env.M365_TRANSPORT;
  });

  it("routes gpt-6.2 on the paid scenario, where Gpt_62_Chat self-IDs as GPT-6.2, with no budget in meteredBudgetOf", () => {
    // On the included scenario the tone self-IDed as the GPT-5 chat model and, like Gpt_5_5_Chat, didn't
    // know who was elected pope in May 2025; on the paid one it did (F202). A non-premium account is
    // refused it on both, and no route's turn lowered a metering key on a premium account (F201).
    expect(getAvailableModels()).toContain("gpt-6.2");
    expect(getToneForModel("gpt-6.2")).toBe("Gpt_62_Chat");
    expect(PAID_SCENARIO_TONES.has("Gpt_62_Chat")).toBe(true);
    expect(getScenarioForModel("gpt-6.2")).toEqual(PAID);
    expect(getScenarioForTone("Gpt_62_Chat")).toEqual(PAID);
    expect(meteredBudgetOf("gpt-6.2")).toBeNull();
    // The other GPT-6.2 tones (§72) and GPT-6.3 Astra (§73) also route on the paid scenario.
    expect(getScenarioForModel("gpt-6.2-sol")).toEqual(PAID);
    expect(getScenarioForModel("gpt-6.2-astra")).toEqual(PAID);
    expect(getScenarioForModel("gpt-6.3-astra")).toEqual(PAID);
  });

  it("goes under StreamHub's pair over StreamHub, where it self-IDed as GPT-6.2 too, and without the agent", () => {
    process.env.M365_TRANSPORT = "streamhub";
    expect(getTurnRouting("gpt-6.2")).toEqual({ transport: "streamhub", ...getStreamHubScenario() });
    expect(STREAMHUB_MODELS.has("gpt-6.2")).toBe(false);
    // StreamHub carries no declarative agent, so its tool requests go agent-less there.
    expect(requestUsesAgent("gpt-6.2", true)).toBe(false);
  });

  it("sends its tool requests with the agent, which served it on both scenarios (F203)", () => {
    resetAgentRoutes();
    expect(AGENTLESS_TOOL_TONES.has("Gpt_62_Chat")).toBe(false);
    expect(PREMIUM_ONLY_AGENT_TONES.has("Gpt_62_Chat")).toBe(false);
    expect(toneUsesToolAgent("Gpt_62_Chat")).toBe(true);
    expect(requestUsesAgent("gpt-6.2", true)).toBe(true);
    expect(requestUsesAgent("gpt-6.2", false)).toBe(false);
  });
});

describe("MAI Flash (§76)", () => {
  afterEach(() => {
    delete process.env.M365_TRANSPORT;
  });

  it("routes mai-flash and mai-auto on the included scenario, with no budget in meteredBudgetOf", () => {
    expect(getAvailableModels()).toContain("mai-flash");
    expect(getAvailableModels()).toContain("mai-auto");
    expect(getToneForModel("mai-flash")).toBe("Mai_Auto");
    expect(getToneForModel("mai-auto")).toBe("Mai_Auto");
    expect(PAID_SCENARIO_TONES.has("Mai_Auto")).toBe(false);
    expect(getScenarioForModel("mai-flash")).toEqual(INCLUDED);
    expect(getScenarioForModel("mai-auto")).toEqual(INCLUDED);
    expect(getScenarioForTone("Mai_Auto")).toEqual(INCLUDED);
    expect(meteredBudgetOf("mai-flash")).toBeNull();
  });

  it("sends its tool requests with the agent on Chathub and agent-less on StreamHub", () => {
    resetAgentRoutes();
    expect(AGENTLESS_TOOL_TONES.has("Mai_Auto")).toBe(false);
    expect(PREMIUM_ONLY_AGENT_TONES.has("Mai_Auto")).toBe(false);
    expect(toneUsesToolAgent("Mai_Auto")).toBe(true);
    expect(requestUsesAgent("mai-flash", true)).toBe(true);
    expect(requestUsesAgent("mai-flash", false)).toBe(false);
    expect(STREAMHUB_MODELS.has("mai-flash")).toBe(false);

    process.env.M365_TRANSPORT = "streamhub";
    expect(getTurnRouting("mai-flash")).toEqual({ transport: "streamhub", ...getStreamHubScenario() });
    expect(requestUsesAgent("mai-flash", true)).toBe(false);
  });
});

describe("priority-access fallback IDs", () => {
  afterEach(() => vi.unstubAllEnvs());

  it("uses the Chat model behind the backend and window tags for both budgets", () => {
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", "gpt-6.2-sol(chat)_272k");
    vi.stubEnv("M365_SONNET_FALLBACK_MODEL", "mai-flash(chat)");
    expect(priorityAccessFallbackModel("opus")).toBe("gpt-6.2-sol");
    expect(priorityAccessFallbackModel("sonnet-5.5")).toBe("mai-flash");
  });

  it("keeps bare fallbacks on Chat and checks the resolved model's budget", () => {
    vi.stubEnv("M365_DEFAULT_BACKEND", "cowork");
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", "gpt-6.2-sol");
    expect(priorityAccessFallbackModel("opus")).toBe("gpt-6.2-sol");
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", "claude-sonnet-5.5(chat)_640k");
    expect(priorityAccessFallbackModel("opus")).toBeNull();
  });

  it("does not send an unknown backend tag as a literal Chat model", () => {
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", "gpt-6.2-sol(foo)");
    vi.stubEnv("M365_SONNET_FALLBACK_MODEL", "gpt-6.2-sol(foo)_272k");
    expect(priorityAccessFallbackModel("opus")).toBeNull();
    expect(priorityAccessFallbackModel("sonnet-5.5")).toBeNull();
  });

  it.each(["chat", "chat,cowork,code,word"])("declines non-Chat fallbacks with %s enabled", (backends) => {
    vi.stubEnv("M365_BACKENDS", backends);
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", "gpt-6.2-sol(cowork)_800k_credit");
    vi.stubEnv("M365_SONNET_FALLBACK_MODEL", "gpt-6.2-sol(code)");
    expect(priorityAccessFallbackModel("opus")).toBeNull();
    expect(priorityAccessFallbackModel("sonnet-5.5")).toBeNull();
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", "gpt-5.6(word)");
    expect(priorityAccessFallbackModel("opus")).toBeNull();
  });
});

describe("Opus routing", () => {
  afterEach(() => {
    delete process.env.M365_SCENARIO;
    delete process.env.M365_FORCE_AGENT;
  });

  it("maps the advertised Opus IDs to the Claude_Opus tone", () => {
    expect(getToneForModel("claude-opus")).toBe("Claude_Opus");
    expect(getToneForModel("claude-opus-5")).toBe("Claude_Opus");
    expect(getToneForModel("claude-opus-5.5")).toBe("Claude_Opus");
    expect(getToneForModel("claude-opus-4.8")).toBe("Claude_Opus");
    expect(getToneForModel("claude-opus-4.5")).toBe("Claude_Opus");
    for (const id of ["claude-opus", "claude-opus-5.5", "claude-opus-4.8", "claude-opus-4.5"]) {
      expect(getAvailableModels()).toContain(id);
    }
  });

  it("routes an unmapped Opus string to Opus rather than downgrading to Sonnet", () => {
    // What a Claude Code client actually sends: Opus 5 with a context suffix.
    expect(getToneForModel("claude-opus-5[1m]")).toBe("Claude_Opus");
  });

  it("still routes other unmapped claude-* strings to Sonnet", () => {
    expect(getToneForModel("claude-haiku-9")).toBe("Claude_Sonnet");
  });

  it("sends claude-opus-4.8 to the shared tone under the INCLUDED scenario (Opus 4.8)", () => {
    // claude-opus-4.5 is the legacy ID of the same route (Opus 4.5 until October 2026, §36).
    for (const id of ["claude-opus-4.8", "claude-opus-4.5"]) {
      expect(INCLUDED_SCENARIO_MODELS.has(id)).toBe(true);
      expect(isIncludedOpusModel(id)).toBe(true);
      expect(getScenarioForModel(id)).toEqual(INCLUDED);
    }
  });

  it("keeps every other Opus ID on the paid scenario (Opus 5.5)", () => {
    for (const id of ["claude-opus", "claude-opus-5", "claude-opus-5.5", "claude-opus-5[1m]", "claude-opus-4", "claude-opus-4-1", "claude-opus-4.6", "claude-opus-4.50", "claude-opus-4.80"]) {
      expect(isIncludedOpusModel(id)).toBe(false);
      expect(getScenarioForModel(id)).toEqual(PAID);
    }
    // The tone itself stays paid; only the model ID opts out.
    expect(getScenarioForTone("Claude_Opus")).toEqual(PAID);
  });

  it("routes unmapped Opus 4.8 (and legacy 4.5) strings a client may send to the included Opus, not Opus 5.5", () => {
    for (const id of [
      "claude-opus-4-8", "claude-opus-4-8-20261001", "claude-opus-4.8[1m]", "Claude-Opus-4.8", "opus_4_8",
      "claude-opus-4-5", "claude-opus-4-5-20251101", "claude-opus-4.5[1m]", "Claude-Opus-4.5", "opus_4_5",
    ]) {
      expect(getToneForModel(id)).toBe("Claude_Opus");
      expect(isIncludedOpusModel(id)).toBe(true);
      expect(getScenarioForModel(id)).toEqual(INCLUDED);
    }
  });

  it("never treats a non-Opus tone as the included Opus, whatever the string says", () => {
    expect(isIncludedOpusModel("claude-sonnet-4.5")).toBe(false);
    expect(isIncludedOpusModel("claude-sonnet-4.8")).toBe(false);
    expect(isIncludedOpusModel("gpt-4.5")).toBe(false);
  });

  it("lets the env override win for Opus 4.8 too", () => {
    process.env.M365_SCENARIO = "SomeOtherScenario";
    expect(getScenarioForModel("claude-opus-4.8").scenario).toBe("SomeOtherScenario");
  });

  it("attaches the agent to Opus 4.8's tool requests only — it serves agent-less too, unlike Opus 4.5 (§36)", () => {
    for (const id of ["claude-opus-4.8", "claude-opus-4.5", "claude-opus"]) {
      expect(requestUsesAgent(id, false)).toBe(false);
      expect(requestUsesAgent(id, true)).toBe(true);
    }
    // Unchanged for everything else: tool-less requests go agent-less.
    expect(requestUsesAgent("gpt-5.5", false)).toBe(false);
    expect(requestUsesAgent("claude-sonnet", true)).toBe(false);
  });

  it("knows which turns are metered — Opus 5.5's and Sonnet 5.5's, not Opus 4.8's or Sonnet 5's", () => {
    for (const id of ["claude-opus", "claude-opus-5", "claude-opus-5.5", "claude-opus-5[1m]"]) expect(meteredBudgetOf(id)).toBe("opus");
    for (const id of ["claude-sonnet-5.5", "claude-sonnet-5-5-20261001"]) expect(meteredBudgetOf(id)).toBe("sonnet-5.5");
    // Sonnet 5.6 turns lower the same ClaudeSonnet55Query* keys (§80).
    for (const id of ["claude-sonnet-5.6", "claude-sonnet-5-6-20261222"]) expect(meteredBudgetOf(id)).toBe("sonnet-5.5");
    for (const id of ["claude-opus-4.8", "claude-opus-4.5", "claude-opus-4-5-20251101", "claude-sonnet-5", "claude-sonnet", "gpt-6-think-deeper"]) {
      expect(meteredBudgetOf(id)).toBeNull();
    }
  });

  it("follows M365_SCENARIO: forced onto the paid scenario, claude-sonnet IS Sonnet 5.5", () => {
    process.env.M365_SCENARIO = "OfficeWebPaidCopilot";
    expect(meteredBudgetOf("claude-sonnet")).toBe("sonnet-5.5");
    delete process.env.M365_SCENARIO;
  });

  it.each(["gpt-6.2", "mai-flash"])("accepts %s as the Opus fallback", (model) => {
    vi.stubEnv("M365_OPUS_FALLBACK_MODEL", model);
    try {
      expect(priorityAccessFallbackModel("opus")).toBe(model);
    } finally {
      vi.unstubAllEnvs();
    }
  });

  it("reads each budget's fallback env var, and refuses a metered model as the fallback", () => {
    expect(priorityAccessFallbackModel("opus")).toBeNull();
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    expect(priorityAccessFallbackModel("opus")).toBe("claude-opus-4.8");
    expect(priorityAccessFallbackModel("sonnet-5.5")).toBeNull();
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus";
    expect(priorityAccessFallbackModel("opus")).toBeNull();
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-sonnet-5.5";
    expect(priorityAccessFallbackModel("opus")).toBeNull();
    delete process.env.M365_OPUS_FALLBACK_MODEL;
    process.env.M365_SONNET_FALLBACK_MODEL = "claude-sonnet-5";
    expect(priorityAccessFallbackModel("sonnet-5.5")).toBe("claude-sonnet-5");
    process.env.M365_SONNET_FALLBACK_MODEL = "claude-sonnet-5.5";
    expect(priorityAccessFallbackModel("sonnet-5.5")).toBeNull();
    delete process.env.M365_SONNET_FALLBACK_MODEL;
  });

  it("has no fallback for the GPT-6.x Sol or GPT-6.3 Astra budgets, whatever the other variables say", () => {
    expect(PRIORITY_ACCESS_FALLBACK_ENV["gpt-6.1-sol"]).toBeUndefined();
    expect(PRIORITY_ACCESS_FALLBACK_ENV["gpt-6.2-sol"]).toBeUndefined();
    expect(PRIORITY_ACCESS_FALLBACK_ENV["gpt-6.3-astra"]).toBeUndefined();
    process.env.M365_OPUS_FALLBACK_MODEL = "claude-opus-4.8";
    process.env.M365_SONNET_FALLBACK_MODEL = "claude-sonnet-5";
    expect(priorityAccessFallbackModel("gpt-6.1-sol")).toBeNull();
    expect(priorityAccessFallbackModel("gpt-6.2-sol")).toBeNull();
    expect(priorityAccessFallbackModel("gpt-6.3-astra")).toBeNull();
    delete process.env.M365_OPUS_FALLBACK_MODEL;
    delete process.env.M365_SONNET_FALLBACK_MODEL;
  });

  it("lets M365_FORCE_AGENT=0 take the agent off Opus 4.8 as well", () => {
    process.env.M365_FORCE_AGENT = "0";
    expect(requestUsesAgent("claude-opus-4.8", true)).toBe(false);
  });

  it("isPremiumOnlyModel is true for the included Opus only", () => {
    for (const id of ["claude-opus-4.8", "claude-opus-4.5", "claude-opus-4-8-20261001"]) expect(isPremiumOnlyModel(id)).toBe(true);
    for (const id of ["claude-opus", "claude-opus-5.5", "claude-sonnet", "gpt-6-sol"]) expect(isPremiumOnlyModel(id)).toBe(false);
  });
});

// Tones the live validator REJECTS — every one errored `Failed to invoke 'Chat'`
// in all 3 runs of the 2026-09-28 tone-probe sweep (docs/hypotheses.md §19).
const REJECTED_TONES = [
  "Gpt_Quick", "Gpt_Chat", "Gpt_Reasoning",
  "Gpt_5_2_Quick", "Gpt_5_3_Quick", "Gpt_5_4_Quick",
  "Gpt_6_Chat",
];

describe("retired Quick tones", () => {
  it("never resolves an advertised model to a tone the validator rejects", () => {
    // A rejected tone errors the whole turn, so an ID that resolves to one is a
    // model that can only ever fail.
    const advertisedTones = getAvailableModels().map(getToneForModel);
    for (const tone of REJECTED_TONES) expect(advertisedTones).not.toContain(tone);
  });

  it("maps nothing to a *_Quick tone — the *_Chat tones replaced them", () => {
    for (const id of getAvailableModels()) expect(getToneForModel(id)).not.toMatch(/_Quick$/);
  });

  it("re-points each versioned Quick ID at the same generation's Chat tone", () => {
    expect(getToneForModel("gpt-5.4-quick")).toBe("Gpt_5_4_Chat");
    expect(getToneForModel("gpt-5.3")).toBe("Gpt_5_3_Chat");
    expect(getToneForModel("gpt-5.3-quick")).toBe("Gpt_5_3_Chat");
    expect(getToneForModel("gpt-5.2")).toBe("Gpt_5_2_Chat");
    expect(getToneForModel("gpt-5.2-quick")).toBe("Gpt_5_2_Chat");
    // Bare gpt-5.4 was never a Quick tone and stays on reasoning.
    expect(getToneForModel("gpt-5.4")).toBe("Gpt_5_4_Reasoning");
  });

  it("pins the generic aliases to GPT-5.5, since no unversioned tone survives", () => {
    expect(getToneForModel("quick")).toBe("Gpt_5_5_Chat");
    expect(getToneForModel("think-deeper")).toBe("Gpt_5_5_Reasoning");
  });

  it("keeps advertising every legacy ID, so existing client configs keep working", () => {
    for (const id of ["quick", "think-deeper", "gpt-5.4-quick", "gpt-5.3", "gpt-5.3-quick", "gpt-5.2", "gpt-5.2-quick"]) {
      expect(getAvailableModels()).toContain(id);
    }
  });
});

describe("getScenarioForTone", () => {
  afterEach(() => {
    delete process.env.M365_SCENARIO;
    delete process.env.M365_LICENSE_TYPE;
  });

  it("requests the paid scenario for Opus — the only thing that makes it serve", () => {
    expect(getScenarioForTone("Claude_Opus")).toEqual({
      scenario: "OfficeWebPaidCopilot",
      licenseType: "Premium",
    });
  });

  it("requests the paid scenario for GPT-6 too", () => {
    expect(getScenarioForTone("Gpt_6_Reasoning")).toEqual({
      scenario: "OfficeWebPaidCopilot",
      licenseType: "Premium",
    });
  });

  it("leaves every other tone on the included scenario", () => {
    for (const tone of ["magic", "Claude_Sonnet", "Gpt_5_5_Reasoning", "Gpt_5_6_Reasoning", "Gpt_5_6_Chat"]) {
      expect(getScenarioForTone(tone)).toEqual({
        scenario: "OfficeWebIncludedCopilot",
        licenseType: "Starter",
      });
    }
  });

  it("lets env overrides win, independently", () => {
    process.env.M365_SCENARIO = "SomeOtherScenario";
    expect(getScenarioForTone("Claude_Opus").scenario).toBe("SomeOtherScenario");
    expect(getScenarioForTone("Claude_Opus").licenseType).toBe("Premium");

    delete process.env.M365_SCENARIO;
    process.env.M365_LICENSE_TYPE = "Enterprise";
    expect(getScenarioForTone("magic")).toEqual({
      scenario: "OfficeWebIncludedCopilot",
      licenseType: "Enterprise",
    });
  });
});

describe("StreamHub transport routing (§40)", () => {
  afterEach(() => {
    delete process.env.M365_TRANSPORT;
    delete process.env.M365_SCENARIO;
  });

  it("keeps every model on Chathub unless M365_TRANSPORT=streamhub", () => {
    expect(getTransport()).toBe("chathub");
    process.env.M365_TRANSPORT = "chathub";
    expect(getTransport()).toBe("chathub");
  });

  it("moves every model to StreamHub under M365_TRANSPORT=streamhub, and drops the agent there", () => {
    expect(requestUsesAgent("gpt-6.1-sol", true)).toBe(true);
    process.env.M365_TRANSPORT = "streamhub";
    expect(getTransport()).toBe("streamhub");
    expect(requestUsesAgent("gpt-6.1-sol", true)).toBe(false);
    expect(requestUsesAgent("claude-opus", true)).toBe(false);
  });

  it("routes StreamHub turns under the web client's own scenario, unless overridden", () => {
    expect(getStreamHubScenario()).toEqual({ scenario: "officeweb", licenseType: "Premium" });
    process.env.M365_SCENARIO = "SomeOtherScenario";
    expect(getStreamHubScenario().scenario).toBe("SomeOtherScenario");
  });

  it("reads Work IQ's off spellings, not only 0 (#197)", () => {
    for (const value of ["0", "false", "off", "no"]) {
      process.env.M365_WORK_IQ = value;
      try {
        expect(getStreamHubScenario().scenario).toBe("OfficeWebPaidCopilot");
      } finally {
        delete process.env.M365_WORK_IQ;
      }
    }
    for (const value of ["1", "true", "on", "yes"]) {
      process.env.M365_WORK_IQ = value;
      try {
        expect(getStreamHubScenario().scenario).toBe("officeweb");
      } finally {
        delete process.env.M365_WORK_IQ;
      }
    }
  });

  it("takes the paid scenario with Work IQ off, as the web client's switch does (§64 F182)", () => {
    process.env.M365_WORK_IQ = "0";
    try {
      expect(getStreamHubScenario().scenario).toBe("OfficeWebPaidCopilot");
      process.env.M365_SCENARIO = "officeweb";
      expect(getStreamHubScenario().scenario).toBe("officeweb");
    } finally {
      delete process.env.M365_WORK_IQ;
    }
  });
});

describe("Claude_Auto routing (§62)", () => {
  afterEach(() => {
    delete process.env.M365_TRANSPORT;
    delete process.env.M365_SCENARIO;
    delete process.env.M365_FORCE_AGENT;
  });

  it("maps claude-auto to Claude_Auto, advertises it, and treats the tone as paid", () => {
    expect(getToneForModel("claude-auto")).toBe("Claude_Auto");
    expect(getAvailableModels()).toContain("claude-auto");
    expect(PAID_SCENARIO_TONES.has("Claude_Auto")).toBe(true);
    expect(getScenarioForModel("claude-auto")).toEqual(PAID);
  });

  it("sends claude-auto over StreamHub under the paid scenario, whatever M365_TRANSPORT says", () => {
    expect(STREAMHUB_MODELS.has("claude-auto")).toBe(true);
    for (const transport of [undefined, "chathub", "streamhub"]) {
      if (transport) process.env.M365_TRANSPORT = transport;
      expect(getTransportForModel("claude-auto")).toBe("streamhub");
      expect(getTurnRouting("claude-auto")).toEqual({ transport: "streamhub", ...PAID });
    }
  });

  it("leaves every other model on M365_TRANSPORT's transport and scenario", () => {
    expect(getTurnRouting("claude-opus")).toEqual({ transport: "chathub", ...PAID });
    expect(getTransportForModel("claude-opus")).toBe("chathub");
    process.env.M365_TRANSPORT = "streamhub";
    expect(getTurnRouting("claude-opus")).toEqual({ transport: "streamhub", scenario: "officeweb", licenseType: "Premium" });
  });

  it("lets M365_SCENARIO win, as for every model", () => {
    process.env.M365_SCENARIO = "officeweb";
    expect(getTurnRouting("claude-auto")).toEqual({ transport: "streamhub", scenario: "officeweb", licenseType: "Premium" });
  });

  it("sends claude-auto agent-less, even under M365_FORCE_AGENT=1: StreamHub carries no agent", () => {
    expect(requestUsesAgent("claude-auto", true)).toBe(false);
    process.env.M365_FORCE_AGENT = "1";
    expect(requestUsesAgent("claude-auto", true)).toBe(false);
    expect(requestUsesAgent("claude-opus", true)).toBe(true);
  });

  it("doesn't count claude-auto against Opus 5.5's budget", () => {
    expect(meteredBudgetOf("claude-auto")).toBeNull();
    expect(meteredBudgetOf("claude-opus")).toBe("opus");
  });
});
