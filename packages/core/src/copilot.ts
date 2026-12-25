import { envFlag, optionalEnvFlag } from "./env-flags.js";
import { JwtClaims } from "./schemas.js";
import type { MeteredBudget } from "./priority-access.js";

// Model name → tone mapping.
// The server VALIDATES tones (an unknown tone errors with "Failed to invoke
// 'Chat'"), so every entry here has been confirmed accepted against the live
// API. Claude tones self-identify as Anthropic models (docs/hypotheses.md
// H8.6) — a genuine non-Microsoft model at zero marginal cost.
//
// A tone is not always one model: `Claude_Sonnet` serves Claude Sonnet 4.6 on
// the included scenario and Claude Sonnet 5.5 on the paid one (tone-probe
// 2026-10-06, docs §26; it was Sonnet 5 until then). The scenario therefore has
// to be derivable from the MODEL ID as well as the tone — see
// PAID_SCENARIO_MODELS below.
//
// Microsoft retired the `*_Quick` tones: `Gpt_Quick` and `Gpt_5_{2,3,4}_Quick`
// are now REJECTED by the validator, and the `*_Chat` tones replaced them
// (tone-probe 2026-09-28, 3/3 each — docs/hypotheses.md §19). The `quick` and
// `-quick` model IDs are kept as aliases, so existing client configs keep
// working; only the tones they resolve to changed. Do not map a `*_Quick` tone.
const MODEL_TONES: Record<string, string> = {
  // Default
  "m365-copilot": "magic",
  "auto": "magic",

  // MAI Flash (`Mai_Auto`, listed as "MAI Flash" / Microsoft in the web
  // client's model selector on accounts where it has rolled out; docs §76).
  // Serves on the included scenario, with or without the tool agent (attaching
  // the agent removes its remote Code Interpreter sandbox), and emits
  // ChainOfThoughtSummary messages. On accounts whose selector does not list
  // it, the validator still accepts the tone and serves the account/scenario's
  // GPT fallback (2024-06 included, 2025-12 paid). No metering key exists for
  // it in any account's map.
  "mai-flash": "Mai_Auto",
  "mai-auto": "Mai_Auto",

  // Generic modes. No unversioned tone survives: `Gpt_Quick`, `Gpt_Chat` and
  // `Gpt_Reasoning` are all REJECTED, so these pin to a versioned tone.
  // GPT-5.5 over GPT-5.6, deliberately (bench, confab-retry off, §19): 5.5
  // wins the chat half (16/30 vs 7/30) and the reasoning half is a tie (26/30
  // vs 27/30, p=1.0). Don't re-point them to 5.6 on the reasoning numbers.
  "quick": "Gpt_5_5_Chat",
  "think-deeper": "Gpt_5_5_Reasoning",

  // Claude (real Anthropic models, confirmed via self-id) — chat + reasoning.
  // On the included scenario `Claude_Sonnet` is now Sonnet 4.6 (it was 4.5);
  // `claude-sonnet-4.5` stays as a legacy alias so existing configs keep working.
  "claude": "Claude_Sonnet",
  "claude-sonnet": "Claude_Sonnet",
  "claude-sonnet-4.5": "Claude_Sonnet",
  "claude-sonnet-4.6": "Claude_Sonnet",
  // Same tone, paid scenario: Claude Sonnet 5.5 (self-IDs "Claude Sonnet 5.5",
  // knowledge cutoff 2026-06 as of 2026-12-15, docs §72; was 2026-01 when
  // introduced on 2026-10-06, §26). The scenario comes from
  // PAID_SCENARIO_MODELS. Metered, like Opus 5.5 (METERED_BUDGETS).
  "claude-sonnet-5.5": "Claude_Sonnet",
  // Sonnet 5 moved to a tone of its own when Sonnet 5.5 took over the paid
  // scenario of `Claude_Sonnet`: `Claude_Sonnet_5` is Sonnet 5 on the paid
  // scenario (self-IDs "Claude Sonnet 5", cutoff 2026-01) and Sonnet 4.6 on the
  // included one, so it's in PAID_SCENARIO_TONES. Not metered.
  "claude-sonnet-5": "Claude_Sonnet_5",
  "claude-sonnet-think-deeper": "Claude_Sonnet_Reasoning",
  // `Claude_Opus` is one tone and two models, like `Claude_Sonnet`, but the
  // other way round: the TONE is paid (PAID_SCENARIO_TONES) and one model ID
  // opts back into the included scenario (INCLUDED_SCENARIO_MODELS).
  //
  // Paid scenario: Claude Opus 5.5 (self-IDs "Claude Opus 5.5", knowledge
  // cutoff 2026-06, since at least 2026-10-01; it was Opus 5, cutoff 2026-05,
  // in September). Metered
  // by a small daily + weekly priority-access budget (priority-access.ts). On
  // the included scenario agent-less it used to deflect with a BotConnection apology —
  // what the old "dead tone" reading (F23) was measuring. `claude-opus-5` is a
  // legacy alias: it reaches the same (paid) model.
  "claude-opus": "Claude_Opus",
  "claude-opus-5": "Claude_Opus",
  "claude-opus-5.5": "Claude_Opus",
  // Included scenario, on a premium account only: Claude Opus 4.8 (self-IDs
  // "Claude Opus 4.8", cutoff 2026-01, 2026-10-13), outside the priority-access
  // budget. It replaced Opus 4.5 some time between 2026-10-04 and 2026-10-11,
  // and unlike Opus 4.5, which served only with the tool agent attached, it
  // serves agent-less too; on a non-premium account it now returns
  // `ClaudeUnavailableForLicense` on both paths (docs §72 F209; previously the
  // dead route either way, §36). `claude-opus-4.5` is a legacy alias for the
  // same route.
  "claude-opus-4.8": "Claude_Opus",
  "claude-opus-4.5": "Claude_Opus",

  // `Claude_Auto`: Opus 5.5 by self-ID on the paid scenario ("Claude Opus 5.5",
  // cutoff 2026-06, with chain-of-thought summaries as `Claude_Opus` sends; on
  // the included scenario it self-IDs as a GPT model). Over Chathub's paid
  // scenario each turn spends Opus's priority-access budget, as `Claude_Opus`
  // does; over StreamHub's paid scenario it spends none (docs §62). So
  // `claude-auto` goes over StreamHub whatever M365_TRANSPORT says
  // (STREAMHUB_MODELS), under the paid scenario (PAID_SCENARIO_TONES), and
  // agent-less, as every StreamHub turn.
  "claude-auto": "Claude_Auto",

  // GPT-5.5 (current generation)
  "gpt-5.5": "Gpt_5_5_Chat",
  "gpt-5.5-quick": "Gpt_5_5_Chat",
  "gpt-5.5-think-deeper": "Gpt_5_5_Reasoning",

  // GPT-5.6. Both variants are live and serve on the DEFAULT included scenario,
  // so neither belongs in PAID_SCENARIO_TONES.
  //
  // `Gpt_5_6_Chat` took the long way here and is worth a note, because it
  // repeated F23's "Opus is a dead tone" mistake: §12.15 recorded it as
  // "registered but dead" (BotConnection apology, never DeepLeo) and that
  // measurement only ever ran on the included scenario. It served normally
  // under `OfficeWebPaidCopilot` the whole time — it was entitlement-gated like
  // Opus, not dead. As of 2026-09-24 it returns DeepLeo on the included
  // scenario too, so the gate is gone and no scenario override is needed.
  //
  // It is a chat tone, not a reasoning one: it self-IDs as "the GPT-5 chat
  // model", exactly as `Gpt_5_5_Chat` does, and the web client labels it
  // "GPT 5.6 Quick response" — hence the `-quick` alias, matching GPT-5.5.
  // It is markedly WORSE at agentic work than `Gpt_5_5_Chat` (7/30 vs 16/30
  // on the bench with the confab-retry off, and 22 of its 23 failures give up
  // before a single tool call — §19), so it is advertised but must not become
  // anyone's default — see README and §18.
  "gpt-5.6": "Gpt_5_6_Chat",
  "gpt-5.6-quick": "Gpt_5_6_Chat",
  "gpt-5.6-think-deeper": "Gpt_5_6_Reasoning",

  // GPT-6. Reasoning only: `Gpt_6_Chat` is REJECTED by the tone validator — it
  // errors outright, rather than deflecting via BotConnection the way
  // `Gpt_5_6_Chat` did before its gate lifted (§12.15/§18 — those two states
  // are not the same thing, and only one of them can come good later), so
  // there is no chat variant to map. Like `Claude_Opus`, this tone was
  // entitlement-gated and only served under the paid scenario; unlike Opus it
  // is NOT separately metered (see PAID_SCENARIO_TONES below and docs §5).
  // On 2026-12-15 on a premium account it served `DeepLeo` on both scenarios
  // and over StreamHub `officeweb`, with and without the tool agent, self-IDed
  // as `GPT 5.5` with a `2024-06` cutoff (5/6; `2025-08` once) and answered
  // `unknown` to May 2025+ events on both scenarios (docs §72). A non-premium
  // account is still refused it (`PremiumModelUnavailableForLicense`). Kept in
  // PAID_SCENARIO_TONES and AGENTLESS_TOOL_TONES in case upstream restores GPT-6.
  "gpt-6-think-deeper": "Gpt_6_Reasoning",

  // GPT-6 Sol ("GPT 6.0 Sol" in the web client, which doesn't call it Think
  // Deeper — hence no `-think-deeper` suffix). Self-IDs as "GPT-6 reasoning
  // model" (on 2026-12-15: "Microsoft Copilot (version not disclosed); 2025-12"
  // on both scenarios). Unlike `Gpt_6_Reasoning` it doesn't need the paid scenario:
  // it serves on the included scenario on a premium account (#23, tone-probe
  // 2026-10-02, 4/4 + 2/2; non-premium accounts are now refused by licence),
  // so it stays out of PAID_SCENARIO_TONES. In October only the tool agent depended
  // on the account — see PREMIUM_ONLY_AGENT_TONES. `Gpt_6_Sol_Chat` is accepted too
  // and unmapped: on 2026-12-15 it gave a `2025-12` cutoff on both scenarios
  // on a premium account (previously `2024-06` on included and GPT-6 reasoning
  // on paid / StreamHub `officeweb`, docs §63 F179, F180, §72), and a
  // non-premium account is refused it (`PremiumModelUnavailableForLicense`).
  "gpt-6-sol": "Gpt_6_Sol_Reasoning",

  // GPT-6.1 Sol ("GPT-6.1 Sol" in the web client). Routed like GPT-6 Sol: the
  // included scenario, which now serves it only to a premium account (docs §49 F146),
  // and the tool agent only on a premium account (PREMIUM_ONLY_AGENT_TONES;
  // tone-probe + agent-tone-probe 2026-10-06, docs §27). The paid scenario
  // serves it too, but every paid turn spends the `GPT61Sol` priority-access
  // budget (40 a day, 75 a week); included turns don't, so it stays out of
  // PAID_SCENARIO_TONES. On a premium account on 2026-11-28 a StreamHub
  // (`officeweb`) turn spent it too, and an included turn still didn't (§66
  // F188). Self-IDed as "GPT-6 reasoning model" on both scenarios on Oct 6
  // (on Nov 28 the included one answered "GPT-5 chat model", F188),
  // like GPT-6 Sol, but isn't GPT-6 Sol renamed: agent-less it keeps out of its
  // sandbox when told to and GPT-6 Sol doesn't (docs §29). The tone name has no
  // separator between 6 and 1, and every
  // sibling (`Gpt_61_Sol`, `Gpt_61_Sol_Chat`, `Gpt_61_Reasoning`, …) is rejected.
  "gpt-6.1-sol": "Gpt_61_Sol_Reasoning",

  // GPT-6.2 Sol and GPT-6.2 Astra ("GPT-6.2 Sol" / "GPT-6.2 Astra" in the web
  // client since 2026-11-17; the picker marks Astra "Uses credits"). Picking
  // either sends its tone and no other model field (capture, docs §45 F120).
  // Both are in PAID_SCENARIO_TONES since 2026-12-15 (docs §72): on a premium
  // account, Chathub's paid scenario and StreamHub's `officeweb` serve the
  // 2026 models (`Gpt_62_Sol_Reasoning` cutoff `2026-06`, knows May 2026
  // events; `Gpt_62_Astra_Reasoning` cutoff `2026-05`, knows March 2026
  // events; both emit two-message streamed reasoning commentary), whereas the
  // included scenario downgrades both to a `2025-12` one-message model. Both
  // work with the tool agent on the paid scenario while preserving their 2026
  // cutoffs, and a non-premium account is refused both on the included scenario
  // with or without the agent (`PremiumModelUnavailableForLicense`), while the
  // paid scenario serves a non-premium account no model (§61 F171), so routing
  // them on the paid scenario removes no route from any account. On a premium
  // account each `Gpt_62_Sol_Reasoning` turn lowers `GPT62SolQueryDaily` and
  // `GPT62SolQueryWeekly` by 1 on both scenarios (§66 F186, §72 F209), so the
  // included scenario avoided no budget anyway; `Gpt_62_Astra_Reasoning` lowers
  // no metering key on either scenario. Other accounts haven't been read
  // (H66a), and meteredBudgetOf maps neither to a budget.
  "gpt-6.2-sol": "Gpt_62_Sol_Reasoning",
  "gpt-6.2-astra": "Gpt_62_Astra_Reasoning",

  // GPT-6.2 (the web client's model selector lists `Gpt_62_Chat` as "GPT-6.2";
  // docs §70 F196, §71). On a premium account on 2026-12-14 the tone served on
  // Chathub's included and paid scenarios and over StreamHub's `officeweb`,
  // agent-less on each and with the tool agent on both Chathub scenarios. On
  // the paid scenario and under `officeweb` it self-IDed as GPT-6.2 with an
  // April 2026 cutoff. On the included one it self-IDed as the GPT-5 chat model
  // with a June 2024 cutoff, and, like `Gpt_5_5_Chat` there, answered "unknown"
  // when asked who was elected pope in May 2025 (§71 F201, F202). So the tone
  // is in PAID_SCENARIO_TONES. A non-premium account is refused it on every
  // route (`PremiumModelUnavailableForLicense`). On that premium account no
  // route's turn lowered a metering key, and no map of either kind of account
  // had a key for the tone.
  "gpt-6.2": "Gpt_62_Chat",

  // GPT-6.3 Astra. StreamHub's validator rejected the tone on 2026-11-17 (docs
  // §45 F121); on 2026-12-14 it served a premium account on Chathub's included
  // and paid scenarios and over StreamHub, and self-IDed as the GPT-6 reasoning
  // model with a 2025-12 cutoff (on 2026-12-15 both scenarios still reported
  // 2025-12 and gave low-effort puzzle results on a premium account not billed
  // in credits, §72, §73 F221). A non-premium account is refused it on both
  // scenarios (`PremiumModelUnavailableForLicense`), and that account's metering
  // map carries `GPT63AstraQuery*` at 0; a premium account's maps have no such
  // key, and its turns lowered none (docs §70 F196). On 2026-12-15 the web
  // client's selector listed it for an account billed in Copilot credits ("uses
  // credits"), with thinking levels low … max (TONE_THINKING_LEVELS); that
  // account's maps carry the keys at 0 and its turns are served all the same
  // (§73). Routed on the paid scenario (PAID_SCENARIO_TONES): the included one
  // doesn't work a problem out. The tool agent serves it on both scenarios on a
  // premium account, and a non-premium account gets the licence refusal with the
  // agent too, not the dead route (F197), so it is in neither agent set.
  "gpt-6.3-astra": "Gpt_63_Astra_Reasoning",

  // GPT-6 Astra, a usage-billed (Copilot credits) model. Gated like
  // `Gpt_6_Reasoning` used to be: the BotConnection apology on the included
  // scenario (3/3 on 2026-12-15), served on the paid one (PAID_SCENARIO_TONES)
  // and over StreamHub (F121). On 2026-12-15 it solved 3/3 on the 8-house logic
  // puzzle (median 234.9 s, `2025-12` cutoff verified through Nov 2025;
  // strongest non-Claude tone and 2nd overall behind paid `Claude_Sonnet`,
  // ahead of pooled paid `Claude_Opus` at 6/6 median 284.8 s and paid
  // `Claude_Auto` at 5/6; tool agent supported on paid; docs §72).
  // The web client's picker replaced it with GPT-6.2 Astra on 2026-11-17; the
  // tone still serves.
  "gpt-6-astra": "Gpt_6_Astra_Reasoning",

  // Claude Fable 5.1 ("Fable 5.1" in the web client, marked "Uses credits").
  // §10 kept it unmapped because the tone self-IDed as GPT-5. Over StreamHub it
  // self-IDed as "Claude Fable 5.1" on 2026-11-11; on 2026-11-18 it gave a June
  // 2026 training cutoff over both transports (`Gpt_5_5_Chat`: June 2024) and
  // its StreamHub turns were charged to Copilot credits (docs §45 F122). Serves
  // on the included scenario. Unmapped Fable strings land here too.
  "claude-fable": "Claude_Fable",
  "claude-fable-5.1": "Claude_Fable",

  // GPT-5.4. Bare `gpt-5.4` has always been the reasoning tone (unlike its
  // siblings); only the `-quick` alias moved, from the retired `Gpt_5_4_Quick`.
  "gpt-5.4": "Gpt_5_4_Reasoning",
  "gpt-5.4-think-deeper": "Gpt_5_4_Reasoning",
  "gpt-5.4-quick": "Gpt_5_4_Chat",

  // GPT-5.3 (was `Gpt_5_3_Quick`, now retired)
  "gpt-5.3": "Gpt_5_3_Chat",
  "gpt-5.3-quick": "Gpt_5_3_Chat",
  "gpt-5.3-think-deeper": "Gpt_5_3_Reasoning",

  // GPT-5.2 (was `Gpt_5_2_Quick`, now retired)
  "gpt-5.2": "Gpt_5_2_Chat",
  "gpt-5.2-quick": "Gpt_5_2_Chat",
  "gpt-5.2-think-deeper": "Gpt_5_2_Reasoning",
};

export function getToneForModel(model: string): string {
  const exact = MODEL_TONES[model];
  if (exact) return exact;
  // Unmapped `claude-*` strings (e.g. the `claude-opus-5[1m]` a Claude Code client
  // sends) must NOT fall back to the `magic` (GPT) tone. Empirically (route-probe,
  // 2026-07-07) the magic path does not tool-call right now — 0/2, confabulates
  // "I don't have a shell" — while the Claude tone agent-less path tool-calls 2/2 and
  // fast (~5s). Route anything Claude-labelled to the working Claude_Sonnet tone
  // rather than silently serving GPT under a Claude name and landing in the
  // confabulation quadrant. (getAvailableModels still only advertises the exact keys.)
  // …except an unmapped Opus string (`claude-opus-5[1m]`, and any dated or
  // context-suffixed Opus 5 variant), which now has a working route of its own
  // rather than being downgraded to Sonnet. The match is on `opus` alone, so it
  // survives whatever version suffix a client decides to send. The scenario is
  // attached automatically (getScenarioForModel): paid (Opus 5.5) unless the
  // string names Opus 4.8 (`claude-opus-4-8-…`, or a legacy `claude-opus-4-5-…`),
  // which goes to the included one.
  // Likewise an unmapped Sonnet 5 string (`claude-sonnet-5[1m]`, a dated
  // `claude-sonnet-5-…`) goes to Sonnet 5's own tone; Sonnet 5.5 strings stay on
  // `Claude_Sonnet` and get the paid scenario from isSonnet55Model.
  // And an unmapped Fable string (a dated `claude-fable-5-1-…`) goes to
  // `Claude_Fable` rather than to Sonnet.
  if (/fable/i.test(model)) return "Claude_Fable";
  if (/opus/i.test(model)) return "Claude_Opus";
  if (/^claude/i.test(model)) {
    return SONNET_5_PATTERN.test(model) && !SONNET_5_5_PATTERN.test(model) ? "Claude_Sonnet_5" : "Claude_Sonnet";
  }
  return MODEL_TONES["m365-copilot"];
}

// --- Thinking levels ----------------------------------------------------------
//
// The web client's model selector gives some items a `thinkingLevels` list
// (RefreshNavPane, scripts/chathub-tones.mjs), and its request carries the
// picked level as `thinkingLevel`, beside `tone`, on StreamHub and Chathub alike
// (docs/hypotheses.md §73). A turn without one gets the item's default: medium
// for GPT-6.3 Astra, high for Fable. The server takes any string there (an
// unknown one answered as if none was sent), so only a tone's own levels go out.
const LOW_TO_MAX: readonly string[] = ["low", "medium", "high", "xhigh", "max"];

export const TONE_THINKING_LEVELS: Readonly<Record<string, readonly string[]>> = {
  Gpt_63_Astra_Reasoning: LOW_TO_MAX,
  Claude_Fable: LOW_TO_MAX,
};

/** The thinking levels a model's tone takes on Chat, lowest first; none for most. */
export function thinkingLevelsForModel(model: string): readonly string[] {
  return TONE_THINKING_LEVELS[getToneForModel(model)] ?? [];
}

/**
 * The `thinkingLevel` a turn sends for a request's `reasoning_effort`: the
 * effort itself when the tone takes it (`minimal` and `none` as `low`, and
 * `ultra`, Codex's level above `max`, as the tone's highest); null for a tone
 * without levels, no effort, or a value the tone doesn't take.
 */
export function thinkingLevelFor(tone: string, effort: string | undefined): string | null {
  const levels = TONE_THINKING_LEVELS[tone];
  const asked = effort?.trim().toLowerCase();
  if (!levels || !asked) return null;
  if (asked === "ultra") return levels.at(-1) ?? null;
  const wanted = asked === "minimal" || asked === "none" ? "low" : asked;
  return levels.includes(wanted) ? wanted : null;
}

// --- Scenario / licenseType routing -----------------------------------------
//
// The WS query string carries a `scenario` and a `licenseType`. We hardcoded
// `OfficeWebIncludedCopilot` + `Starter` (what a seat-included Copilot web
// client sends) for every turn. That silently capped which models the backend
// served: `Claude_Opus` and `Gpt_6_Reasoning` were accepted as tones, but at that
// time never reached a model on the included scenario — they returned M365's canned
// BotConnection apology, the "registered but dead" third state from §12.15.
//
// `scenario=OfficeWebPaidCopilot` is what unlocks them. `licenseType=Premium` is
// the value the paid scenario travels with, NOT a lever in its own right:
// flipping licenseType alone on the included scenario changes nothing (it does
// not grant access to different models). We send the pair for coherence with
// the real client and because the scenario is the load-bearing half.
//
// This is an entitlement, not a bypass: the account must actually hold paid /
// premium Copilot access. On a seat that doesn't, the paid scenario simply
// doesn't yield those models.
const DEFAULT_SCENARIO = "OfficeWebIncludedCopilot";
const DEFAULT_LICENSE_TYPE = "Starter";
const PAID_SCENARIO = "OfficeWebPaidCopilot";
const PAID_LICENSE_TYPE = "Premium";

/**
 * Tones that only serve under the paid scenario.
 *
 * Membership means ENTITLEMENT and nothing else. It is not a proxy for "is
 * metered", "needs lean framing" or "goes without the tool agent":
 * `Claude_Opus` happens to be both gated and drawing on a small priority-access
 * budget, but `Gpt_6_Reasoning` is gated and throttled exactly like every other
 * model, with no separate budget. The properties travelled together only while
 * Opus was the sole member, so nothing downstream should infer one from the
 * other — `defaultFramingForTone`, `parsePriorityAccessExhaustion` and
 * `toneUsesToolAgent` each decide for themselves.
 *
 * A model ID can opt out: `claude-opus-4.8` is the same tone on the included
 * scenario (INCLUDED_SCENARIO_MODELS), and isn't metered.
 *
 * `Claude_Sonnet_5` is here because its own model, Sonnet 5, only serves on the
 * paid scenario; on the included one the tone is Sonnet 4.6, which
 * `claude-sonnet` already reaches (tone-probe 2026-10-06, docs §26).
 *
 * `Gpt_6_Astra_Reasoning` is here for `Gpt_6_Reasoning`'s reason: the included
 * scenario answers with the BotConnection apology, the paid one serves
 * (2026-11-18, docs §45 F121).
 *
 * `Claude_Auto` is here for `Claude_Sonnet_5`'s reason: the model it names,
 * Opus 5.5, answers on the paid scenario, and on the included one the tone
 * self-IDs as a GPT model, which nothing should map (docs §62).
 *
 * `Gpt_62_Chat` is here for the same reason: on the paid scenario it self-IDs
 * as GPT-6.2, the model its selector item names, and on the included one it
 * self-IDs as the GPT-5 chat model and, like `Gpt_5_5_Chat` there, didn't know
 * who was elected pope in May 2025 (docs §71). Sending it here takes no route
 * from any account: a non-premium account is refused the model on both
 * scenarios.
 *
 * `Gpt_62_Sol_Reasoning` and `Gpt_62_Astra_Reasoning` are here for the same
 * reason (docs §72, 2026-12-15): on the paid scenario (and StreamHub
 * `officeweb`) they serve their 2026 models (`2026-06` and `2026-05`, verified
 * against 2026 events without Bing, with two-message streamed commentary and
 * deeper logic-puzzle reasoning), while on the included scenario both downgrade
 * to a `2025-12` one-message model. `Gpt_62_Sol_Reasoning` spends its
 * `GPT62SolQuery*` budget on both scenarios, `Gpt_62_Astra_Reasoning` lowers no
 * metering key on either, and a non-premium account is refused both tones on
 * the included scenario (`PremiumModelUnavailableForLicense`) and served no
 * model on the paid scenario (§61 F171), so no account loses a route.
 *
 * `Gpt_63_Astra_Reasoning` too: on the included scenario it answered a counting
 * problem in about 5 s without working it out, at every thinking level, and on
 * the paid one (and under StreamHub's `officeweb`) it reasoned for 90 s or more
 * at `max` and solved it (docs §73). A non-premium account is refused it on
 * both scenarios (§70 F196).
 */
export const PAID_SCENARIO_TONES: ReadonlySet<string> = new Set([
  "Claude_Opus",
  "Claude_Sonnet_5",
  "Gpt_6_Reasoning",
  "Gpt_6_Astra_Reasoning",
  "Gpt_62_Sol_Reasoning",
  "Gpt_62_Astra_Reasoning",
  "Claude_Auto",
  "Gpt_62_Chat",
  "Gpt_63_Astra_Reasoning",
]);

/**
 * Model IDs that need the paid scenario even though their TONE does not.
 *
 * `Claude_Sonnet` is one tone and two models: Sonnet 4.6 on the included
 * scenario, Sonnet 5.5 on the paid one. PAID_SCENARIO_TONES can't express that
 * (it would drag `claude-sonnet` onto Sonnet 5.5 too), so the choice lives on
 * the model ID. Unmapped strings a client may send for the same model
 * (`claude-sonnet-5.5[1m]`, a dated `claude-sonnet-5-5-…`) are caught by
 * SONNET_5_5_PATTERN rather than silently served by Sonnet 4.6.
 */
export const PAID_SCENARIO_MODELS: ReadonlySet<string> = new Set([
  "claude-sonnet-5.5",
]);
// `sonnet-5.5`, `sonnet-5-5`, `sonnet5_5`, `sonnet 5.5`, and anything after it —
// but not a dated `sonnet-5-2026…` and not a hypothetical `sonnet-5.50`.
const SONNET_5_5_PATTERN = /sonnet[-_ ]?5[-_. ]5(?!\d)/i;
// `sonnet-5`, `sonnet5`, `sonnet_5`, `sonnet 5`, and anything after it — but
// not `sonnet-4.5` / `sonnet-4-5` (the digit after the separator is 4), not a
// hypothetical `sonnet-50`, and not a dotted minor version (`sonnet-5.1`), which
// is some other model. Matches `sonnet-5-5` too: test SONNET_5_5_PATTERN first.
const SONNET_5_PATTERN = /sonnet[-_ ]?5(?!\d|\.\d)/i;

/** True when this model ID is Claude Sonnet 5.5, i.e. `Claude_Sonnet` + paid scenario. */
export function isSonnet55Model(model: string): boolean {
  return PAID_SCENARIO_MODELS.has(model) ||
    (getToneForModel(model) === "Claude_Sonnet" && SONNET_5_5_PATTERN.test(model));
}

/** True when this model ID is Claude Sonnet 5, i.e. the `Claude_Sonnet_5` tone. */
export function isSonnet5Model(model: string): boolean {
  return getToneForModel(model) === "Claude_Sonnet_5";
}

/**
 * Model IDs that need the INCLUDED scenario even though their tone is in
 * PAID_SCENARIO_TONES — the mirror image of PAID_SCENARIO_MODELS.
 *
 * `Claude_Opus` is Opus 5.5 on the paid scenario and Opus 4.8 on the included
 * one (Opus 4.5 until October 2026), and the included model serves only on a
 * premium account (docs §24, §36). Unmapped strings a client may send for it
 * (`claude-opus-4-8-…`, `claude-opus-4.5[1m]`) are caught by
 * INCLUDED_OPUS_PATTERN rather than silently served by Opus 5.5 — which would
 * also spend the priority-access budget.
 */
export const INCLUDED_SCENARIO_MODELS: ReadonlySet<string> = new Set([
  "claude-opus-4.8",
  "claude-opus-4.5",
]);
// `opus-4.8`, `opus-4-8`, `opus4_8`, `opus 4.8` (and the same for 4.5), and
// anything after it — but not `opus-4` / `opus-4-1` / `opus-4.6`, and not a
// hypothetical `opus-4.50`.
const INCLUDED_OPUS_PATTERN = /opus[-_ ]?4[-_. ][58](?!\d)/i;

/**
 * True when this model ID names the included scenario's Opus (Opus 4.8; the
 * legacy Opus 4.5 IDs reach it too), i.e. `Claude_Opus` + included scenario.
 */
export function isIncludedOpusModel(model: string): boolean {
  return INCLUDED_SCENARIO_MODELS.has(model) ||
    (getToneForModel(model) === "Claude_Opus" && INCLUDED_OPUS_PATTERN.test(model));
}

// --- Which tool requests carry the Copilot Studio tool agent ------------------
//
// The proxy attaches its declarative tool agent to tool requests, because the
// GPT chat path won't act without it. Some tones must NOT get it:
//
// - Claude tones tool-call reliably agent-less (F23), and a non-premium
//   account's agent path doesn't serve Claude at all — a dead route in October
//   (BotConnection, `result: InternalError`; hypotheses §22 F44), a licence
//   refusal now, with the agent or without it (§49 F146, §72 F209). The
//   exception is `Claude_Opus` (AGENT_CLAUDE_TONES).
// - `Gpt_6_Reasoning` didn't serve with the agent attached on any account in
//   October: the same dead route, 4/4 across a premium and a non-premium
//   account, while the same tone agent-less answered as GPT-6 (§22 F45, #41).
//   Its bench score (24/30, §17) was measured agent-less.
// - Tones in PREMIUM_ONLY_AGENT_TONES take the agent only on a premium
//   account; on a non-premium one it was the same dead route, learned at
//   runtime, and is now a licence refusal, as for Claude.
//
// Listed by exact tone. Check a new tone with `scripts/agent-tone-probe.mjs`
// on BOTH kinds of account before deciding which side it belongs on.
export const AGENTLESS_TOOL_TONES: ReadonlySet<string> = new Set([
  "Gpt_6_Reasoning",
]);

/**
 * Claude tones that DO take the tool agent; every other `Claude_*` tone goes
 * agent-less.
 *
 * - `Claude_Opus`: both models serve either way on a premium account, and take
 *   the agent. On the included scenario (`claude-opus-4.8`, Opus 4.8) agent-less
 *   tool-calls as well on relay_batch, the shipped framing (30/30 each, 2.60 vs
 *   2.53 turns per task, p = 0.80), but has its own code interpreter, and
 *   without a framing that steers it out it works there instead of in the
 *   harness: `baseline` solved 1/10 agent-less, 7 sandbox turns, vs 8/10 with
 *   the agent (docs §36). Opus 4.5, the included model before it, served ONLY
 *   with the agent (§24). On the paid scenario (`claude-opus`, Opus 5.5) the
 *   agent keeps both Opus models on the same path and the same framing.
 *   There is no agent-less fallback to learn (it isn't in
 *   PREMIUM_ONLY_AGENT_TONES): a non-premium account can't reach either model
 *   at all — the paid scenario is unlicensed there (F46), and the included one
 *   refuses the tone by licence, with the agent and without it (§72 F209;
 *   isPremiumOnlyModel).
 *
 * Not `Claude_Sonnet` or `Claude_Sonnet_5` (docs §30, benched on a premium
 * account, where their agent route serves). The agent takes Sonnet 4.6,
 * Sonnet 5 and Sonnet 5.5 out of their own sandboxes, but costs more than
 * that's worth: Sonnet 5 (`Claude_Sonnet_5`, paid) reads
 * the agent's enterprise tools against the harness and refuses it (10/20 vs
 * 19/20 agent-less); Sonnet 4.6 (`Claude_Sonnet`, included) solves the same
 * but spends one more turn per real-pi run (4.4 vs 3.5), using pi's `edit`
 * where relay_batch merges fix and check into one shell call; Sonnet 5.5
 * (`Claude_Sonnet`, paid) gains nothing measurable either way.
 */
export const AGENT_CLAUDE_TONES: ReadonlySet<string> = new Set([
  "Claude_Opus",
]);

/**
 * Tones whose agent route serves only on a PREMIUM account (a paid Microsoft
 * 365 Copilot seat). On a non-premium account the agent-attached turn was a
 * dead route — BotConnection apology, final `result: InternalError`, no
 * content — while the same tone agent-less served normally (October 2026; M365
 * now refuses such an account both tones by licence either way, docs §49 F146,
 * #237).
 *
 * - `Gpt_6_Sol_Reasoning`: agent attached, premium serves GPT-6 on both
 *   scenarios (4/4), non-premium is dead (2/2) (#23, agent-tone-probe
 *   2026-10-02).
 * - `Gpt_61_Sol_Reasoning`: the same split — agent attached, premium serves on
 *   both scenarios (8/8), non-premium is dead on both accounts (3/3)
 *   (agent-tone-probe 2026-10-06, docs §27).
 *
 * Nothing on the token says which kind of account this is, so the proxy finds
 * out by trying: the first tool request on such a tone carries the agent, and
 * an `InternalError` with no content marks the route dead for the rest of the
 * process (`noteAgentRouteDead`). The request is re-sent agent-less. That no
 * longer helps a non-premium account: the licence refusal isn't an
 * `InternalError`, comes without the agent too, and ends in a 502 (#155).
 *
 * The premium account ALSO gets that exact wire state now and then, as a
 * one-off: same BotConnection apology, same `InternalError`, mid-conversation
 * after the agent had answered (1 in ~250 agent turns, 2026-10-02, §23). So one
 * answered agent turn settles it the other way (`noteAgentRouteAlive`): from
 * then on an `InternalError` is a transient, handled like on any other tone.
 */
export const PREMIUM_ONLY_AGENT_TONES: ReadonlySet<string> = new Set([
  "Gpt_6_Sol_Reasoning",
  "Gpt_61_Sol_Reasoning",
]);

// What this process has learned about the agent route, per tone. The proxy
// serves one account, so this is per-account knowledge; a restart re-learns it.
const deadAgentRoutes = new Set<string>();
const aliveAgentRoutes = new Set<string>();

/**
 * Record that this account's agent route doesn't serve `tone` (see
 * PREMIUM_ONLY_AGENT_TONES). Returns false, and records nothing, when the route
 * has already answered in this process: then the failure was a transient.
 */
export function noteAgentRouteDead(tone: string): boolean {
  if (aliveAgentRoutes.has(tone)) return false;
  deadAgentRoutes.add(tone);
  return true;
}

/** Record that this account's agent route answered for `tone`. */
export function noteAgentRouteAlive(tone: string): void {
  aliveAgentRoutes.add(tone);
}

/** Whether this process has seen the agent route answer for `tone`. */
export function isAgentRouteAlive(tone: string): boolean {
  return aliveAgentRoutes.has(tone);
}

/** Forget everything learned about agent routes. For tests. */
export function resetAgentRoutes(): void {
  deadAgentRoutes.clear();
  aliveAgentRoutes.clear();
}

/** Whether a tool request on this tone should carry the tool agent. */
export function toneUsesToolAgent(tone: string): boolean {
  if (AGENTLESS_TOOL_TONES.has(tone) || deadAgentRoutes.has(tone)) return false;
  if (/^Claude_/i.test(tone)) return AGENT_CLAUDE_TONES.has(tone);
  return true;
}

/**
 * The agent decision for one tool request, with the `M365_FORCE_AGENT`
 * override applied: `1` (or `true`/`on`/`yes`) always attaches it, `0` (or
 * `false`/`off`/`no`) never does, anything else leaves it to toneUsesToolAgent.
 */
export function toolRequestUsesAgent(tone: string): boolean {
  const force = optionalEnvFlag("M365_FORCE_AGENT");
  if (force !== undefined) return force;
  return toneUsesToolAgent(tone);
}

/**
 * The agent decision for one request of any kind. Tool requests follow
 * toolRequestUsesAgent; a tool-less request never carries it. Opus 4.5 needed
 * it even then, since the agent was its only route (docs §24); Opus 4.8, which
 * replaced it, serves agent-less too (§36).
 */
export function requestUsesAgent(model: string, hasTools: boolean): boolean {
  // The StreamHub transport carries no declarative agent (session.ts).
  if (getTransportForModel(model) === "streamhub") return false;
  return hasTools && toolRequestUsesAgent(getToneForModel(model));
}

// --- Bing on the agent-less path -------------------------------------------------
//
// An agent-less turn carries M365's Bing plugin (`BingWebSearch`), as the web
// client's does. On some accounts that alone pushes a tone over its input
// limit: on the test account GPT-6 and GPT-5.5 Think Deeper answer even a
// one-line prompt with `InvalidRequest` / `InputTokenLimitExceeded` when the
// plugin rides along, and serve it without (2026-11-11, §40; the §39 F105
// refusals). Elsewhere these tones search fine, so the proxy learns it per
// tone at runtime, like the dead agent route: the handler re-sends the refused
// request without the plugin and records the tone here.
const webSearchOverflowTones = new Set<string>();

/** Record that the Bing plugin pushes `tone` over its input limit. Returns false if already known. */
export function noteWebSearchOverflow(tone: string): boolean {
  if (webSearchOverflowTones.has(tone)) return false;
  webSearchOverflowTones.add(tone);
  return true;
}

/** Whether an agent-less turn on this tone carries the Bing plugin. */
export function toneUsesWebSearch(tone: string): boolean {
  return !webSearchOverflowTones.has(tone);
}

/** Forget what was learned about the Bing plugin. For tests. */
export function resetWebSearchOverflow(): void {
  webSearchOverflowTones.clear();
}

// --- Transport -----------------------------------------------------------------
//
// Two chat transports reach the same backend. Chathub
// (`wss://substrate.office.com/m365Copilot/Chathub/…`) is the old web client's
// (m365.cloud.microsoft), and the one the proxy was built on. StreamHub
// (`wss://substrate.svc.cloud.microsoft/m365Copilot/StreamHub/…`) is the new web
// client's (copilot.cloud.microsoft): the same SignalR JSON protocol, but the
// chat goes up as a `chat_request` stream item and the answer comes back as
// `message_part` items (session.ts, docs/m365-copilot-api.md §13). The same
// Sydney token opens both.

export type Transport = "chathub" | "streamhub";

/**
 * The transport turns travel on: StreamHub under `M365_TRANSPORT=streamhub`,
 * Chathub otherwise.
 *
 * StreamHub is for accounts whose Chathub refuses tones that StreamHub serves:
 * on the test account, Chathub answers every GPT-6 prompt with
 * `InputTokenLimitExceeded`, even a 46-character one, under the paid scenario
 * (§39 F105) and under `officeweb`, and GPT-6 serves over StreamHub (§40).
 */
export function getTransport(): Transport {
  return process.env.M365_TRANSPORT?.trim().toLowerCase() === "streamhub" ? "streamhub" : "chathub";
}

/**
 * Model IDs whose turns go over StreamHub whatever M365_TRANSPORT says, under
 * their own scenario (getScenarioForModel), not StreamHub's `officeweb`.
 *
 * `claude-auto` (`Claude_Auto`, Opus 5.5 by self-ID): over Chathub's paid
 * scenario each turn spends Opus's priority-access budget, as `claude-opus`
 * does; over StreamHub's paid scenario it spends none (docs §62).
 */
export const STREAMHUB_MODELS: ReadonlySet<string> = new Set([
  "claude-auto",
]);

/** The transport this model's turns travel on: StreamHub for STREAMHUB_MODELS, else getTransport. */
export function getTransportForModel(model: string): Transport {
  return STREAMHUB_MODELS.has(model) ? "streamhub" : getTransport();
}

/**
 * The `scenario`/`licenseType` pair for a StreamHub turn: the new web client's
 * own, `officeweb` + `Premium`, for every model. The Chathub-era scenarios
 * don't carry over: under `OfficeWebIncludedCopilot` StreamHub refuses GPT-6.1
 * Sol with `InputTokenLimitExceeded`, as Chathub does (§39 F105), and serves it
 * under `officeweb`. The price is the model-ID distinctions that ride on the
 * scenario: under `officeweb` `Claude_Sonnet` is Sonnet 5.5 (2026-11-11, §40).
 * With Work IQ off (workIqEnabled) it is the paid scenario, as the web client's.
 * `M365_SCENARIO` / `M365_LICENSE_TYPE` win, as on Chathub.
 */
export function getStreamHubScenario(): ScenarioRouting {
  return {
    scenario: process.env.M365_SCENARIO ?? (workIqEnabled() ? "officeweb" : PAID_SCENARIO),
    licenseType: process.env.M365_LICENSE_TYPE ?? PAID_LICENSE_TYPE,
  };
}

/**
 * `M365_WORK_IQ=0` sends StreamHub turns as the web client does with its Work IQ
 * switch off: under the paid scenario (getStreamHubScenario) and without the
 * built-in BizChat entry (`bizchat-as-gpt-scenario`, session.ts). With Work IQ on,
 * the client's default and the proxy's, M365 searches the user's work files
 * (OneDrive, SharePoint) on its own and answers from them, other people's
 * documents included (hypotheses §64 F182). On unless set to 0/false/off/no.
 */
export function workIqEnabled(): boolean {
  return envFlag("M365_WORK_IQ", true);
}

/** The included scenario: the one a non-premium account is served under. */
export const INCLUDED_SCENARIO = DEFAULT_SCENARIO;

/**
 * The transport and `scenario`/`licenseType` pair a turn for this model goes
 * out under: StreamHub's pair (`getStreamHubScenario`) under
 * `M365_TRANSPORT=streamhub`, the model's own (`getScenarioForModel`) on
 * Chathub. A model in STREAMHUB_MODELS goes over StreamHub under its own pair,
 * whatever the variable says. The session logs it as its "Routing:" line.
 */
export function getTurnRouting(model: string): ScenarioRouting & { transport: Transport } {
  if (STREAMHUB_MODELS.has(model)) return { transport: "streamhub", ...getScenarioForModel(model) };
  const transport = getTransport();
  return { transport, ...(transport === "streamhub" ? getStreamHubScenario() : getScenarioForModel(model)) };
}

/**
 * Whether this model ID is the included scenario's Opus (Opus 4.8; docs §24, §36).
 * In October every turn on it from an account without premium (a paid Microsoft
 * 365 Copilot seat) was the dead route — BotConnection apology, final `result:
 * InternalError` — with the agent and without it, so there was nothing to fall
 * back to. M365 now refuses such an account every Claude and GPT-6.x model by
 * licence instead (docs §49 F146, §72 F209), which the handler doesn't read yet
 * (#155).
 */
export function isPremiumOnlyModel(model: string): boolean {
  return isIncludedOpusModel(model);
}

export interface ScenarioRouting {
  scenario: string;
  licenseType: string;
}

function routing(paid: boolean): ScenarioRouting {
  return {
    scenario: process.env.M365_SCENARIO ?? (paid ? PAID_SCENARIO : DEFAULT_SCENARIO),
    licenseType: process.env.M365_LICENSE_TYPE ?? (paid ? PAID_LICENSE_TYPE : DEFAULT_LICENSE_TYPE),
  };
}

/**
 * The `scenario`/`licenseType` pair a given tone must be requested under.
 * Env overrides (`M365_SCENARIO` / `M365_LICENSE_TYPE`) win, so a tenant whose
 * entitlement is named differently can still be driven without a code change.
 * Prefer getScenarioForModel when a model ID is at hand: a tone alone can't
 * tell Sonnet 4.6 from Sonnet 5.5.
 */
export function getScenarioForTone(tone: string): ScenarioRouting {
  return routing(PAID_SCENARIO_TONES.has(tone));
}

/**
 * The scenario a MODEL ID must be requested under: paid when its tone is in
 * `PAID_SCENARIO_TONES` (Opus, Sonnet 5, GPT-6, GPT-6 Astra, GPT-6.2 Sol,
 * GPT-6.2 Astra, `Claude_Auto`, GPT-6.2, GPT-6.3 Astra) or when the ID itself
 * selects the paid model behind a shared tone (Sonnet 5.5); included when the
 * ID selects the included model behind a paid tone (Opus 4.8). This is what
 * session.ts routes on.
 */
export function getScenarioForModel(model: string): ScenarioRouting {
  if (isIncludedOpusModel(model)) return routing(false);
  return routing(PAID_SCENARIO_TONES.has(getToneForModel(model)) || isSonnet55Model(model));
}

/**
 * The priority-access budget this model's turns draw on, or null when it isn't
 * metered: Opus on the paid scenario (Opus 5.5) and `Claude_Sonnet` on the paid
 * scenario (Sonnet 5.5). Opus 4.8, Sonnet 4.6 and Sonnet 5 aren't metered.
 * Follows the scenario the request will really use, `M365_SCENARIO` included.
 */
export function meteredBudgetOf(model: string): MeteredBudget | null {
  if (getScenarioForModel(model).scenario !== PAID_SCENARIO) return null;
  const tone = getToneForModel(model);
  if (tone === "Claude_Opus") return "opus";
  if (tone === "Claude_Sonnet") return "sonnet-5.5";
  return null;
}

/**
 * The env var naming a single-fallback budget's model (Opus 5.5, Sonnet 5.5).
 * The GPT-6.x Sol family uses an ordered lineage in `M365_GPT_SOL_FALLBACK_CHAIN`
 * instead, because it falls through more than one previous generation; GPT-6.3
 * Astra has no fallback.
 */
export const PRIORITY_ACCESS_FALLBACK_ENV: Readonly<Partial<Record<MeteredBudget, string>>> = {
  opus: "M365_OPUS_FALLBACK_MODEL",
  "sonnet-5.5": "M365_SONNET_FALLBACK_MODEL",
};

/**
 * Ordered GPT Sol lineage, comma-separated, e.g.
 * `gpt-6.2-sol,gpt-6.1-sol,gpt-6-sol`. A request for any listed model falls
 * through to the entries after it when that model's priority-access budget is
 * exhausted (each is tried in turn, in a fresh conversation); the last entry
 * has no proxy-level fallback and answers 429 when it too is exhausted, leaving
 * the client's own provider fallback (e.g. Hermes' OpenCode Go chain) to take
 * over. Only known model IDs are kept; duplicates collapse. Unset means no
 * proxy-level GPT Sol fallback.
 */
export const GPT_SOL_FALLBACK_CHAIN_ENV = "M365_GPT_SOL_FALLBACK_CHAIN";

/** Parse the GPT Sol fallback lineage from the environment (empty when unset/invalid). */
export function gptSolFallbackLineage(): string[] {
  const raw = process.env[GPT_SOL_FALLBACK_CHAIN_ENV]?.trim();
  if (!raw) return [];
  const seen = new Set<string>();
  const out: string[] = [];
  for (const part of raw.split(",")) {
    const id = part.trim();
    if (!id || seen.has(id) || !(id in MODEL_TONES) || !getToneForModel(id)) continue;
    seen.add(id);
    out.push(id);
  }
  return out;
}

/**
 * The ordered fallback models to try when `model` (the requested ID) hits its
 * priority-access budget. Opus 5.5 and Sonnet 5.5 keep their single opt-in env
 * fallback; the GPT Sol family walks the suffix of `M365_GPT_SOL_FALLBACK_CHAIN`
 * after `model`. Empty when no fallback is configured for `model`.
 */
export function priorityAccessFallbackModels(model: string): string[] {
  const budget = meteredBudgetOf(model);
  if (budget === "opus" || budget === "sonnet-5.5") {
    const single = priorityAccessFallbackModel(budget);
    return single ? [single] : [];
  }
  const lineage = gptSolFallbackLineage();
  const idx = lineage.indexOf(model);
  return idx < 0 ? [] : lineage.slice(idx + 1);
}

/**
 * The model to serve a metered request with once its priority-access budget is
 * used up, instead of a 429: `M365_OPUS_FALLBACK_MODEL` for Opus 5.5 (typically
 * `claude-opus-4.8`), `M365_SONNET_FALLBACK_MODEL` for Sonnet 5.5 (typically
 * `claude-sonnet-5`). Opt-in, because it swaps the model: the response's
 * `model` field then names the one that answered. Ignored when it names a
 * metered model itself. Null for a budget with no such variable.
 */
export function priorityAccessFallbackModel(budget: MeteredBudget): string | null {
  const name = PRIORITY_ACCESS_FALLBACK_ENV[budget];
  const v = name ? process.env[name]?.trim() : undefined;
  if (!v || meteredBudgetOf(v)) return null;
  return v;
}

export function getAvailableModels(): string[] {
  return Object.keys(MODEL_TONES);
}

export function decodeJwt(token: string) {
  const payload = token.split(".")[1];
  const padded = payload + "=".repeat((4 - (payload.length % 4)) % 4);
  const raw = JSON.parse(Buffer.from(padded, "base64").toString());
  return JwtClaims.parse(raw);
}

/**
 * The streaming result of one M365 Copilot turn. Implemented by
 * `CopilotSession.chat` (session.ts); async-iterate it for delta text and read
 * the getters for the turn's diagnostic metadata after it completes.
 */
/** One generated image, as carried on a GraphicArt frame (§14). URLs point at
 *  designerapp.officeapps.live.com and need the designerappservice token to
 *  fetch — see `fetchImageBytes` / `generateImage`. */
export interface CapturedImage {
  referenceUrls: string[];
  fileToken?: string;
  pollUrl?: string;
  size?: string;
  orientation?: string;
  /** Server status; 2 = ready (observed). */
  status?: number;
}

export interface CopilotStream {
  [Symbol.asyncIterator](): AsyncIterator<string>;
  fullText: string;
  /** Generated images captured this turn (empty unless image gen was requested
   *  and the server returned a GraphicArt frame). */
  images: CapturedImage[];
  /** True if the server returned content (deltas or full text) */
  hasContent: boolean;
  /** Throttle info if provided by M365 */
  throttle: { current: number; max: number } | null;
  /** `DeepLeo` (reasoning) / `3PDeclarativeAgent` (agent) / etc.  */
  contentOrigin?: string | null;
  /** True if any bot message this turn came from `contentOrigin: "Apology"` — the
   *  prompt filter's canned refusal ("Sorry, it looks like I can't chat about
   *  this…"). `contentOrigin` keeps only the last message's origin, and the final
   *  item restates the bot message under another one. */
  apology?: boolean;
  /** Last seen messageType (e.g. `Disengaged`, `EndOfRequest`). Null when M365 sends an unmistakably content message. */
  messageType?: string | null;
  /** Server-assigned bot message id, useful for telemetry correlation. */
  messageId?: string | null;
  /** Per-message classifier scores from M365 (BotOffense / dea_violation).
   *  Highest values across the response. Drives the "how close to Disengaged are we" metric. */
  scores?: Record<string, number> | null;
  /** Authoritative server-side turn count for this conversation. */
  turnCount?: number | null;
  /** `Completed` etc. */
  turnState?: string | null;
  /** The final item's `result`: `{value:"Success"}`, or `{value:"Throttled",
   *  errorCode:"PerUserThrottled", message}` when the account is rate-limited. */
  result?: { value: string; errorCode?: string; message?: string } | null;
  /** The final item's `throttling.metering` as `{budget: remainingAllowance}`
   *  (e.g. `ClaudeOpusQueryDaily`, `ClaudeOpusQuery75`), read after the turn.
   *  Paid-scenario turns only (docs §24 F55). */
  metering?: Record<string, number> | null;
  /** True if the model triggered a native custom action this turn (H-NATIVE-6). */
  sawAction?: boolean;
  /** Copilot credits charged for the turn (the agent runtime's `cq` events). */
  credits?: number | null;
  /** Tool calls the agent runtime's own agent made in its cloud workspace (`rl.tc`). */
  agentToolCalls?: number;
  /** The model's chain of thought this turn (`ChainOfThoughtSummary` messages,
   *  joined by blank lines); empty when the model sent none. */
  reasoning?: string;
}
