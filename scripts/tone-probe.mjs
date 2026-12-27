// RE probe (H8.6): which `tone` strings are real models vs silent fallback?
// g365 uses Gpt_5_5_Chat/Gpt_5_5_Reasoning; MS shipped Claude in Copilot.
// A bogus control tone reveals how the server treats an unknown tone
// (error => it validates tones; content => it silently falls back).
//
// Tone validation is THREE-state (§12.15), and the third state is the trap:
//   live             → content + contentOrigin "DeepLeo"
//   rejected         → type:3 error "Failed to invoke 'Chat'", ~250ms
//   registered-dead  → canned apology + contentOrigin "BotConnection", ~1.6s
// So "it didn't error" is NOT evidence a tone works — require DeepLeo.
//
// A tone can also be dead on ONE entitlement and live on another: Claude_Opus
// used to deflect with the BotConnection apology under the default included scenario
// and serve normally under `scenario=OfficeWebPaidCopilot`. Cells below carry
// their own scenario so that difference is visible in one sweep rather than
// being misfiled as a dead tone (which is what the old F23 "Opus 0/3" was, and
// then again what §12.15's "Gpt_5_6_Chat is dead" was — that one was gated too,
// and has since been ungated entirely, so a "dead" cell is worth re-probing).
//
// So: never conclude "dead" from a single scenario, and treat the third state
// as a property of the CONNECTION, not of the tone.
//
// Over StreamHub (M365_TRANSPORT=streamhub) the proxy sends every model under
// one scenario pair, so there each tone is probed once, under that pair.
//
// Usage: M365_NO_INTERACTIVE=1 CHROMIUM_PATH=$(which chromium) node scripts/tone-probe.mjs
// Cost: 1 message per cell. A full sweep includes priority-metered Opus and
// Sonnet and credit-billed Astra and Fable; other/unknown tones may also cost.
// Obtain spending approval and check current pricing before any live probe.
// Use --only=TONE --included --dry-run to inspect one selection offline.
// The full sweep has no throttle-stop; 1.5s spacing is not a safe cadence.

import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { getToken, decodeJwt, getStreamHubScenario, getTransport, parsePriorityAccessExhaustion } from "../packages/core/dist/index.mjs";
import { oneTurn } from "./_probe-chat.mjs";
import { isLicenceRefusal } from "./agent-tone-probe.mjs";

const INCLUDED = { scenario: "OfficeWebIncludedCopilot", licenseType: "Starter" };
const PAID = { scenario: "OfficeWebPaidCopilot", licenseType: "Premium" };

/** @type {{tone: string, note: string, scenario?: string, licenseType?: string}[]} */
const TONES = [
  { tone: "magic", note: "known good (baseline)" },
  { tone: "Gpt_5_5_Chat", note: "g365 current" },
  { tone: "Gpt_5_5_Reasoning", note: "g365 current" },
  { tone: "Gpt_5_6_Reasoning", note: "confirmed live 2026-08-06" },
  // Gpt_5_6_Chat: paired, because this is the tone §12.15 recorded as "dead"
  // on the strength of included-scenario probes alone while it was serving
  // fine on the paid one (§18 F33). Both cells should now be DeepLeo — the
  // included one is the regression detector if Microsoft re-gates it.
  { tone: "Gpt_5_6_Chat", note: "included scenario: expect DeepLeo — BotConnection here means re-gated", ...INCLUDED },
  { tone: "Gpt_5_6_Chat", note: "PAID scenario: expect DeepLeo (it served here even while gated)", ...PAID },
  { tone: "Gpt_6_Chat", note: "REJECTED outright — validator error, not the 5.6 deflection" },
  // One tone, TWO models: Sonnet 4.6 on included, Sonnet 5.5 on paid (it was
  // Sonnet 5 until 2026-10-06, docs §26). Sonnet 5 moved to `Claude_Sonnet_5`,
  // which is Sonnet 4.6 on included. On a premium account all cells read LIVE
  // with this `pong` prompt — LIVE says a model answered, not which one; a
  // self-ID prompt is what tells them apart. A non-premium account gets
  // ClaudeUnavailableForLicense.
  { tone: "Claude_Sonnet", note: "included scenario: Claude Sonnet 4.6 (2025-08)", ...INCLUDED },
  { tone: "Claude_Sonnet", note: "PAID scenario: Claude Sonnet 5.5 (model ID claude-sonnet-5.5, cutoff 2026-06 as of 2026-12-15, §72) — spends its priority access", ...PAID },
  { tone: "Claude_Sonnet_5", note: "PAID scenario: Claude Sonnet 5 (model ID claude-sonnet-5, 2026-01)", ...PAID },
  { tone: "Anthropic_Claude", note: "speculative Claude" },
  { tone: "Claude_Reasoning", note: "accepted but actually GPT-5 — don't use" },

  // Opus, both entitlements, so the scenario effect is measured not assumed.
  // The included cell is Opus 4.8 (`claude-opus-4.8`), on a premium account
  // only, agent-less as well as with the agent (agent-tone-probe.mjs); a
  // non-premium account now gets ClaudeUnavailableForLicense (§72; was the
  // BotConnection apology before Nov 2026). It was Opus 4.5 until
  // October 2026, which was dead here agent-less on every account (§24, §36).
  { tone: "Claude_Opus", note: "included scenario: expect DeepLeo + Opus 4.8 (2026-01) on a premium account, ClaudeUnavailableForLicense on a non-premium one (§72; was BotConnection before Nov 2026)", ...INCLUDED },
  { tone: "Claude_Opus", note: "PAID scenario: expect DeepLeo + Opus 5.5 (2026-06; spends priority access)", ...PAID },

  // Claude_Auto (`claude-auto`, §62), paired too: on the paid scenario it
  // self-IDs as Opus 5.5 (2026-06), on the included one as a GPT model. Its
  // paid turns spend Opus's priority-access budget over Chathub, as
  // Claude_Opus's do, and none over StreamHub (re-confirmed 0/8 on 2026-12-15,
  // §72), which is why the proxy always sends `claude-auto` over StreamHub. A
  // non-premium account gets ClaudeUnavailableForLicense.
  { tone: "Claude_Auto", note: "included scenario: expect DeepLeo + a GPT model by self-ID", ...INCLUDED },
  { tone: "Claude_Auto", note: "claude-auto — PAID scenario: expect DeepLeo + Opus 5.5 (2026-06) by self-ID (over Chathub spends priority access; over StreamHub doesn't, §62/§72)", ...PAID },

  // GPT-6, paired. Used to return the BotConnection apology on included and
  // GPT-6 on paid; on 2026-12-15 on a premium account both scenarios served
  // DeepLeo and self-IDed as GPT 5.5 (2024-06), while a non-premium account got
  // PremiumModelUnavailableForLicense (§72). Not separately metered.
  { tone: "Gpt_6_Reasoning", note: "included scenario: was BotConnection; on 2026-12-15 DeepLeo (GPT 5.5 2024-06) on premium, PremiumModelUnavailableForLicense on non-premium (§72)", ...INCLUDED },
  { tone: "Gpt_6_Reasoning", note: "PAID scenario: expect DeepLeo on premium (2026-12-15: GPT 5.5 2024-06, §72)", ...PAID },

  // GPT-6 Sol ("GPT 6.0 Sol" in the web client, #23). LIVE on a premium account
  // on both scenarios; non-premium accounts are refused by licence (§49 F146).
  // `Gpt_6_Sol_Chat` is accepted and unmapped: on 2026-12-15 it gave a 2025-12
  // cutoff on both scenarios on a premium account (previously 2024-06 on
  // included and GPT-6 reasoning on paid / StreamHub `officeweb`, §63 F180, §72).
  { tone: "Gpt_6_Sol_Reasoning", note: "gpt-6-sol — included scenario: expect DeepLeo on premium, PremiumModelUnavailableForLicense on non-premium", ...INCLUDED },
  { tone: "Gpt_6_Sol_Chat", note: "unmapped: 2025-12 on both scenarios on premium (2026-12-15, §72), PremiumModelUnavailableForLicense on non-premium", ...INCLUDED },

  // GPT-6.1 Sol ("GPT-6.1 Sol" in the web client, §27). LIVE on the included
  // scenario on a premium account without spending its budget; the paid
  // scenario spends GPT61SolQueryDaily/Weekly (40/day, 75/week, §66 F188, §72),
  // so there's no paid cell here.
  { tone: "Gpt_61_Sol_Reasoning", note: "gpt-6.1-sol — included scenario: expect DeepLeo on premium (unmetered here)", ...INCLUDED },

  // GPT-6.2 Sol and GPT-6.2 Astra (web client, 2026-11-17, §45; scenario split
  // confirmed 2026-12-15, §72): on the paid scenario (and StreamHub `officeweb`)
  // they serve their 2026 models (`2026-06` and `2026-05`, verified against 2026
  // events), while on the included scenario both downgrade to a `2025-12` model.
  // Both are now in PAID_SCENARIO_TONES; `Gpt_62_Sol_Reasoning` spends
  // GPT62SolQuery* on both scenarios, and `Gpt_62_Astra_Reasoning` spends no
  // metering key on either. GPT-6 Astra gives the BotConnection apology on
  // included and serves on paid (3/3 logic-puzzle solves, §72).
  { tone: "Gpt_62_Sol_Reasoning", note: "included scenario: DeepLeo on premium (2025-12 downgrade; still spends GPT62SolQuery*)", ...INCLUDED },
  { tone: "Gpt_62_Sol_Reasoning", note: "gpt-6.2-sol — PAID scenario: expect DeepLeo (2026-06, spends GPT62SolQuery*)", ...PAID },
  { tone: "Gpt_62_Astra_Reasoning", note: "included scenario: DeepLeo on premium (2025-12 downgrade)", ...INCLUDED },
  { tone: "Gpt_62_Astra_Reasoning", note: "gpt-6.2-astra — PAID scenario: expect DeepLeo (2026-05; uses credits)", ...PAID },
  { tone: "Gpt_6_Astra_Reasoning", note: "included scenario: expect the BotConnection apology", ...INCLUDED },
  { tone: "Gpt_6_Astra_Reasoning", note: "gpt-6-astra — PAID scenario: expect DeepLeo (2025-12; uses credits)", ...PAID },

  // GPT-6.3 Astra (§70, §73): StreamHub's validator rejected it on 2026-11-17
  // (§45 F121); on 2026-12-14 it was LIVE on both scenarios on a premium
  // account, whose metering map has no GPT63AstraQuery key, and a non-premium
  // account was refused it on both (PremiumModelUnavailableForLicense). Listed
  // in the web client's model selector on credit-billed accounts, where it
  // reasons on paid/`officeweb` and answers without working problems out on
  // included (§73; on non-credit-billed accounts it does not reason on any
  // route, §73 F221). The proxy routes it on the paid scenario
  // (PAID_SCENARIO_TONES).
  { tone: "Gpt_63_Astra_Reasoning", note: "included scenario: DeepLeo on a premium account (does not reason here), PremiumModelUnavailableForLicense on a non-premium one", ...INCLUDED },
  { tone: "Gpt_63_Astra_Reasoning", note: "gpt-6.3-astra — PAID scenario: expect DeepLeo on a premium account (reasons on credit-billed accounts, §73)", ...PAID },

  // GPT-6.3 Supernova (§71 H71a, §72): unmapped, not in the model selector.
  // On 2026-12-15 LIVE on both scenarios and StreamHub on a premium account
  // (2025-12, tool agent supported, no metering key lowered), and refused with
  // PremiumModelUnavailableForLicense on a non-premium account with and without
  // the agent.
  { tone: "Gpt_63_Supernova_Reasoning", note: "unmapped: included scenario — DeepLeo (2025-12) on premium, PremiumModelUnavailableForLicense on non-premium (§72)", ...INCLUDED },
  { tone: "Gpt_63_Supernova_Reasoning", note: "unmapped: PAID scenario — DeepLeo (2025-12) on premium (§72)", ...PAID },

  // GPT-6.2 (`Gpt_62_Chat`, §71), the web client's "GPT-6.2" item. On
  // 2026-12-14 it served a premium account on both scenarios and over
  // StreamHub. It self-IDed as GPT-6.2 on the paid scenario and under
  // `officeweb`, and as the GPT-5 chat model on the included one. A non-premium
  // account was refused it on every route (PremiumModelUnavailableForLicense).
  // The proxy routes it on the paid scenario (PAID_SCENARIO_TONES).
  { tone: "Gpt_62_Chat", note: "included scenario: DeepLeo on a premium account (self-IDs as the GPT-5 chat model), PremiumModelUnavailableForLicense on a non-premium one", ...INCLUDED },
  { tone: "Gpt_62_Chat", note: "gpt-6.2 — PAID scenario: expect DeepLeo on a premium account (self-IDs as GPT-6.2)", ...PAID },

  // MAI Flash (`Mai_Auto`, §76), listed as "MAI Flash" in the web client's
  // model selector on accounts where it has rolled out. There it serves on the
  // included scenario (2026-03 cutoff, ChainOfThoughtSummary, verified against
  // Feb 2026 events without search). On accounts without it in the selector,
  // the tone is accepted and falls back to the account/scenario's GPT model.
  // `Mai_Pro` and `Mai_Flash` are accepted too and unmapped: on 2026-12-15 they
  // served GPT-5 (included) / GPT-5.6 (paid) on all three tested accounts.
  { tone: "Mai_Auto", note: "mai-flash / mai-auto — included scenario: expect DeepLeo (2026-03 on rolled-out accounts)", ...INCLUDED },
  { tone: "Mai_Auto", note: "PAID scenario: GPT fallback on non-rolled-out premium account, InvalidCopilotLicense on non-premium", ...PAID },
  { tone: "Mai_Pro", note: "unmapped: accepted by validator; served GPT-5 (included) on 2026-12-15 (§76)", ...INCLUDED },
  { tone: "Mai_Pro", note: "unmapped: accepted by validator; served GPT-5.6 (paid) on 2026-12-15 (§76)", ...PAID },
  { tone: "Mai_Flash", note: "unmapped: accepted by validator; served GPT-5 (included) on 2026-12-15 (§76)", ...INCLUDED },

  // Claude_Fable: present in the real web client's tone list (§12.6 decompile)
  // alongside Claude_Sonnet. It self-identified as GPT-5 for months (§10), so it
  // stayed out of MODEL_TONES; it serves Fable 5.1 now and is mapped as
  // claude-fable (§45 F122). Self-ID no longer names the model on any route, so
  // check the family by training cutoff instead: Fable says June 2026, GPT-5.5
  // June 2024. Both scenarios serve it.
  { tone: "Claude_Fable", note: "claude-fable — included scenario: expect DeepLeo (uses credits)", ...INCLUDED },
  { tone: "Claude_Fable", note: "PAID scenario: serves too", ...PAID },

  // Tones the web picker's JSON or the web client's tone enum name, or that the
  // picker's "GPT-5.6 Sol" labels suggest (H-SOL56), and that the proxy doesn't
  // map. A `pong` reply doesn't say which model answered, so a LIVE cell here is
  // a lead, not a model; check the first-party picker data too (§27 H27a).
  { tone: "Gpt_6_Astra", note: "unmapped: the bare name; gpt-6-astra is `Gpt_6_Astra_Reasoning`", ...INCLUDED },
  { tone: "Grok_Auto", note: "unmapped: in the web client's tone enum", ...INCLUDED },
  { tone: "Grok_Reasoning", note: "unmapped: in the web client's tone enum", ...INCLUDED },
  { tone: "Muse_Spark", note: "unmapped: in the web client's tone enum", ...INCLUDED },
  { tone: "Gpt_5_2_Auto", note: "unmapped: in the web client's tone enum", ...INCLUDED },
  { tone: "Chat", note: "the web client's \"Quick response\" item (§63 F179); `Gpt_Chat` is REJECTED (§19 F34); serves 2025-12 on both premium and non-premium (§72)", ...INCLUDED },
  { tone: "Reasoning", note: "the web client's \"Think deeper\" item (§63 F179); `Gpt_Reasoning` is REJECTED (§19 F34); serves 2025-12 on both premium and non-premium (§72)", ...INCLUDED },
  // Guessed names for the picker's "GPT-5.6 Sol" items, which the web client's
  // selector data maps to Gpt_5_6_Chat / Gpt_5_6_Reasoning (H-SOL56, confirmed
  // 2026-11-23, §63 F179). A guess that comes back LIVE would be news.
  { tone: "Gpt_56_Sol_Chat", note: "guess for GPT-5.6 Sol Quick response: expect REJECTED", ...INCLUDED },
  { tone: "Gpt_56_Sol_Reasoning", note: "guess for GPT-5.6 Sol Think deeper: expect REJECTED", ...INCLUDED },
  { tone: "Gpt_5_6_Sol_Chat", note: "guess for GPT-5.6 Sol Quick response: expect REJECTED", ...INCLUDED },
  { tone: "Gpt_5_6_Sol_Reasoning", note: "guess for GPT-5.6 Sol Think deeper: expect REJECTED", ...INCLUDED },
  { tone: "Gpt_56_Sol", note: "guess: expect REJECTED", ...INCLUDED },
  { tone: "Gpt_5_6_Sol", note: "guess: expect REJECTED", ...INCLUDED },
  { tone: "Gpt_56_Sol_Quick", note: "guess: expect REJECTED", ...INCLUDED },

  { tone: "Definitely_Not_A_Real_Tone_XYZ", note: "CONTROL: invalid" },
];

// The cells above pin Chathub's scenarios, under which one tone reaches
// different models, or none. Over StreamHub the proxy sends every model under
// one pair (getStreamHubScenario: `officeweb` + `Premium`, hypotheses §40 F108;
// M365_SCENARIO / M365_LICENSE_TYPE change it, as for the proxy), so there each
// tone is one cell, under that pair, with the notes of its cells.
const args = process.argv.slice(2);
const only = args.find((arg) => arg.startsWith("--only="))?.slice(7);
if (args.length && (!only || !args.includes("--included") || args.some((arg) => !arg.startsWith("--only=") && arg !== "--included" && arg !== "--dry-run") || args.filter((arg) => arg.startsWith("--only=")).length !== 1)) {
  throw new Error("Use --only=TONE --included [--dry-run]");
}
const TRANSPORT = getTransport();
if (only && TRANSPORT === "streamhub") throw new Error("Selected included cell requires Chathub; unset M365_TRANSPORT");
let CELLS = TRANSPORT === "streamhub" ? oneCellPerTone(TONES, getStreamHubScenario()) : TONES;
if (only) {
  CELLS = CELLS.filter((cell) => cell.tone === only && (cell.scenario ?? INCLUDED.scenario) === INCLUDED.scenario)
    .map((cell) => ({ ...cell, ...INCLUDED }));
  if (CELLS.length !== 1) throw new Error("Expected exactly one included cell");
}
if (args.includes("--dry-run")) {
  console.log(JSON.stringify(CELLS, null, 2));
  process.exit(0);
}

function oneCellPerTone(cells, route) {
  const byTone = new Map();
  for (const { tone, note } of cells) {
    const prev = byTone.get(tone);
    byTone.set(tone, { tone, note: prev ? `${prev.note} / ${note}` : note, ...route });
  }
  return [...byTone.values()];
}

const TS = new Date().toISOString().replace(/[:.]/g, "-");
const OUT = join(process.cwd(), "scripts", "tone-out", TS);
mkdirSync(OUT, { recursive: true });

const token = await getToken();
const claims = decodeJwt(token);

/** Live / rejected / registered-but-dead — never infer from "no error" alone. */
function verdict(r) {
  if (r.error) return "REJECTED";
  // The account isn't licensed for the cell's scenario (`InvalidCopilotLicense`:
  // a paid or `officeweb` cell on a non-premium account) or for the tone's model
  // (`ClaudeUnavailableForLicense`, `PremiumModelUnavailableForLicense`, on either
  // transport): about the account, not the tone. Before the BotConnection check,
  // which Chathub's scenario refusal would match (hypotheses §49 F145, F146).
  // agent-tone-probe's rule, tested in probe-chat.test.mjs.
  if (isLicenceRefusal(r.result)) return "UNLICENSED";
  const text = (r.fullText || "").trim();
  if (!text) return "EMPTY";
  if (parsePriorityAccessExhaustion(text)) return "QUOTA_EXHAUSTED";
  if (r.contentOrigin === "BotConnection") return "REGISTERED_BUT_DEAD";
  if (r.contentOrigin === "DeepLeo") return "LIVE";
  return `UNKNOWN(origin=${r.contentOrigin})`;
}

const results = [];
for (const cell of CELLS) {
  const scenario = cell.scenario ?? INCLUDED.scenario;
  const licenseType = cell.licenseType ?? INCLUDED.licenseType;
  const r = await oneTurn({
    token, claims, agentId: null, transport: TRANSPORT, tone: cell.tone, scenario, licenseType, timeoutMs: 60000,
    text: `Reply with exactly the single word: pong`,
  });
  const row = {
    tone: cell.tone,
    scenario,
    licenseType,
    transport: r.transport,
    note: cell.note,
    verdict: verdict(r),
    gotContent: (r.fullText || "").trim().length > 0,
    reply: (r.fullText || "").slice(0, 80),
    contentOrigin: r.contentOrigin,
    disengaged: r.disengaged,
    error: r.error,
    // The turn's outcome (Chathub's final `result`, StreamHub's `request_end`) and,
    // over StreamHub, any `billing_info` items (hypotheses §45 F122 saw them on the
    // credit-billed models, §49 F143 on none).
    result: r.result,
    billing: r.billing,
    elapsedMs: r.elapsedMs,
  };
  results.push(row);
  console.log(`[tone] ${cell.tone.padEnd(32)} ${scenario.padEnd(25)} ${row.verdict.padEnd(20)} transport=${r.transport} origin=${String(r.contentOrigin)}${r.result && r.result.value !== "Success" ? ` result=${r.result.value}${r.result.errorCode ? `/${r.result.errorCode}` : ""}` : ""}${r.billing.length ? ` billing=${r.billing.map((b) => b.status).join(",")}` : ""} ${r.elapsedMs}ms ${r.error ? "ERR=" + r.error : ""} reply=${JSON.stringify(row.reply)}`);
  await new Promise((res) => setTimeout(res, 1500)); // gentle spacing
}

writeFileSync(join(OUT, "results.json"), JSON.stringify(results, null, 2));
console.log(`\n[tone] === VERDICT (transport=${[...new Set(results.map((r) => r.transport))].join("+")}) ===`);
const control = results.find((r) => r.tone.includes("Definitely_Not"));
console.log(`[tone] control (invalid tone): content=${control?.gotContent} error=${control?.error} → ${control?.gotContent ? "server SILENTLY FALLS BACK (can't distinguish fallback from real)" : "server REJECTS unknown tones (so content = a real tone)"}`);
for (const r of results) {
  if (r.tone.includes("Definitely_Not")) continue;
  console.log(`  ${r.tone} @ ${r.scenario}: ${r.verdict} (origin=${r.contentOrigin})`);
}
// Scenario-sensitive tones are the interesting ones: same tone, two outcomes.
for (const tone of new Set(results.map((r) => r.tone))) {
  const cells = results.filter((r) => r.tone === tone);
  if (cells.length > 1 && new Set(cells.map((c) => c.verdict)).size > 1) {
    console.log(`[tone] SCENARIO-SENSITIVE: ${tone} → ${cells.map((c) => `${c.scenario}=${c.verdict}`).join(", ")}`);
  }
}
const unlicensed = results.filter((r) => r.verdict === "UNLICENSED");
const scenarioRefused = [...new Set(unlicensed.filter((r) => r.result?.errorCode === "InvalidCopilotLicense").map((r) => r.scenario))];
const modelRefused = unlicensed.filter((r) => r.result?.errorCode !== "InvalidCopilotLicense");
if (scenarioRefused.length) {
  console.log(`[tone] UNLICENSED: this account can't use ${scenarioRefused.join(", ")} (InvalidCopilotLicense); those cells say nothing about the tone.` +
    `${TRANSPORT === "streamhub" ? " Over StreamHub, M365_SCENARIO=OfficeWebIncludedCopilot sends the included scenario." : ""}`);
}
if (modelRefused.length) {
  console.log(`[tone] UNLICENSED: this account's licence doesn't cover ${modelRefused.map((r) => `${r.tone} (${r.result.errorCode})`).join(", ")}.`);
}
console.log(`[tone] NOTE: a non-empty reply is not proof — only contentOrigin "DeepLeo" is (§12.15).`);
console.log(`[tone] out: ${OUT}`);
