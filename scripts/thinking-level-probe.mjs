#!/usr/bin/env node
// RE probe: does the chat request's `thinkingLevel` set a model's reasoning effort?
//
// The web client's model selector gives some items `thinkingLevels` (RefreshNavPane, see
// chathub-tones.mjs): GPT-6.3 Astra and Fable low … max, Grok low … high. Its request builder
// sends the picked level as `thinkingLevel` beside `tone`, on StreamHub and Chathub alike.
// Each level here is one turn in a new conversation with the same reasoning prompt (by
// default §73 F211's counting problem, answer 1,172,272), and the probe prints the outcome, the
// time to the first text, the whole turn's time, and any `billing_info` / `cost_info` items and
// metering. More effort should take longer; an unknown level shows whether the server validates
// the field. A problem from a public contest shows nothing: the model knows its answer (F211).
//
// Usage (inside `nix develop`; `node scripts/thinking-level-probe.mjs …` works too):
//   scripts/thinking-level-probe.mjs [--tone Gpt_63_Astra_Reasoning] [--levels none,low,max]
//     [--transport chathub|streamhub] [--scenario S --license-type L] [--gap 60] [--timeout 900]
//     [--prompt "…"] [--save]
//   `none` sends no `thinkingLevel`. The scenario defaults to _probe-chat.mjs's for the transport.
//   --save writes the results to scripts/thinking-level-out/.
//
// Cost: one turn, in a new conversation, per level. The models with thinking levels use
// Copilot credits, more at a higher level ("Higher effort is more thorough, but is slower and
// uses more credits", the selector's note).

import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { decodeJwt, getToken } from "../packages/core/dist/index.mjs";
import { oneTurn } from "./_probe-chat.mjs";

const args = process.argv.slice(2);
const val = (k, d) => {
  const i = args.indexOf(k);
  return i >= 0 && args[i + 1] !== undefined ? args[i + 1] : d;
};
const TONE = val("--tone", "Gpt_63_Astra_Reasoning");
const LEVELS = val("--levels", "none,low,max").split(",").map((s) => s.trim()).filter(Boolean);
const TRANSPORT = val("--transport", undefined);
const SCENARIO = val("--scenario", undefined);
const LICENSE_TYPE = val("--license-type", undefined);
const GAP_S = Number(val("--gap", "60"));
const TIMEOUT_S = Number(val("--timeout", "900"));
const PROMPT = val(
  "--prompt",
  "How many strings d1 d2 ... d8 of eight decimal digits (leading zeros allowed) satisfy d1+d2+d3+d4 = " +
    "d5+d6+d7+d8+3, d_i != d_(i+1) for every i from 1 to 7, and d_i != d_(i+2) for every i from 1 to 6? " +
    "Don't use code or tools; work it out yourself. Reply with only the final number.",
);
const SAVE = args.includes("--save");

const token = await getToken();
const claims = decodeJwt(token);

/** Whether a frame carries the bot's text (a StreamHub delta or message, or a Chathub one). */
function hasBotText(f) {
  const parts = [f?.item?.argument, ...(Array.isArray(f?.arguments) ? f.arguments : [])].filter(Boolean);
  return parts.some(
    (a) =>
      (typeof a.w === "string" && a.w.length > 0) ||
      (typeof a.writeAtCursor === "string" && a.writeAtCursor.length > 0) ||
      (Array.isArray(a.messages) && a.messages.some((m) => m?.author === "bot" && !m.messageType && m.text)),
  );
}

const rows = [];
for (const [i, level] of LEVELS.entries()) {
  if (i > 0) await new Promise((r) => setTimeout(r, GAP_S * 1000));
  const t0 = Date.now();
  let firstText = null;
  const progress = new Set();
  const r = await oneTurn({
    token,
    claims,
    text: PROMPT,
    tone: TONE,
    thinkingLevel: level === "none" ? undefined : level,
    plugins: [],
    timeoutMs: TIMEOUT_S * 1000,
    ...(TRANSPORT ? { transport: TRANSPORT } : {}),
    ...(SCENARIO ? { scenario: SCENARIO } : {}),
    ...(LICENSE_TYPE ? { licenseType: LICENSE_TYPE } : {}),
    onFrame: (f) => {
      if (firstText === null && hasBotText(f)) firstText = Date.now() - t0;
      for (const a of [f?.item?.argument, ...(Array.isArray(f?.arguments) ? f.arguments : [])]) {
        for (const m of a?.messages ?? []) if (m?.messageType === "Progress" && m.text) progress.add(String(m.text).slice(0, 120));
      }
    },
  });
  const row = {
    at: new Date(t0).toISOString(),
    tone: TONE,
    thinkingLevel: level,
    transport: r.transport,
    scenario: SCENARIO ?? null,
    result: r.result,
    error: r.error,
    firstTextMs: firstText,
    elapsedMs: r.elapsedMs,
    answer: r.fullText.trim().slice(0, 200),
    messageTypes: r.messageTypes,
    progress: [...progress],
    itemTypes: r.itemTypes,
    billing: r.billing,
    costs: r.costs,
    metering: r.throttle?.metering ?? null,
    turnCount: r.turnCount,
  };
  rows.push(row);
  console.log(
    `[${level}] ${r.transport} ${r.result?.value ?? "-"}${r.result?.errorCode ? `/${r.result.errorCode}` : ""}` +
      ` first-text ${firstText ?? "-"} ms, turn ${r.elapsedMs} ms, answer ${JSON.stringify(row.answer.slice(0, 80))}` +
      `${r.messageTypes.length ? `, message types ${r.messageTypes.join("/")}` : ""}` +
      `${r.error ? `, error ${r.error}` : ""}`,
  );
  if (row.progress.length) console.log(`  progress: ${JSON.stringify(row.progress)}`);
  if (r.billing.length) console.log(`  billing_info: ${JSON.stringify(r.billing)}`);
  if (r.costs.length) console.log(`  cost_info: ${JSON.stringify(r.costs)}`);
}

if (SAVE) {
  const dir = join(process.cwd(), "scripts", "thinking-level-out");
  mkdirSync(dir, { recursive: true });
  const file = join(dir, `${new Date().toISOString().replace(/[:.]/g, "-")}-${TONE}.json`);
  writeFileSync(file, JSON.stringify({ prompt: PROMPT, rows }, null, 2));
  console.log(`saved ${file}`);
}
