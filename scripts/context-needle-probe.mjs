#!/usr/bin/env node
// RE probe: how much of one turn a Chat model reads (docs/hypotheses.md §47's needle turns).
//
// Each size is one turn in a new conversation: log-line filler with three codes, at 1%, 50%
// and 99% of it, then a question for the three codes. A turn that names all three read the
// whole message; a refusal or a miss marks the window. §47 F128 found about 780k characters
// answered and 900k refused on the GPT-6.x tones (~272k o200k tokens), 2M answered on Claude.
//
// Usage (inside `nix develop`; `node scripts/context-needle-probe.mjs …` works too):
//   scripts/context-needle-probe.mjs [--tone Gpt_63_Astra_Reasoning] [--sizes 780000,900000]
//     [--thinking-level max] [--transport chathub|streamhub] [--scenario S --license-type L]
//     [--gap 90] [--timeout 600] [--save]
//   The scenario defaults to _probe-chat.mjs's for the transport (Chathub's included one), so
//   `--scenario OfficeWebPaidCopilot --license-type Premium` reaches the paid scenario's model.
//   --save writes each prompt and the results to scripts/context-needle-out/ (count the prompt's
//   tokens there, e.g. with tiktoken's o200k_base).
//
// Cost: one turn, in a new conversation, per size; on a credit-billed model, a long one.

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
const SIZES = val("--sizes", "780000,900000").split(",").map(Number).filter((n) => n > 0);
const LEVEL = val("--thinking-level", undefined);
const TRANSPORT = val("--transport", undefined);
const SCENARIO = val("--scenario", undefined);
const LICENSE_TYPE = val("--license-type", undefined);
const GAP_S = Number(val("--gap", "90"));
const TIMEOUT_S = Number(val("--timeout", "600"));
const SAVE = args.includes("--save");

/** A deterministic pseudo-random sequence, so a size's filler is the same on every run. */
function rng(seed) {
  let s = seed >>> 0;
  return () => ((s = (Math.imul(s, 1664525) + 1013904223) >>> 0) / 2 ** 32);
}

const SERVICES = ["ingest", "billing", "auth", "search", "export", "scheduler", "gateway", "indexer"];
const EVENTS = ["processed batch", "flushed cache", "renewed lease", "merged segment", "sent heartbeat", "rotated log"];

function filler(chars, seed) {
  const r = rng(seed);
  const lines = [];
  let n = 0;
  const t0 = Date.UTC(2026, 10, 18, 12);
  while (n < chars) {
    const ts = new Date(t0 + Math.floor(r() * 86_400_000)).toISOString();
    const line =
      `${ts} INFO ${SERVICES[Math.floor(r() * SERVICES.length)]}-${Math.floor(r() * 64)} ` +
      `${EVENTS[Math.floor(r() * EVENTS.length)]} ${Math.floor(r() * 100000)} in ${Math.floor(r() * 900)} ms ` +
      `(queue depth ${Math.floor(r() * 200)})`;
    lines.push(line);
    n += line.length + 1;
  }
  return lines;
}

function code(r) {
  const abc = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  return Array.from({ length: 8 }, () => abc[Math.floor(r() * abc.length)]).join("");
}

const token = await getToken();
const claims = decodeJwt(token);
const stamp = new Date().toISOString().replace(/[:.]/g, "-");
const dir = join(process.cwd(), "scripts", "context-needle-out");
if (SAVE) mkdirSync(dir, { recursive: true });
const rows = [];
for (const [i, size] of SIZES.entries()) {
  if (i > 0) await new Promise((r) => setTimeout(r, GAP_S * 1000));
  const r = rng(size);
  const codes = [code(r), code(r), code(r)];
  const lines = filler(size, size + 1);
  for (const [k, frac] of [[0, 0.01], [1, 0.5], [2, 0.99]]) {
    lines.splice(Math.floor(lines.length * frac), 0, `CODE ${codes[k]}`);
  }
  const text =
    "Below is a server log. Three of its lines begin with the word CODE.\n\n" +
    lines.join("\n") +
    "\n\nThat was the whole log. Reply with the three codes from its CODE lines, in the order they appear, " +
    "separated by spaces, and nothing else.";
  const t0 = Date.now();
  const res = await oneTurn({
    token,
    claims,
    text,
    tone: TONE,
    thinkingLevel: LEVEL,
    plugins: [],
    timeoutMs: TIMEOUT_S * 1000,
    ...(TRANSPORT ? { transport: TRANSPORT } : {}),
    ...(SCENARIO ? { scenario: SCENARIO } : {}),
    ...(LICENSE_TYPE ? { licenseType: LICENSE_TYPE } : {}),
  });
  const answer = res.fullText.trim();
  const found = codes.filter((c) => answer.includes(c)).length;
  const row = {
    at: new Date(t0).toISOString(),
    tone: TONE,
    thinkingLevel: LEVEL ?? null,
    transport: res.transport,
    scenario: SCENARIO ?? null,
    chars: text.length,
    utf8Bytes: Buffer.byteLength(text),
    codes,
    found,
    result: res.result,
    error: res.error,
    elapsedMs: res.elapsedMs,
    answer: answer.slice(0, 300),
    messageTypes: res.messageTypes,
    turnCount: res.turnCount,
  };
  rows.push(row);
  console.log(
    `[${text.length} chars] ${res.transport} ${res.result?.value ?? "-"}${res.result?.errorCode ? `/${res.result.errorCode}` : ""}` +
      ` codes ${found}/3, ${res.elapsedMs} ms, answer ${JSON.stringify(answer.slice(0, 100))}${res.error ? `, error ${res.error}` : ""}`,
  );
  if (SAVE) writeFileSync(join(dir, `${stamp}-${TONE}-${size}.txt`), text);
}
if (SAVE) {
  const file = join(dir, `${stamp}-${TONE}.json`);
  writeFileSync(file, JSON.stringify({ rows }, null, 2));
  console.log(`saved ${file}`);
}
