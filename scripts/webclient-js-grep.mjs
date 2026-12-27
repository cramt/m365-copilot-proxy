#!/usr/bin/env node
// RE probe: which of the web client's JavaScript chunks mention a name, and in what code.
//
// The web client builds its requests in code the browser loads from
// res.public.onecdn.static.microsoft; reading that code says what a request can carry without
// sending one (docs/hypotheses.md §73 F210 found `thinkingLevel` beside `tone` this way). This
// loads https://m365.cloud.microsoft/chat/ in Chromium, keeps every script response whose text
// matches the pattern, and writes each chunk and the code around each match. It types nothing.
//
// Usage:
//   node scripts/webclient-js-grep.mjs [--pattern thinkingLevel] [--wait 30] [--profile <dir>] [--headed]
//   CHROMIUM_PATH picks the browser. The page needs a signed-in session: on a Windows host whose
//   Chrome has SSO from the Windows account (Intune's CloudAPAuthEnabled), any profile signs in
//   silently; elsewhere point --profile at a profile that is signed in. Output goes to
//   scripts/webclient-js-out/<time>/ (gitignored).
//
// Cost: no chat turn.

import { mkdirSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";

const args = process.argv.slice(2);
const val = (k, d) => {
  const i = args.indexOf(k);
  return i >= 0 && args[i + 1] !== undefined ? args[i + 1] : d;
};
const PATTERN = new RegExp(val("--pattern", "thinkingLevel"), "g");
const WAIT_MS = Number(val("--wait", "30")) * 1000;
const PROFILE = val("--profile", join(tmpdir(), "m365-webclient-js-grep-profile"));

const ROOT = pathToFileURL(process.cwd()).href;
const pw = await import(`${ROOT}/node_modules/.pnpm/playwright@1.58.2/node_modules/playwright/index.js`);
const chromium = pw.chromium ?? pw.default?.chromium;
const OUT = join(process.cwd(), "scripts", "webclient-js-out", new Date().toISOString().replace(/[:.]/g, "-"));
mkdirSync(OUT, { recursive: true });

const context = await chromium.launchPersistentContext(PROFILE, {
  headless: !args.includes("--headed"),
  executablePath: process.env.CHROMIUM_PATH,
  args: ["--no-sandbox", "--disable-dev-shm-usage", "--disable-blink-features=AutomationControlled"],
  ...(process.env.M365_LOGIN_UA ? { userAgent: process.env.M365_LOGIN_UA } : {}),
  viewport: { width: 1400, height: 900 },
});
await context.addInitScript(() => Object.defineProperty(navigator, "webdriver", { get: () => undefined }));
const page = context.pages()[0] ?? (await context.newPage());
let n = 0;
page.on("response", async (response) => {
  const url = response.url();
  if (!/javascript/.test(response.headers()["content-type"] ?? "") && !/\.m?js(\?|$)/.test(url)) return;
  let body;
  try {
    body = await response.text();
  } catch {
    return;
  }
  const matches = [...body.matchAll(PATTERN)];
  if (!matches.length) return;
  const name = `${String(++n).padStart(2, "0")}-${url.split("/").pop().split("?")[0].slice(0, 80)}`;
  writeFileSync(join(OUT, name), body);
  const around = matches.slice(0, 80).map((m) => body.slice(Math.max(0, m.index - 300), m.index + 300));
  writeFileSync(join(OUT, `${name}.matches.txt`), around.join("\n\n=====\n\n"));
  console.log(`${url} — ${matches.length} match(es)`);
});
await page.goto("https://m365.cloud.microsoft/chat/", { waitUntil: "domcontentloaded", timeout: 90_000 });
await page.waitForTimeout(WAIT_MS);
console.log(`page: ${page.url()}`);
console.log(`saved under ${OUT}`);
await context.close();
