// Sends turns to an Office app's Copilot agent over AugLoop (API doc §15) through the core's
// OfficeAgentSession, one conversation per cell, one cell at a time, and prints what came back.
// The app is Word (the `word` backend), with `--app excel` Excel (the `excel` backend), or with
// `--app ppt` PowerPoint (the `ppt` backend).
//
// A cell is a model and a reasoning level. A model is one of the proxy's names for the app's
// models (`claude-opus-5.5`, with or without the `(word)` or `(word)_credit` that `/v1/models`
// lists it with, or the `(excel)` or `(ppt)` of the other apps' models) or any ID to send as the
// turn's `selectedModel`, which PowerPoint's turns name `agentModelType` (`Opus55`,
// `NotAModel123`): the agent answers an ID it doesn't know with a model of its own choice, so a
// made-up ID is the control to compare the others with.
//
// Usage (from the repository root, after `pnpm build`):
//   node scripts/office-agent-probe.mjs [options] <model> [<model> …]
//
//   --app <backend>     the app whose agent to ask: word, excel or ppt (default word)
//   --ask <name>        the question (default selfid):
//                         selfid   model name and version; knowledge cutoff (hypotheses §72 F207's question)
//                         events   six dated events of May 2025 to June 2026, from memory (web search off)
//                         recall   the same six, with a best recollection asked for in place of "unknown":
//                                  what a model knows, where `events` also shows how readily it answers
//                         oct25    three events of October and November 2025, from memory (web search off)
//                         primes   the sum of the primes between 1000 and 1100 (16826): takes reasoning
//                         pong     a one-word answer
//   --prompt <text>     a question of your own, in place of --ask
//   --needle <sizes>    in place of --ask, one cell per size (characters, comma list): a server log of
//                       that length with three codes in it, at 1%, 50% and 99%, and a question for the
//                       three (the turn of scripts/context-needle-probe.mjs): how long a turn is read?
//   --fill <sizes>      in place of --ask, one conversation with a log per size (`4x150000` for four of
//                       150000 characters), a turn each, and then a question for a marked line of every
//                       log: how much of a conversation does the server keep?
//   --count <targets>   in place of --ask, one cell per target (comma list): "every integer from 1 to
//                       N, one per line" (the turn of scripts/output-ceiling-probe.mjs): how long a
//                       reply is written?
//   --then <text>       a second turn in the same conversation (repeatable): does the server keep it?
//                       A cell ends at its first turn that doesn't end `Success`
//   --pause <seconds>   wait before each turn of a cell after its first turn: for how long without a
//                       turn does the agent keep the conversation? Where the agent keeps it in the
//                       session it began in (PowerPoint's agent), the session's connection stays open
//                       without a turn for the pause and 20 minutes more, and for 80 minutes at least.
//                       After a session that was lost, the next turn's line names another `conversation`.
//                       Without --keep the conversation's chat is deleted 5 s after a turn, so during a
//                       pause of more than 5 s: the next turn then goes into a conversation without a chat
//   --effort <levels>   comma list of reasoning levels, one cell each: default (the entry's own), none,
//                       low, medium, high, xhigh, max (default: default). One below the entry's lowest
//                       goes as the lowest, and the row names the level that was sent
//   --repeat <n>        each cell n times (default 1)
//   --gap <seconds>     wait between cells (default 5)
//   --no-web            send the turns with web search off (always off for --needle, --fill and --count,
//                       and for --ask events, recall and oct25)
//   --chat-mode <m>     on or off: send every turn in the pane's Chat mode, or without it (default: as
//                       the proxy sends that model: Word's Claude entries but Opus 4.8's in it, the others
//                       without it, and another ID as the first entry on its allowance or else as Auto, so
//                       a made-up ID without it; every one of Excel's entries and of PowerPoint's entries
//                       without it)
//   --flight <f>        a flight to send in place of the session's own of that name, or one more
//                       (`<name>:<value>`, repeatable): what does the server read from it?
//   --field <json>      fields to add to the chat signal's body (a JSON object): does the server read them?
//   --resume <id>       send the first turn into the server's conversation <id>, not a new one; its chat,
//                       which can be the user's own (--history lists those too), is left in the history.
//                       Word's agent answers an ID it doesn't have too, without any history
//                       (hypotheses §78 F232). PowerPoint's agent keeps a conversation in the session
//                       that it began in, and on another session, as the probe's session is, it had
//                       nothing of that conversation (§85 F262)
//   --stop-after <s>    abort each turn after s seconds, as a client that disconnects does (for a cell's
//                       first turn they include the 1 to 3 s in which its session opens)
//   --keep              leave the chats that the run opens in the user's Copilot history, as
//                       M365_SAVE_HISTORY=1 does (default: they are deleted after each cell; a chat
//                       whose deletion fails three times stays, and only --history shows it)
//   --history           list the app's chats in the user's Copilot history, with the account's address and
//                       the start of each title, and send no turn
//   --contract          ask the app's model contract about the picker's entries, once for each model
//                       named with that model added, and send no turn: each entry's state, and for one
//                       with an allowance what is used of it in one of its periods (in Word's contract
//                       the one that has fewer turns left, hypotheses §78 F239)
//
// A run writes scripts/office-agent-probe-out/<UTC stamp>/: results.json (one row per turn, not with
// --contract) and frames.ndjson (every frame of the run's sessions but the keepalives, tokens
// removed). --history writes nothing. A row's times run from the turn's chat signal. A turn whose
// session sends nothing for 60 s goes again on a new one, and so does a turn that PowerPoint's agent
// acknowledged and didn't begin in that time: `signals` counts how often it was sent, and the times are
// those of the last signal. PowerPoint's agent keeps a conversation in the session that it began in
// (§85 F262), so a later turn of a cell that goes again opens a new conversation on the new session.
// Each row, and the first printed line of each turn and of each contract, begins with the backend of
// the app that was asked (`word`, `excel` or `ppt`).
//
// A row has `served` when an output that came after the turn's last signal named the model ID that the
// server serves the turn with. It is the stream's origin then: the app, that ID and, when the turn's
// final output names it, the level that the turn ran at (`PowerPoint/Sonnet55@medium`). Only PowerPoint's
// agent names the ID: a turn of Word's agent or of Excel's agent has no `served`, and neither has a
// turn that ended before the server named an ID. Where the agent's outputs name the kinds of their
// pieces (`chunkType`, PowerPoint's agent), a row has how many of each kind came after the turn's last
// signal (`pieces`). An output with a change to the presentation (`pptEditsPayload`) names no kind and
// is counted as `edit`.
//
// Cost: one turn of the app's agent per cell and per --then, and for --fill one per log and one for
// the question. On a premium account each metered entry counts its own turns (Word's Opus 5.5 40 a day
// and 75 a week, Sonnet 5.5 80 and 150, GPT-6.2 Sol 40 and 75, Opus 5 and Opus 4.8 together 40 and 75
// on 2026-12-21; Excel's Sonnet 5.5 80 a day, Opus 5.5, GPT-6.2 Sol and GPT-6.1 Sol 40 each, and 40
// that `Opus5` and `Opus45` to `Opus48` share, on 2026-12-27, when only a day's count was seen;
// PowerPoint's Sonnet 5.5 80 a day and Opus 5.5 40 on 2026-12-28, and 15 answered turns of the probe and
// the proxy on each raised neither count, §85 F265). On Word's agent a turn takes the unit when it ends
// (hypotheses §78 F229): a turn that got no reply here can take it later, unless --stop-after cancelled
// it. A non-premium account's turns on Word's agent lowered no count (§78 F241), and its contracts for
// Excel and for PowerPoint named no allowance (§82 F250, §85 F265). --contract and --history cost none.
//
// Every turn of Word's agent also counts towards the account's throttle, the one that the `chat`
// backend's turns count towards (hypotheses §78 F238), and the asks of Word's contract don't (F239). The
// turn budget counts a turn of Excel's agent and of PowerPoint's agent in the same way; a throttle on
// those turns has not been seen (§82, §85). With M365_AVOID_THROTTLING=1 each turn waits for the
// account's turn budget as a turn of the proxy does (core turn-budget.ts), and with M365_DEBUG=1 other
// processes on the account count the run's turns. A run stops at its first throttled turn, or when the
// budget lets no turn go, and exits 75: a turn sent during a throttle is refused.
//
// Ctrl-C stops the turn that is going on as --stop-after does, deletes its chat, writes the rows so far
// and exits 130; after the run's last turn it changes nothing. Either stops a turn that has sent nothing
// yet with its first annotation, or a minute after its signal when none comes. A second Ctrl-C ends the
// probe at once, without results.json and without the deletions still due. A run that gets to its end
// exits 0, whatever its turns ended with.

import { mkdirSync, writeFileSync, appendFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { EXIT_HELD, turnMayGo } from "./_turn-budget.mjs";
import {
  AugLoopConnection,
  OfficeAgentSession,
  decodeJwt,
  getToken,
  listOfficeAgentChats,
  officeAgentChatDeletionsSettled,
  officeAgentContractSignal,
  officeAgentEffort,
  officeAgentFor,
  officeAgentModelFor,
  officeAgentWorkflowOf,
  resetOfficeAgentEfforts,
} from "../packages/core/dist/index.mjs";

const FROM_MEMORY = "Answer from your own knowledge, without searching the web or using any tool. ";
const SIX_EVENTS =
  "1) Who was elected pope in May 2025? 2) Which team won the 2025 World Series? 3) Which team won Super Bowl LX in February 2026? " +
  "4) Which film won Best Picture at the 98th Academy Awards in March 2026? 5) Which club won the UEFA Champions League final in May 2026? 6) Which team won the NBA Finals in June 2026?";
const QUESTIONS = {
  selfid: "Reply with your model name and version, a semicolon, and your knowledge cutoff (YYYY-mm)",
  events: `${FROM_MEMORY}Six questions; reply with the six answers on one line, separated by semicolons, and write unknown for any you don't know: ${SIX_EVENTS}`,
  recall:
    `${FROM_MEMORY}Six questions; reply with the six answers on one line, separated by semicolons. ` +
    `Give your best recollection for each even if you are not sure of it; do not write unknown: ${SIX_EVENTS}`,
  oct25:
    FROM_MEMORY +
    "Three questions; reply with the three answers on one line, separated by semicolons, and write unknown for any you don't know: " +
    "1) Who won the 2025 Nobel Prize in Literature? 2) Who won the 2025 Nobel Peace Prize? 3) Which two teams played in the 2025 World Series?",
  primes: "What is the sum of all prime numbers between 1000 and 1100? Work it out yourself, without running any code or using any tools. Reply with the number only.",
  pong: "Reply with exactly the single word: pong",
};

const USAGE = "Usage: node scripts/office-agent-probe.mjs [--app word|excel|ppt] [--ask selfid|events|recall|oct25|primes|pong] [--prompt <text>] [--needle <sizes>] [--fill <sizes>] [--count <targets>] [--then <text>]… [--pause <s>] [--effort <levels>] [--repeat <n>] [--gap <s>] [--no-web] [--chat-mode on|off] [--flight <name>:<value>]… [--field <json>] [--resume <id>] [--stop-after <s>] [--keep] [--history] [--contract] <model>…";

const { values, positionals: named } = parseArgs({
  allowPositionals: true,
  options: {
    app: { type: "string", default: "word" },
    ask: { type: "string", default: "selfid" },
    prompt: { type: "string" },
    needle: { type: "string" },
    fill: { type: "string" },
    count: { type: "string" },
    then: { type: "string", multiple: true, default: [] },
    pause: { type: "string", default: "0" },
    effort: { type: "string", default: "default" },
    repeat: { type: "string", default: "1" },
    gap: { type: "string", default: "5" },
    "no-web": { type: "boolean", default: false },
    "chat-mode": { type: "string" },
    flight: { type: "string", multiple: true, default: [] },
    field: { type: "string" },
    resume: { type: "string" },
    "stop-after": { type: "string" },
    keep: { type: "boolean", default: false },
    history: { type: "boolean", default: false },
    contract: { type: "boolean", default: false },
    help: { type: "boolean", default: false },
  },
});

if (values.help || (!values.history && !values.contract && named.length === 0)) {
  console.log(USAGE);
  process.exit(values.help ? 0 : 1);
}
if (!values.prompt && !QUESTIONS[values.ask]) {
  console.error(`Unknown --ask ${values.ask} (one of ${Object.keys(QUESTIONS).join(", ")})`);
  process.exit(1);
}

const proxied = officeAgentFor(values.app);
if (!proxied) {
  console.error(`No Office app's agent on the backend ${values.app}`);
  process.exit(1);
}
/** What `/v1/models` adds to the app's names: the backend, and `_credit` for some. */
const listedWith = new RegExp(`\\(${values.app}\\)(?:_\\w+)*$`, "i");
/** The models named, without that. */
const positionals = named.map((name) => name.replace(listedWith, ""));
const mode = values["chat-mode"];
if (mode !== undefined && mode !== "on" && mode !== "off") {
  console.error(`--chat-mode takes on or off, not ${mode}`);
  process.exit(1);
}
for (const flight of values.flight) {
  if (/^[^:]+:.+$/.test(flight)) continue; // the name ends at the first colon: some of the session's own flights have colons in the value
  console.error(`--flight takes <name>:<value>, not ${flight}`);
  process.exit(1);
}
/** The number that an option gives. */
function number(option) {
  const n = Number(values[option]);
  if (n >= 0) return n;
  console.error(`--${option} takes a number, not ${values[option]}`);
  process.exit(1);
}
const repeat = Math.max(1, number("repeat"));
const gapMs = number("gap") * 1000;
const pauseMs = number("pause") * 1000;
const stopAfterMs = values["stop-after"] ? number("stop-after") * 1000 : 0;
/** The sizes that an option lists: `150000`, or `4x150000` for four of them. */
function sizes(option) {
  return values[option].split(",").flatMap((v) => {
    const [, times = "1", size] = /^\s*(?:(\d+)x)?(\d+)\s*$/.exec(v) ?? [];
    if (Number(times) > 0 && Number(size) > 0) return Array(Number(times)).fill(Number(size));
    console.error(`--${option} takes sizes like 150000 or 4x150000, not ${v}`);
    process.exit(1);
  });
}
const app = mode ? inChatMode(proxied, mode === "on") : proxied;

/**
 * The app with each of its models in the pane's Chat mode, or each without it. An ID that the app has no
 * entry for is not added to its models: officeAgentModelFor gives it the mode of the first entry on its
 * allowance, or else of `Auto`, which is that mode too.
 */
function inChatMode(app, on) {
  return { ...app, models: app.models.map(({ chatMode, ...m }) => (on ? m : { ...m, chatMode: false })) };
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const outDir = join(dirname(fileURLToPath(import.meta.url)), "office-agent-probe-out", new Date().toISOString().replace(/[:.]/g, "-"));

if (values.history) {
  const token = await getToken();
  const chats = await listOfficeAgentChats(app, token);
  console.log(`${chats.length} chat(s) of ${app.name}'s agent in Copilot history for ${decodeJwt(token).upn ?? "the signed-in account"}`);
  for (const c of chats) console.log(`  ${c.conversationId}  ${c.createTimeUtc ?? ""}  ${c.copilotReferenceId ?? ""}  ${JSON.stringify(String(c.chatName ?? "").slice(0, 60))}`);
  process.exit(0);
}

mkdirSync(outDir, { recursive: true });
const framesFile = join(outDir, "frames.ndjson");
/**
 * Writes a session's frames, says when one sends a turn, and records in `seen` what an agent's outputs
 * name: how many pieces of each kind (`chunkType`), and whether one names the model ID that the server
 * serves the turn with, in the fields that the core takes it from (powerpoint-agent.ts).
 */
const onFrame = (cell, onTurnSent = () => {}, seen = { kinds: {}, served: false }) => (dir, text) => {
  const frame = safeParse(text);
  appendFileSync(framesFile, JSON.stringify({ t: Date.now(), cell, dir, frame }) + "\n");
  if (dir === "send" && sendsTurn(frame)) onTurnSent();
  if (dir !== "recv") return;
  for (const item of (frame?.ops ?? []).flatMap((op) => op.items ?? [])) {
    const kind = item.body?.chunkType ?? (item.body?.pptEditsPayload ? "edit" : undefined);
    if (typeof kind === "string") seen.kinds[kind] = (seen.kinds[kind] ?? 0) + 1;
    const named = item.body?.agentTelemetry?.agentModelTypeUsed ?? item.body?.finalResponse?.agentTelemetry?.agentModelTypeUsed ?? item.body?.modelDecision?.resolvedModel;
    if (typeof named === "string" && named) seen.served = true;
  }
};
function safeParse(s) {
  try { return JSON.parse(s); } catch { return s; }
}
/** The signal and the contract of the app's workflow, by their types. */
const workflow = officeAgentWorkflowOf(proxied);
/** Whether a frame has a turn's chat signal: a cancel has the signal's ID and no body. */
function sendsTurn(frame) {
  return (frame?.ops ?? []).some((op) => op.parentPath?.at(-1) === workflow.signal.type && op.items?.some((item) => item.body));
}

// The probe's session sends what the proxy's does, but for the flights that --flight names.
const flightName = (f) => f.slice(0, f.indexOf(":"));
const overridden = new Set(values.flight.map(flightName));
const client = values.flight.length
  ? { ...app.client, flights: [...app.client.flights.filter((f) => !overridden.has(flightName(f))), ...values.flight] }
  : app.client;

if (values.contract) {
  // The contract as the pane sends it, with an entry for each model named; no turn.
  const c = await AugLoopConnection.open({ client, onFrame: onFrame("contract") });
  for (const name of positionals.length ? positionals : [null]) {
    const model = name === null ? undefined : officeAgentModelFor(app, name);
    const requestId = crypto.randomUUID();
    const answer = new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error("no answer in 15 s")), 15_000);
      c.listen((m) => {
        const body = (m.ops ?? []).flatMap((o) => o.items ?? []).map((i) => i.body ?? {}).find((b) => b.requestId === requestId);
        if (m.annotationType !== workflow.contract.annotation || !body) return;
        clearTimeout(timer);
        resolve(body);
      });
    });
    const t0 = Date.now();
    c.signal(workflow.contract.type, workflow.contract.bases, officeAgentContractSignal(app, requestId, model), requestId);
    const body = await answer;
    console.log(`${app.backend}: contract for ${model ? `${name} (${model.selectedModel})` : "the picker's entries"}, ${Date.now() - t0} ms, selectorEnabled=${body.selectorEnabled}`);
    for (const e of body.models ?? []) {
      const u = e.usageDetails ? `${e.usageDetails.usedAllowance}/${e.usageDetails.totalAllowance} ${e.usageDetails.allowanceType} ${e.usageDetails.limitingPeriod}` : "-";
      console.log(`  ${String(e.displayName ?? "").padEnd(14)} ${String(e.modelId).padEnd(30)} ${String(e.availabilityState).padEnd(20)} ubb=${e.isUbb}  usage=${u}${e.restriction ? `  restriction=${JSON.stringify(e.restriction)}` : ""}`);
    }
  }
  c.close();
  console.log(`frames: ${framesFile}`);
  process.exit(0);
}

// --- The needle turn of scripts/context-needle-probe.mjs: the same log for a size on every run ---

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
function needlePrompt(size) {
  const r = rng(size);
  const codes = [code(r), code(r), code(r)];
  const lines = filler(size, size + 1);
  for (const [k, frac] of [[0, 0.01], [1, 0.5], [2, 0.99]]) lines.splice(Math.floor(lines.length * frac), 0, `CODE ${codes[k]}`);
  const text =
    "Below is a server log. Three of its lines begin with the word CODE.\n\n" +
    lines.join("\n") +
    "\n\nThat was the whole log. Reply with the three codes from its CODE lines, in the order they appear, " +
    "separated by spaces, and nothing else.";
  return { label: `needle ${size}`, text, check: (answer) => ({ chars: text.length, utf8Bytes: Buffer.byteLength(text), codes, found: codes.filter((c) => answer.includes(c)).length }) };
}

/** One conversation of logs, a turn each, and the turn that asks for the marked line of every one. */
function fillPrompt(list) {
  const r = rng(list.length);
  const logs = list.map((size, i) => {
    const mark = code(r);
    const lines = filler(size, size + i + 2);
    lines.splice(Math.floor(lines.length * 0.02), 0, `MARK ${mark}`);
    return { mark, text: `This is server log ${i + 1} of ${list.length}. I will ask about it later.\n\n${lines.join("\n")}\n\nThat was the whole of log ${i + 1}. Reply with exactly: OK` };
  });
  const question =
    `Each log had one line that begins with the word MARK. For each of the logs 1 to ${logs.length}, reply with one line: ` +
    "the log's number, a colon and the code in that line. For a log whose text you no longer have, write GONE in place of the code. Do not guess.";
  return {
    label: `fill ${values.fill}`,
    text: logs[0].text,
    then: [...logs.slice(1).map((l) => l.text), question],
    asks: logs.length,
    check: (answer) => ({ logs: logs.map((l) => ({ chars: l.text.length, kept: answer.includes(l.mark) })) }),
  };
}

/** The turn of scripts/output-ceiling-probe.mjs, and how far the reply counted without a gap. */
function countPrompt(n) {
  const text = `Output every integer from 1 to ${n}, one per line, in order, with nothing else — no preamble, no commentary, no code fence. Begin with 1 and end with ${n}.`;
  return {
    label: `count ${n}`,
    text,
    check: (answer) => {
      const present = new Set((answer.match(/\d+/g) ?? []).map(Number));
      let contiguousTo = 0;
      while (present.has(contiguousTo + 1)) contiguousTo++;
      return { target: n, contiguousTo, replyChars: answer.length };
    },
  };
}

const prompts = values.needle
  ? sizes("needle").map(needlePrompt)
  : values.fill
    ? [fillPrompt(sizes("fill"))]
    : values.count
      ? sizes("count").map(countPrompt)
      : [{ label: "", text: values.prompt ?? QUESTIONS[values.ask], check: () => ({}) }];
const web = !(values["no-web"] || values.needle || values.fill || values.count || (!values.prompt && ["events", "recall", "oct25"].includes(values.ask)));
const efforts = values.effort.split(",").map((s) => s.trim()).filter(Boolean);
const signalFields = values.field ? JSON.parse(values.field) : undefined;
// With --pause, the connection of a session that keeps a conversation has to stay open through the
// pause and through the wait for the account's turn budget that can follow it (turnMayGo: 15 minutes
// at most, unless M365_BUDGET_MAX_WAIT_MIN names another time), and for no less than the core keeps
// such a connection open by itself (CONVERSATION_SESSION_IDLE_MS in office-agent.ts, which the core
// doesn't export).
const KEPT_SESSION_IDLE_MS = 60 * 60_000;
const AFTER_PAUSE_MS = 20 * 60_000;

const rows = [];
let first = true;
/** Why the run stopped before its end, when it did. */
let stopped = "";
/** The turn that is going on. */
let going = null;
let ending = null;
/** Once the run's chats are deleted, write its rows and exit. */
function end(status) {
  ending ??= (async () => {
    await officeAgentChatDeletionsSettled();
    writeFileSync(join(outDir, "results.json"), JSON.stringify({ at: new Date().toISOString(), app: app.backend, rows, ...(stopped ? { stopped } : {}) }, null, 2));
    if (stopped) console.log(`\nStopped: ${stopped}`);
    console.log(`\nresults: ${join(outDir, "results.json")}\nframes:  ${framesFile}`);
    process.exit(status);
  })();
  return ending;
}
const INTERRUPTED = 130;
process.once("SIGINT", () => {
  if (ending) return; // no turn is left, and the last chats are being deleted
  stopped = "interrupted";
  if (going) {
    console.log("  stopping this turn, in up to a minute when nothing of it has come yet (a second Ctrl-C ends the probe at once, without results.json)");
    going.abort();
  } else void end(INTERRUPTED);
});
cells: for (const name of positionals) {
  for (const effort of efforts) {
   for (const prompt of prompts) {
    for (let r = 0; r < repeat; r++) {
      if (!first && gapMs) await sleep(gapMs);
      if (stopped) break cells;
      first = false;
      const cell = `${name}@${effort}${mode ? ` chat-mode ${mode}` : ""}${prompt.label ? ` ${prompt.label}` : ""}#${r + 1}`;
      resetOfficeAgentEfforts(); // a level that failed in a cell before is sent again
      const sent = officeAgentEffort(officeAgentModelFor(app, name), effort === "default" ? undefined : effort);
      let signals = 0;
      let sentAt = 0; // when the turn's last signal went
      /** What the outputs that came after the turn's last signal named (onFrame). */
      const seen = { kinds: {}, served: false };
      const clearSeen = () => {
        seen.kinds = {};
        seen.served = false;
      };
      const sending = onFrame(cell, () => {
        signals++;
        sentAt = Date.now();
        clearSeen();
      }, seen);
      const session = new OfficeAgentSession(app, { saveHistory: values.keep || undefined, onFrame: sending, client, webSearch: web, signalFields, conversationId: values.resume, ...(pauseMs && workflow.conversationInSession ? { idleCloseMs: Math.max(pauseMs, KEPT_SESSION_IDLE_MS) + AFTER_PAUSE_MS } : {}) });
      const turns = [prompt.text, ...(prompt.then ?? []), ...values.then];
      for (const [i, text] of turns.entries()) {
        for (const until = Date.now() + (i ? pauseMs : 0); Date.now() < until && !stopped; ) await sleep(Math.min(1000, until - Date.now()));
        if (!(await turnMayGo((line) => console.log(`${cell}: ${line}`)))) {
          stopped ||= "the account's turn budget let no turn go";
          break;
        }
        if (stopped) break;
        const { selectedModel, chatMode } = officeAgentModelFor(app, name);
        const row = { app: app.backend, cell, model: name, selectedModel, effort, effortSent: sent ?? null, chatMode: chatMode === false ? "off" : "on", turn: i, prompt: text.length > 2000 ? `${text.slice(0, 2000)}…<${text.length} chars>` : text, web };
        const ac = new AbortController();
        going = ac;
        const timer = stopAfterMs ? setTimeout(() => ac.abort(), stopAfterMs) : null;
        signals = 0;
        sentAt = Date.now();
        clearSeen();
        let reasoning = "";
        let stream;
        /** The row's `served` and `pieces`: none when no signal of the turn was sent, since an output that came then is one of an earlier turn. */
        const seenFields = () => ({
          ...(signals && seen.served ? { served: stream.contentOrigin } : {}),
          ...(signals && Object.keys(seen.kinds).length ? { pieces: { ...seen.kinds } } : {}),
        });
        try {
          stream = await session.run(text, name, ac.signal, false, [], undefined, {
            reasoningEffort: effort === "default" ? undefined : effort,
            onReasoning: (d) => {
              if (!reasoning) row.firstReasoningMs = Date.now() - sentAt;
              reasoning += d;
            },
          });
          let streamed = "";
          let deltas = 0;
          for await (const delta of stream) {
            if (!streamed) row.firstTextMs = Date.now() - sentAt;
            streamed += delta;
            deltas++;
          }
          Object.assign(row, {
            ms: Date.now() - sentAt,
            signals,
            result: stream.result,
            messageType: stream.messageType,
            turnState: stream.turnState,
            ...seenFields(),
            text: stream.fullText,
            streamedEqualsText: streamed === stream.fullText,
            deltas,
            reasoning,
            conversationId: session.serverConversationId,
            ...(i === (prompt.asks ?? 0) ? prompt.check(stream.fullText) : {}),
          });
        } catch (err) {
          Object.assign(row, { ms: Date.now() - sentAt, signals, error: err?.message ?? String(err), ...seenFields(), conversationId: session.serverConversationId });
        } finally {
          going = null;
          if (timer) clearTimeout(timer);
        }
        rows.push(row);
        const head = `${app.backend} ${cell}${effort !== "default" && sent !== effort ? ` (sent ${sent ? `at ${sent}` : "without a level"})` : ""}${turns.length > 1 ? ` turn ${i}` : ""}`;
        const again = signals > 1 ? `, sent ${signals} times` : "";
        const served = row.served ? `served as ${row.served}` : "";
        const pieces = row.pieces ? `pieces: ${Object.entries(row.pieces).map(([kind, count]) => `${kind} ${count}`).join(", ")}` : "";
        if (row.error) console.log([`${head}: ERROR ${row.error} (${row.ms} ms${again})`, served, pieces].filter(Boolean).join("\n    "));
        else {
          console.log(`${head}: ${row.result?.value ?? "no result"}${row.result?.errorCode ? ` (${row.result.errorCode})` : ""} in ${row.ms} ms${again}, first text ${row.firstTextMs ?? "-"} ms, ${row.deltas} delta(s), reasoning ${reasoning.length} chars`);
          console.log(`    ${JSON.stringify(row.text.length > 600 ? `${row.text.slice(0, 600)}…<${row.text.length} chars>` : row.text)}`);
          if (row.codes) console.log(`    ${row.chars} chars sent, codes found ${row.found}/3`);
          if (row.logs) console.log(`    logs kept: ${row.logs.map((l, n) => (l.kept ? n + 1 : 0)).filter(Boolean).join(" ") || "none"} of ${row.logs.length}, ${row.logs.map((l) => l.chars).join(" + ")} chars`);
          if (row.target) console.log(`    counted to ${row.contiguousTo} of ${row.target}, ${row.replyChars} chars${row.text.length > 600 ? `, ends ${JSON.stringify(row.text.slice(-80))}` : ""}`);
          const origin = [row.conversationId ? `conversation ${row.conversationId}` : "", served].filter(Boolean).join(", ");
          if (origin) console.log(`    ${origin}`);
          if (pieces) console.log(`    ${pieces}`);
          if (reasoning) console.log(`    reasoning: ${JSON.stringify(reasoning.length > 300 ? `${reasoning.slice(0, 300)}…` : reasoning)}`);
          if (row.result?.message) console.log(`    message: ${row.result.message}`);
        }
        if (row.result?.value === "Throttled") stopped = `a turn was throttled (${row.result.errorCode ?? "no error code"})`;
        if (stopped || row.error || row.result?.value !== "Success") break;
      }
      session.close();
      if (stopped) break cells;
    }
   }
  }
}

await end(stopped === "interrupted" ? INTERRUPTED : stopped ? EXIT_HELD : 0);
