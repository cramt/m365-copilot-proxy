// Several clients at once on one running proxy, each in a conversation of its own on the model that
// its argument names: does every conversation get its own replies, does a request wait for another's
// turn, and how many turns run at the same moment?
//
// Each client keeps a running total: its first message gives a start value that no other client has,
// and each later one says to add 7. The right reply to a round is a number that only that client's
// own earlier turns give, so a reply from another conversation, or from one that lost its history,
// shows as wrong. In each round every client sends its next request at the same moment (streamed,
// through `/v1/chat/completions`); a last round sends them one after another. For each request the
// script prints when it was sent, when its first text came and when it ended, from the script's
// start; for each round how long it took in all, for a round at once how long its requests took
// together, and for each model how many replies were right and how long its requests took; and at the
// end how many replies were right. A request's time is counted from the moment at which the script
// sent it, so it has any time that the request waited in the proxy, and a round at once takes as long
// as its longest request whatever the proxy does. What shows whether requests waited is the last
// round: requests that each waited for the turn before them would make a round at once as long as
// the last round, and requests whose turns run at the same time make it shorter. The first round has
// the first turn of each conversation, which was the longest turn of a conversation with an Office
// app's agent (hypotheses §83 F257).
//
// With `--log` the script also reads the proxy's debug log after each round at once and prints how
// many turns the proxy began in that round, over which transport and on which Office app's agent, how
// many turns ran at the same moment, the AugLoop sessions that became ready, and each turn whose
// status the log names as another one than `Success`. A turn of the `chat` backend counts from its
// `Routing:` line to its `Turn <n> ended` line, which the proxy writes at the frame or the event that
// ends the turn, and a turn of an Office app's agent from its `<App> turn <n>:` line to its `ended`
// line. Where the log has no `Turn <n> ended` line, as with a proxy that doesn't write it yet, the
// script counts each `chat` turn until the close of its socket (`WS closed`), and says so once the log
// has such a close. The close came 0.02 to 0.57 s after the turn's last frame in the runs of
// hypotheses §86, and 30 s after it for 2 of their 259 sockets (§86 F273), so the number of turns at
// one moment and the time for which they ran together can then be too high. The frame dumps
// (`M365_DUMP_FRAMES=1`) have the time of that frame. From a log without that line the script names a
// `chat` turn's status that is another one than `Success` only where the log has a `Turn result:` or a
// `WS error:` line for the turn.
//
// A line for a turn's end doesn't say which turn it is of, so the script counts the lines: a turn of
// an earlier round that still runs when a round begins is in that round's count, and the script says
// how many there were. The log is the one of a proxy started with `M365_DEBUG=1`. Every proxy of a
// user writes to one file unless `M365_LOG_FILE` names another, and the counts are of every turn of
// the `chat` backend and of the Office apps' agents that the file has from the script's start on: no
// other client may use the proxy during a run, and no other proxy the file. The turns of the agent
// runtime (a `(cowork)` or `(code)` model) are not counted.
//
// Usage (the proxy must be running; inside `nix develop`, from the repository root):
//   node scripts/concurrent-turns.mjs [options] <model> <model>…
//   node scripts/concurrent-turns.mjs gpt-5.5 "auto(word)" "auto(excel)"
//   node scripts/concurrent-turns.mjs --rounds 2 --no-sequential --log ~/.config/opencode-m365/debug.log \
//     "gpt-5.5*8" "auto(word)*3" "auto(excel)*3" "gpt-6.2-sol(ppt)*2"
//
//   --port <port>     the proxy's port (default 4141)
//   --rounds <n>      the rounds in which all clients send at once (default 3)
//   --no-sequential   leave out the last round, in which the clients send one after another
//   --timeout <s>     how long a request may take before the script ends it (default 1200: under
//                     M365_AVOID_THROTTLING=1 a streamed request waits in the proxy for 15 minutes at most
//                     before a turn)
//   --log <file>      the proxy's debug log, for the turns that ran at the same moment (above)
//   --json <file>     also write every request and every reading of the log to this file, after each round
//   <model>           one client for each model named; a model named twice gets two conversations,
//                     and `<model>*<n>` means n clients on that model
//
// Cost: one turn for each client in each round, the last round included, on the account's turn budget
// like the turns of any request. Models that count on an allowance take a unit of it each turn: name
// `auto(word)`, `auto(excel)` and `gpt-6.2-sol(ppt)`, which count on none. Exit status 1 when a reply
// was wrong or a request failed.
//
// The first round begins a conversation for each client at the same moment, where operating
// principle 1 of AGENTS.md has experiments run one conversation at a time: this script measures what
// the proxy and M365 do then. Start the proxy with M365_AVOID_THROTTLING=1, as in the runs of
// hypotheses §83 F257, in which no turn was refused by a throttle, and run one command at a time.
// Under that variable the proxy sends the turns of a round at the same moment only while the
// account's turn budget allows all of them: the proxy delays the requests that the budget doesn't
// allow yet, and answers one that would wait longer than 15 minutes with an error.
//
// A prompt that asks a model to keep a "code word" was refused by M365's classifier on the `chat`
// backend and by Excel's agent (2026-12-27, hypotheses §83 F257): the running total wasn't.

import { accessSync, closeSync, constants, openSync, readFileSync, realpathSync, statSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";

const USAGE = "Usage: node scripts/concurrent-turns.mjs [--port <port>] [--rounds <n>] [--no-sequential] [--timeout <s>] [--log <file>] [--json <file>] <model>[*<n>] <model>[*<n>]…";

/** The Office apps as the proxy's log names them in a turn's lines. */
export const OFFICE_APPS = ["Word", "Excel", "PowerPoint"];

/** One model for each client: `<model>*<n>` means n clients on that model. */
export function expandModels(specs) {
  return specs.flatMap((spec) => {
    const times = /^(.+)\*(\d+)$/.exec(spec);
    return times ? Array.from({ length: Number(times[2]) }, () => times[1]) : [spec];
  });
}

/**
 * What a proxy's debug log has of turns between two times: when each turn began and ended, when an
 * AugLoop session became ready, and each turn that ended with another status than `Success`. An
 * event's `kind` is the transport of a turn of the `chat` backend where it begins (`chathub`,
 * `streamhub`), `chat` where it ends, since that line names no transport, and the app's name for a
 * turn of an Office app's agent. A `chat` turn ends at its `Turn <n> ended` line (`chatEnds` is
 * `"turn"`). A log without such a line between the two times is read as the log of a proxy that
 * doesn't write it: its `chat` turns end at the `WS closed` line of their sockets (`chatEnds` is
 * `"close"`), and a `chat` turn's status that is another one than `Success` is then known only
 * where the log has a `Turn result:` or a `WS error:` line. `chatEnds` is undefined while the log
 * has neither a `Turn <n> ended` nor a `WS closed` line. Lines without a time at their start, which
 * a logged text of several lines has, are left out. The turns of the agent runtime are no events
 * here.
 */
export function turnEvents(logText, fromMs = -Infinity, toMs = Infinity) {
  const found = [];
  const ready = [];
  for (const line of logText.split(/\r?\n/)) {
    const head = /^\[(\d{4}-\d\d-\d\dT[\d:.]+Z)\] \[(?:INFO|WARN|ERROR)\] \[([\w-]+)\] (.*)$/.exec(line);
    if (!head) continue;
    const t = Date.parse(head[1]);
    if (!(t >= fromMs && t <= toMs)) continue;
    const [, , source, rest] = head;
    // `by` names the way of reading a `chat` turn's end that uses the line: `turn` or `close`.
    if (source === "session") {
      const routing = /^Routing: .*\btransport=(\w+)/.exec(rest);
      // The status is a result's name, with its error code, `stopped`, `no result`, or `error: <message>`.
      // Of an error's message with a line break, only what is before the break is on this line.
      const ended = /^Turn \d+ ended: (.*?)(?:, \d+ chars\b.*)?$/.exec(rest);
      if (routing) found.push({ event: { t, kind: routing[1], delta: 1 } });
      else if (ended) found.push({ by: "turn", event: { t, kind: "chat", delta: -1 }, other: ended[1] === "Success" ? undefined : `chat: ${ended[1]}` });
      else if (rest.startsWith("WS closed, answer length:")) found.push({ by: "close", event: { t, kind: "chat", delta: -1 } });
      else if (rest.startsWith("Turn result: ")) found.push({ by: "close", t, other: `chat: ${rest.slice("Turn result: ".length)}` });
      else if (rest.startsWith("WS error:")) found.push({ by: "close", t, other: `chat: socket error:${rest.slice("WS error:".length)}` });
    } else if (source === "office-agent") {
      const began = /^(\w+) turn \d+: selectedModel=/.exec(rest);
      const ended = /^(\w+) turn \d+ ended: (.*?)(?:, \d+ chars\b.*)?$/.exec(rest);
      if (began && OFFICE_APPS.includes(began[1])) found.push({ event: { t, kind: began[1], delta: 1 } });
      else if (ended && OFFICE_APPS.includes(ended[1])) {
        found.push({ event: { t, kind: ended[1], delta: -1 }, other: ended[2] === "Success" ? undefined : `${ended[1]}: ${ended[2]}` });
      }
    } else if (source === "augloop") {
      const session = /^AugLoop session ready \((\w+),/.exec(rest);
      if (session) ready.push({ t, app: session[1] });
    }
  }
  const chatEnds = found.some(({ by }) => by === "turn") ? "turn" : found.some(({ by, event }) => by === "close" && event) ? "close" : undefined;
  const kept = found.filter(({ by }) => !by || by === (chatEnds ?? "close"));
  return {
    events: kept.filter(({ event }) => event).map(({ event }) => event),
    notSuccess: kept.filter(({ other }) => other).map(({ event, t, other }) => ({ t: event?.t ?? t, text: other })),
    ready,
    chatEnds,
  };
}

/**
 * How many of those turns ran at the same moment from `fromMs` on. The events before that time only
 * say how many turns were running when it came (`carried`): those count among the turns that run at
 * a moment, and not among the turns that began. `most.all` is the most turns at one moment, and
 * `most.at` how many of them were of the `chat` backend and of the Office apps' agents at that
 * moment; `most.chat` and `most.office` are the most of each of the two by itself. The events of one
 * millisecond count in the order in which the log has them. So a turn whose end the proxy wrote
 * before the beginning of another turn doesn't count as running with that turn, and a turn that
 * began and ended in one millisecond leaves the count as it was. `allFor` is how long every turn
 * that began ran together with the others, in ms, from the moment at which the last one began to the
 * moment at which the count of running turns first fell. It is 0 when they never all did, when none
 * had ended yet (`allRunning` is true then), and when turns were carried, since an end doesn't say
 * which turn it is of. For the same reason the end of a turn that has no beginning in the events
 * lowers a count only while a turn of its group runs. It is then read as the end of such a turn:
 * the count of that group is one too low until none of its turns runs, and `allFor` is too short,
 * or 0, when that end comes before the first end of a turn that began.
 */
export function turnsRunning(events, fromMs = -Infinity) {
  // The sort keeps the events of one time in the order in which they came, which is the log's order.
  const sorted = [...events].sort((a, b) => a.t - b.t);
  const total = sorted.filter((event) => event.delta > 0 && event.t >= fromMs).length;
  const began = {};
  let chat = 0;
  let office = 0;
  let carried = -1;
  const most = { all: 0, at: { chat: 0, office: 0 }, chat: 0, office: 0 };
  let firstBegan = 0;
  let lastBegan = 0;
  let allSince = 0;
  let allUntil = 0;
  for (const event of sorted) {
    const inRound = event.t >= fromMs;
    if (inRound && carried < 0) {
      // The turns that run as the round begins are the most at one moment until a turn begins.
      carried = chat + office;
      Object.assign(most, { all: carried, at: { chat, office }, chat, office });
    }
    if (inRound && event.delta > 0) {
      began[event.kind] = (began[event.kind] ?? 0) + 1;
      firstBegan ||= event.t;
      lastBegan = event.t;
    }
    const ran = chat + office;
    if (OFFICE_APPS.includes(event.kind)) office = Math.max(0, office + event.delta);
    else chat = Math.max(0, chat + event.delta);
    if (!inRound) continue;
    // All ran together until a count fell: an end that lowers none, of a turn without a beginning, ends nothing.
    if (allSince && !allUntil && chat + office < ran) allUntil = event.t;
    // With no turn carried, as many turns as began in the round run only once the last one has begun.
    if (event.delta > 0 && carried === 0 && chat + office === total) allSince = event.t;
    if (chat + office > most.all) {
      most.all = chat + office;
      most.at = { chat, office };
    }
    most.chat = Math.max(most.chat, chat);
    most.office = Math.max(most.office, office);
  }
  if (carried < 0) {
    carried = chat + office;
    Object.assign(most, { all: carried, at: { chat, office }, chat, office });
  }
  return {
    began, total, carried, most, beganWithin: lastBegan - firstBegan,
    allFor: allUntil ? allUntil - allSince : 0, allRunning: allSince > 0 && !allUntil, stillRunning: chat + office,
  };
}

const seconds = (ms) => (ms / 1000).toFixed(1);
const counted = (n, noun) => `${n} ${noun}${n === 1 ? "" : "s"}`;

/** The lines that say what the log has of a round that began at `fromMs`. */
export function formatLogReading({ events, notSuccess, ready, chatEnds }, fromMs = -Infinity) {
  const run = turnsRunning(events, fromMs);
  const lines = [];
  // Only for a round in which a turn of the `chat` backend began. Without one, a `WS closed` line is the
  // close of an earlier turn's socket, and doesn't show that the proxy writes no `Turn <n> ended` line.
  if (chatEnds === "close" && Object.keys(run.began).some((kind) => !OFFICE_APPS.includes(kind))) {
    lines.push("  the log has no `Turn <n> ended` line: a `chat` turn counts until its socket closed, which is later than its end");
  }
  if (run.total === 0) lines.push("  the proxy's log has no turn of the `chat` backend or of an Office app's agent that began in this round's time");
  else {
    const kinds = Object.entries(run.began).map(([kind, n]) =>
      OFFICE_APPS.includes(kind) ? `${n} on ${kind}'s agent` : `${n} over ${kind === "chathub" ? "Chathub" : kind === "streamhub" ? "StreamHub" : kind}`);
    lines.push(`  the proxy's log: ${counted(run.total, "turn")} began within ${seconds(run.beganWithin)} s (${kinds.join(", ")})`);
    let most = `  running at one moment: at most ${counted(run.most.all, "turn")}, ${run.most.at.chat} of the \`chat\` backend and ${run.most.at.office} of the Office apps' agents`;
    // Each group's most, where that was at another moment than the most turns in all.
    if (run.most.chat !== run.most.at.chat) most += `; at another moment ${run.most.chat} of the \`chat\` backend`;
    if (run.most.office !== run.most.at.office) most += `; at another moment ${run.most.office} of the Office apps' agents`;
    if (run.total > 1 && run.allFor) most += `; all ${run.total} for ${seconds(run.allFor)} s`;
    lines.push(most);
  }
  if (run.carried) lines.push(`  ${counted(run.carried, "turn")} that began before the round ${run.carried === 1 ? "was" : "were"} running when it began`);
  const sessions = new Map();
  for (const { t, app } of ready) if (t >= fromMs) sessions.set(app, (sessions.get(app) ?? 0) + 1);
  if (sessions.size) lines.push(`  AugLoop sessions that became ready: ${[...sessions].map(([app, n]) => `${n} of ${app}`).join(", ")}`);
  if (run.stillRunning) lines.push(`  ${counted(run.stillRunning, "turn")} had no end in the log when it was read`);
  const other = notSuccess.filter(({ t }) => t >= fromMs).map(({ text }) => text);
  if (other.length) lines.push(`  ended with another status than Success: ${other.join("; ")}`);
  return lines;
}

/** The middle value of sorted numbers, and the mean of the two middle ones of an even count. */
const median = (sorted) => (sorted[Math.floor((sorted.length - 1) / 2)] + sorted[Math.ceil((sorted.length - 1) / 2)]) / 2;

/** For each model of a round's requests: how many replies were right, and the shortest, the median and the longest request. */
export function byModel(results) {
  const models = new Map();
  for (const r of results) models.set(r.model, [...(models.get(r.model) ?? []), r]);
  return [...models].map(([model, rs]) => {
    const took = rs.map((r) => r.end - r.start).sort((a, b) => a - b);
    const failures = new Map();
    for (const r of rs) {
      if (r.ok) continue;
      // Without an error the request was answered, with another text than the total or with none.
      const why = r.code || (r.text ? "another reply" : "no text");
      failures.set(why, (failures.get(why) ?? 0) + 1);
    }
    return `  ${model}: ${rs.filter((r) => r.ok).length} of ${rs.length} right, ${seconds(took[0])} to ${seconds(took[took.length - 1])} s (median ${seconds(median(took))} s)` +
      (failures.size ? `, not right: ${[...failures].map(([code, n]) => `${n} ${code}`).join(", ")}` : "");
  });
}

/**
 * Send a client's next request and read its streamed reply. The total that is right is the one of the
 * client's own conversation at that time: a request that got no reply left it as it was, so the next
 * request asks for the same step again, and a client whose first request got none starts again.
 * `code` names what failed: the code of the proxy's error, or its type where it has no code
 * (`upstream_error`), `http_<status>` for an answer that is no error of the proxy's form,
 * `script_timeout`, `stream_cut` for a reply that the script couldn't read to its end, and
 * `no_response` for a request that got no answer.
 */
export async function ask(client, { url, timeoutMs, fetch = globalThis.fetch }) {
  const answered = client.messages.filter((message) => message.role === "assistant").length;
  const expected = String(client.start + 7 * answered);
  const content = answered === 0
    ? `We are keeping a running total. It starts at ${client.start}. Reply with the total as a number and nothing else.`
    : "Add 7 to the running total. Reply with the new total as a number and nothing else.";
  client.messages.push({ role: "user", content });
  const start = Date.now();
  let first = 0;
  let text = "";
  let status = 0;
  let code = "";
  let error = "";
  const failed = (e) => {
    code = String(e?.code || e?.type || "error");
    // Never empty: a reply with an error isn't a right reply.
    error = String(e?.message || e?.code || e?.type || "error").slice(0, 300);
  };
  try {
    const res = await fetch(url, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ model: client.model, stream: true, messages: client.messages }),
      signal: AbortSignal.timeout(timeoutMs),
    });
    status = res.status;
    if (!res.ok) {
      const body = await res.text();
      let named;
      try {
        named = JSON.parse(body)?.error;
      } catch {}
      // An answer that isn't the proxy's own error, a server's default page for example, names no code.
      failed(named && typeof named === "object" ? named : { code: `http_${status}`, message: body });
    } else {
      const decoder = new TextDecoder();
      let buffer = "";
      for await (const chunk of res.body) {
        buffer += decoder.decode(chunk, { stream: true });
        for (let nl = buffer.indexOf("\n"); nl >= 0; nl = buffer.indexOf("\n")) {
          const line = buffer.slice(0, nl).trim();
          buffer = buffer.slice(nl + 1);
          if (!line.startsWith("data:") || line === "data: [DONE]") continue;
          const event = JSON.parse(line.slice(5));
          if (event.error) failed(event.error);
          const delta = event.choices?.[0]?.delta?.content;
          if (delta) {
            first ||= Date.now();
            text += delta;
          }
        }
      }
    }
  } catch (e) {
    failed({ code: e?.name === "TimeoutError" ? "script_timeout" : status ? "stream_cut" : "no_response", message: e?.message ?? e });
  }
  const end = Date.now();
  // A request without a reply leaves the conversation as it was, as a client would.
  if (text) client.messages.push({ role: "assistant", content: text });
  else client.messages.pop();
  // A stream that had an error isn't a right reply, whatever text came before the error.
  return { model: client.model, ok: !error && text.trim().replace(/[.,\s]/g, "") === expected, status, code, start, first, end, expected, text: text.trim().slice(0, 80), error };
}

async function main() {
  const { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      port: { type: "string", default: "4141" },
      rounds: { type: "string", default: "3" },
      "no-sequential": { type: "boolean", default: false },
      timeout: { type: "string", default: "1200" },
      log: { type: "string" },
      json: { type: "string" },
    },
  });
  const models = expandModels(positionals);
  const rounds = Number(values.rounds);
  // AbortSignal.timeout takes whole milliseconds, below 2^32.
  const timeoutMs = Math.round(Number(values.timeout) * 1000);
  // An empty file name is what an unset shell variable gives: without this check the run would go on without its log.
  if (models.length === 0 || !Number.isInteger(rounds) || rounds < 1 || !(timeoutMs >= 1000 && timeoutMs <= 86_400_000) || values.log === "" || values.json === "") {
    console.error(USAGE);
    process.exit(2);
  }
  // Before any request is sent: a log that can't be read, or a record that can't be written.
  try {
    if (values.log) {
      if (!statSync(values.log).isFile()) throw new Error(`${values.log} is no file`);
      accessSync(values.log, constants.R_OK);
    }
    // Opened as it is written later: a directory, or a file that can't be written, fails here.
    if (values.json) closeSync(openSync(values.json, "a"));
    // The record replaces its file after each round, so its file must be another one than the proxy's log.
    if (values.log && values.json) {
      const [log, record] = [statSync(values.log), statSync(values.json)];
      if (realpathSync(values.log) === realpathSync(values.json) || (log.ino !== 0 && log.ino === record.ino && log.dev === record.dev)) {
        throw new Error("--log and --json name the same file");
      }
    }
  } catch (error) {
    console.error(`No request sent: ${error.message}`);
    process.exit(2);
  }
  const url = `http://127.0.0.1:${values.port}/v1/chat/completions`;
  const t0 = Date.now();
  const since = (t) => ((t - t0) / 1000).toFixed(1);
  /** One client for each model: where its total starts, and its conversation so far. */
  const clients = models.map((model, i) => ({ model, start: 1000 + 100 * i + Math.floor(Math.random() * 90), messages: [] }));

  const show = (r) => console.log(
    `  ${r.model.padEnd(26)} ${r.ok ? "ok  " : "FAIL"} sent ${since(r.start)}s, first text ${r.first ? since(r.first) : "-"}s, ended ${since(r.end)}s (${seconds(r.end - r.start)} s)` +
    (r.ok ? "" : ` status ${r.status}, got ${JSON.stringify(r.text)} ${r.code} ${r.error}`),
  );
  const all = [];
  const record = [];
  const save = () => {
    if (values.json) writeFileSync(values.json, `${JSON.stringify({ port: values.port, models, rounds: record }, null, 1)}\n`);
  };
  for (let round = 1; round <= rounds; round++) {
    const began = Date.now();
    const results = await Promise.all(clients.map((client) => ask(client, { url, timeoutMs })));
    const ended = Date.now();
    const together = results.reduce((ms, r) => ms + (r.end - r.start), 0);
    console.log(`round ${round}, all at once: ${seconds(ended - began)} s in all; its requests took ${seconds(together)} s together`);
    results.forEach(show);
    byModel(results).forEach((line) => console.log(line));
    let reading;
    if (values.log) {
      // The proxy writes a turn's `ended` line before it ends the request's stream, so the log has those
      // lines now, but for a request that the script ended at its time limit. The wait is for a proxy
      // that doesn't write `Turn <n> ended`: the close of a socket, to which the script then counts a
      // `chat` turn, comes after the request's end (below). The script and the proxy read one clock, and
      // the proxy writes a turn's first line after the script has sent the request: the round's lines
      // begin at `began`.
      await new Promise((done) => setTimeout(done, 250));
      try {
        let read = turnEvents(readFileSync(values.log, "utf8"), t0);
        // For a proxy that doesn't write `Turn <n> ended`, a `chat` turn counts until its socket's close, which
        // came within 0.57 s of the turn's last frame for all but 2 of 259 sockets (hypotheses §86 F273).
        if (read.chatEnds !== "turn" && turnsRunning(read.events, began).stillRunning) {
          await new Promise((done) => setTimeout(done, 1000));
          read = turnEvents(readFileSync(values.log, "utf8"), t0);
        }
        formatLogReading(read, began).forEach((line) => console.log(line));
        reading = {
          ...turnsRunning(read.events, began),
          chatEnds: read.chatEnds,
          sessionsReady: read.ready.filter(({ t }) => t >= began).length,
          notSuccess: read.notSuccess.filter(({ t }) => t >= began).map(({ text }) => text),
          events: read.events.filter(({ t }) => t >= began),
        };
      } catch (error) {
        console.log(`  the proxy's log wasn't read: ${error.message}`);
      }
    }
    all.push(...results);
    record.push({ round, atOnce: true, began, ended, requests: results, log: reading });
    save();
  }
  if (!values["no-sequential"]) {
    const began = Date.now();
    const results = [];
    for (const client of clients) results.push(await ask(client, { url, timeoutMs }));
    console.log(`round ${rounds + 1}, one after another: ${seconds(Date.now() - began)} s in all`);
    results.forEach(show);
    byModel(results).forEach((line) => console.log(line));
    all.push(...results);
    record.push({ round: rounds + 1, atOnce: false, began, ended: Date.now(), requests: results });
    save();
  }
  const right = all.filter((r) => r.ok).length;
  console.log(`${right} of ${all.length} replies were the total of their own conversation`);
  process.exitCode = right === all.length ? 0 : 1;
}

/** Whether this file is the script that Node was started with (`process.argv[1]`), also through a symlink. */
function runAsMain() {
  if (!process.argv[1]) return false;
  try {
    return realpathSync(process.argv[1]) === fileURLToPath(import.meta.url);
  } catch {
    return false;
  }
}

if (runAsMain()) {
  try {
    await main();
  } catch (error) {
    console.error(error?.message ?? error);
    process.exitCode = 1;
  }
}
