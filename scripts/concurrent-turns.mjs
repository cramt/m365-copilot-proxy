// Several clients at once on one running proxy, each in a conversation of its own on its own model:
// does every conversation get its own replies, and does a request wait for another's turn?
//
// Each client keeps a running total: its first message gives a start value that no other client has,
// and each later one says to add 7. The right reply to a round is a number that only that client's
// own earlier turns give, so a reply from another conversation, or from one that lost its history,
// shows as wrong. In each round every client sends its next request at the same moment (streamed,
// through `/v1/chat/completions`); a last round sends them one after another. For each request the
// script prints when it was sent, when its first text came and when it ended, from the script's
// start; for each round how long it took in all, and for a round at once how long its requests took
// together; and at the end how many replies were right. A request's time is counted from the moment
// at which the script sent it, so it has any time that the request waited in the proxy, and a round
// at once takes as long as its longest request whatever the proxy does. What shows whether requests
// waited is the last round: requests that each waited for the turn before them would make a round at
// once as long as the last round, and requests whose turns run at the same time make it shorter. The
// first round has the first turn of each conversation, which was the longest turn of a conversation
// with an Office app's agent (hypotheses §83 F257). The proxy's debug log has when each turn began
// and ended.
//
// Usage (the proxy must be running; inside `nix develop`, from the repository root):
//   node scripts/concurrent-turns.mjs [--port <port>] [--rounds <n>] <model> <model>…
//   node scripts/concurrent-turns.mjs gpt-5.5 "auto(word)" "auto(excel)"
//
//   --port <port>   the proxy's port (default 4141)
//   --rounds <n>    the rounds in which all clients send at once (default 3)
//   <model>         one client for each model named; a model named twice gets two conversations
//
// Cost: (rounds + 1) turns for each client, on the account's turn budget like the turns of any
// request. Models that count on an allowance take a unit of it each turn: name `auto(word)` and
// `auto(excel)`, which count on none. Exit status 1 when a reply was wrong or a request failed.
//
// The first round begins a conversation for each client at the same moment, where operating
// principle 1 of AGENTS.md has experiments run one conversation at a time: this script measures what
// the proxy and M365 do then. Start the proxy with M365_AVOID_THROTTLING=1, as in the runs of
// hypotheses §83 F257, in which no turn was refused by a throttle, and run one command at a time.
//
// A prompt that asks a model to keep a "code word" was refused by M365's classifier on the `chat`
// backend and by Excel's agent (2026-12-27, hypotheses §83 F257): the running total wasn't.

import { parseArgs } from "node:util";

const { values, positionals: models } = parseArgs({
  allowPositionals: true,
  options: { port: { type: "string", default: "4141" }, rounds: { type: "string", default: "3" } },
});
const rounds = Number(values.rounds);
if (models.length === 0 || !(rounds >= 1)) {
  console.error("Usage: node scripts/concurrent-turns.mjs [--port <port>] [--rounds <n>] <model> <model>…");
  process.exit(2);
}
const url = `http://127.0.0.1:${values.port}/v1/chat/completions`;
const t0 = Date.now();
const since = (t) => ((t - t0) / 1000).toFixed(1);
const seconds = (ms) => (ms / 1000).toFixed(1);
/** One client for each model: where its total starts, and its conversation so far. */
const clients = models.map((model, i) => ({ model, start: 1000 + 100 * i + Math.floor(Math.random() * 90), messages: [] }));

/**
 * Send a client's next request and read its streamed reply. The total that is right is the one of the
 * client's own conversation at that time: a request that got no reply left it as it was, so the next
 * request asks for the same step again, and a client whose first request got none starts again.
 */
async function ask(client) {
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
  let error = "";
  try {
    const res = await fetch(url, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ model: client.model, stream: true, messages: client.messages }) });
    status = res.status;
    if (!res.ok) error = (await res.text()).slice(0, 300);
    else {
      const decoder = new TextDecoder();
      let buffer = "";
      for await (const chunk of res.body) {
        buffer += decoder.decode(chunk, { stream: true });
        for (let nl = buffer.indexOf("\n"); nl >= 0; nl = buffer.indexOf("\n")) {
          const line = buffer.slice(0, nl).trim();
          buffer = buffer.slice(nl + 1);
          if (!line.startsWith("data:") || line === "data: [DONE]") continue;
          const event = JSON.parse(line.slice(5));
          if (event.error) error = String(event.error.message ?? event.error.code ?? "error").slice(0, 300);
          const delta = event.choices?.[0]?.delta?.content;
          if (delta) {
            first ||= Date.now();
            text += delta;
          }
        }
      }
    }
  } catch (e) {
    error = String(e?.message ?? e);
  }
  const end = Date.now();
  // A request without a reply leaves the conversation as it was, as a client would.
  if (text) client.messages.push({ role: "assistant", content: text });
  else client.messages.pop();
  // A stream that had an error isn't a right reply, whatever text came before the error.
  return { model: client.model, ok: !error && text.trim().replace(/[.,\s]/g, "") === expected, status, start, first, end, text: text.trim().slice(0, 80), error };
}

const show = (r) => console.log(
  `  ${r.model.padEnd(26)} ${r.ok ? "ok  " : "FAIL"} sent ${since(r.start)}s, first text ${r.first ? since(r.first) : "-"}s, ended ${since(r.end)}s (${seconds(r.end - r.start)} s)` +
  (r.ok ? "" : ` status ${r.status}, got ${JSON.stringify(r.text)} ${r.error}`),
);
const all = [];
for (let round = 1; round <= rounds; round++) {
  const began = Date.now();
  const results = await Promise.all(clients.map((client) => ask(client)));
  const together = results.reduce((ms, r) => ms + (r.end - r.start), 0);
  console.log(`round ${round}, all at once: ${seconds(Date.now() - began)} s in all; its requests took ${seconds(together)} s together`);
  results.forEach(show);
  all.push(...results);
}
{
  const began = Date.now();
  const results = [];
  for (const client of clients) results.push(await ask(client));
  console.log(`round ${rounds + 1}, one after another: ${seconds(Date.now() - began)} s in all`);
  results.forEach(show);
  all.push(...results);
}
const right = all.filter((r) => r.ok).length;
console.log(`${right} of ${all.length} replies were the total of their own conversation`);
process.exitCode = right === all.length ? 0 : 1;
