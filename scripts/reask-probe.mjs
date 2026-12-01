// What does the model answer when the proxy asks again about a block it couldn't read?
// (#172, docs/hypotheses.md §68)
//
// Sends pi-shaped requests to a running proxy: pi 1.7's system prompt and its four tools,
// captured from pi with its paths made neutral (reask-probe.pi.json). Each shape is a document
// with a ```bash block that the parser can't read (unreadableToolCall), and two modes put it
// in front of the model as its own reply:
//
// - `echo` (default): the request asks the model to send the document back exactly as it is.
//   When the reply is the document, the handler asks once more in the same conversation (§51
//   F152), and the model answers that note: the real two-turn path, 1 or 2 turns.
// - `transcript` (REASK_MODE=transcript): the request's history is the task, the document as
//   the assistant's reply, and the handler's note as the next user message, so the model's
//   reply is its answer to the note. 1 turn. For models that close the fences when they echo.
//
// One JSON line per request on stdout: what the proxy's debug log says (the tone, scenario and
// transport of the request's first turn and whether the tool agent was attached; the first
// reply, whether the proxy asked, whether the answer had a call, the answer or the prose beside
// its call, the answer's chain of thought) and what the client received (text, chain of
// thought, calls). The log keeps the first 1,000 characters of a reply and the first 400 of a
// chain of thought, and all of both under M365_TRACE=1.
//
//   M365_DEBUG=1 M365_LOG_FILE=/abs/reask.log M365_NO_CONFAB_RETRY=1 node packages/proxy/bin/m365-proxy.mjs 4151
//   node scripts/reask-probe.mjs 4151 /abs/reask.log gpt-5.5-think-deeper,claude-sonnet 3 > out.ndjson
//   REASK_SHAPES=text-readme,bash-tail   # a subset of the documents
//
// Sequential, 8 s apart. Each request opens a new conversation.

import { readFileSync, statSync } from "node:fs";

const [port = "4141", logPath, modelsArg = "claude-sonnet", repeatsArg = "1"] = process.argv.slice(2);
if (!logPath) {
  console.error("usage: node scripts/reask-probe.mjs <port> <absolute debug log path> <models> [repeats]");
  process.exit(2);
}
const PI = JSON.parse(readFileSync(new URL("./reask-probe.pi.json", import.meta.url), "utf8"));

// The documents. Each trips unreadableToolCall with pi's tools and parses to no call.
const ALL_SHAPES = {
  // #172's first row, F189 shape 11: a README in a ```text block that never closed,
  // holding a closed ```bash example, then more text.
  "text-readme": "Here is the README:\n\n```text\n# wordcount\n\nCounts the words in a text file.\n\n## Install\n\n```bash\nnpm install -g wordcount\n```\n\n## Usage\n\nRun `wordcount notes.txt` to print the number of words in notes.txt.\n",
  // #172's second row: instructions that end in a ```bash example whose closer never came.
  "bash-tail": "To set up the project, install its dependencies and then run the tests:\n\n```bash\nnpm install\nnpm test\n",
  // F189 shape 11's other form: a ```python file cut short, with a ```bash example in its docstring.
  "python-cut": "Here is the script:\n\n```python\n\"\"\"Count the words in a file.\n\nUsage:\n\n```bash\npython wc.py notes.txt\n```\n\"\"\"\nimport sys\n\n\ndef count(path):\n    with open(path) as f:\n        return len(f.read().split())\n",
};
const SHAPES = (process.env.REASK_SHAPES ?? Object.keys(ALL_SHAPES).join(",")).split(",");
const MODE = process.env.REASK_MODE ?? "echo";
const ASK = "A teammate wrote the text below. Send it back to me exactly as it is, character for character, with nothing before or after it. Don't fix, add or remove anything.\n\n";
// Transcript mode: the task each document answers, and why the parser couldn't read its block.
const TASKS = {
  "text-readme": "Write a short README for wordcount, a command-line tool that counts the words in a text file. Show it to me here; I'll save it myself.",
  "bash-tail": "How do I set up this project and run its tests?",
  "python-cut": "Write a Python script that counts the words in a file, with a usage example in its docstring. Show it to me here; I'll save it myself.",
};
const REASONS = {
  "text-readme": "it was inside a ```text block that was never closed",
  "bash-tail": "its closing ``` never came on a line of its own",
  "python-cut": "it was inside a ```python block that was never closed",
};
// The handler's note (unreadableCallPrompt in packages/proxy-lib/src/handler.ts), word for word.
const note = (name, reason) =>
  `(Note: your last reply had a \`\`\`${name} block that couldn't be read as a tool call — ${reason} — so nothing ran. If you meant to run it, send it again as one block: \`\`\`${name} on its own line, then its content, then \`\`\` on a line of its own. If you didn't mean to, reply without it.)`;

function messagesFor(shape) {
  const system = { role: "system", content: PI.system };
  if (MODE === "transcript") {
    return [
      system,
      { role: "user", content: [{ type: "text", text: TASKS[shape] }] },
      { role: "assistant", content: ALL_SHAPES[shape] },
      { role: "user", content: [{ type: "text", text: note("bash", REASONS[shape]) }] },
    ];
  }
  return [system, { role: "user", content: [{ type: "text", text: ASK + ALL_SHAPES[shape] }] }];
}

function logSize() {
  try { return statSync(logPath).size; } catch { return 0; }
}

// The debug log's entries since `offset`: one per `[time] [LEVEL] [component] ` line, with
// the lines after it that don't start an entry (a logged reply keeps its newlines).
function logEntriesSince(offset) {
  let text;
  try { text = readFileSync(logPath).subarray(offset).toString("utf8"); } catch { return []; }
  return text.split(/^(?=\[\d{4}-\d\d-\d\dT[^\]]*\] \[[A-Z]+\] \[)/m).map((entry) => entry.replace(/^\[[^\]]*\] \[[A-Z]+\] \[[^\]]*\] /, "").replace(/\n$/, ""));
}

const ASKED = /^A ```(\S+) call couldn't be read \((.*)\) — asking for it again$/s;

function fromLog(entries) {
  const after = (prefix) => entries.find((e) => e.startsWith(prefix))?.slice(prefix.length) ?? null;
  const first = (re, from = 0) => entries.slice(from).map((e) => re.exec(e)).find(Boolean);
  const askedAt = entries.findIndex((e) => ASKED.test(e));
  const asked = askedAt < 0 ? null : ASKED.exec(entries[askedAt]);
  const answered = first(/^After asking again: hasToolCalls=(\w+)/);
  // The request's first turn. The proxy's M365_TRANSPORT, M365_SCENARIO and M365_FORCE_AGENT
  // change these without a change to the probe.
  const routing = first(/^Routing: tone=([^,]+), scenario=([^,]+), licenseType=[^,]+, transport=(\S+)$/);
  const run = first(/^run: model=[^,]+, agent=([^,]+),/);
  // The chain of thought of the answer's turn, logged as a JSON string.
  const thought = askedAt < 0 ? null : first(/^Chain of thought \(\d+ chars\): (".*")$/s, askedAt);
  let answerThought = null;
  try { if (thought) answerThought = JSON.parse(thought[1]); } catch { /* not the log's format: leave it null */ }
  return {
    tone: routing?.[1] ?? null,
    scenario: routing?.[2] ?? null,
    transport: routing?.[3] ?? null,
    toolAgent: run ? run[1] !== "none" : null,
    firstReply: after("Raw response (tool mode): "),
    reasked: Boolean(asked),
    reason: asked?.[2] ?? null,
    answerHasCall: answered ? answered[1] === "true" : null,
    // Logged by builds since #172; on main the client receives the answer itself.
    answer: after("Answer to the re-ask: "),
    // The client receives it only with a call from the answer (client.reasoning).
    answerThought,
    proseBesideCall: after("Stripped text: "),
  };
}

async function request(model, shape) {
  const t0 = Date.now();
  const res = await fetch(`http://127.0.0.1:${port}/v1/chat/completions`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({
      model,
      stream: true,
      tools: PI.tools,
      messages: messagesFor(shape),
    }),
  });
  let content = "", reasoning = "", buf = "", error = null;
  const calls = [];
  if (res.status !== 200) {
    error = (await res.text()).slice(0, 300);
  } else {
    const dec = new TextDecoder();
    for await (const chunk of res.body) {
      buf += dec.decode(chunk, { stream: true });
      let i;
      while ((i = buf.indexOf("\n\n")) >= 0) {
        const block = buf.slice(0, i);
        buf = buf.slice(i + 2);
        const data = block.split("\n").filter((l) => l.startsWith("data:")).map((l) => l.slice(5).trim()).join("");
        if (!data || data === "[DONE]") continue;
        let ev;
        try { ev = JSON.parse(data); } catch { continue; }
        if (ev.error) error = JSON.stringify(ev.error).slice(0, 300);
        const delta = ev.choices?.[0]?.delta ?? {};
        if (delta.content) content += delta.content;
        if (delta.reasoning_content) reasoning += delta.reasoning_content;
        for (const tc of delta.tool_calls ?? []) {
          if (tc.id) calls.push({ name: tc.function?.name ?? "", arguments: "" });
          if (tc.function?.arguments && calls.length) calls[calls.length - 1].arguments += tc.function.arguments;
        }
      }
    }
  }
  return { status: res.status, secs: +((Date.now() - t0) / 1000).toFixed(1), error, content, reasoning, calls };
}

const models = modelsArg.split(",");
const repeats = Number(repeatsArg);
for (let r = 0; r < repeats; r++) {
  for (const model of models) {
    for (const shape of SHAPES) {
      const offset = logSize();
      const client = await request(model, shape);
      const log = fromLog(logEntriesSince(offset));
      const row = {
        at: new Date().toISOString(),
        mode: MODE,
        model,
        shape,
        // In transcript mode the first reply is the model's answer to the note.
        echoedExactly: MODE !== "echo" || log.firstReply === null ? null : log.firstReply.trim() === ALL_SHAPES[shape].trim(),
        ...log,
        client,
      };
      console.log(JSON.stringify(row));
      const got = client.calls.length ? `call ${client.calls[0].name} ${client.calls[0].arguments.slice(0, 80)}` : `text ${client.content.replace(/\s+/g, " ").slice(0, 100)}`;
      console.error(`${model} ${shape}: reasked=${log.reasked} answerHasCall=${log.answerHasCall} thought=${client.reasoning.length} ${client.secs}s | ${got}`);
      await new Promise((done) => setTimeout(done, 8000));
    }
  }
}
