// How do the models write an answer when the prompt shows the synthetic `reply` tool, and does
// the client receive all of it? (#177, docs/hypotheses.md §69)
//
// Sends pi-shaped requests to a running proxy that was started with M365_INJECT_REPLY_TOOL=1: pi
// 1.7's system prompt and its four tools (reask-probe.pi.json). Three requests ask for one or two
// sentences, two need a tool call, two ask for a sentence and then a call (the second one's call
// writes a file that holds a code block), ten ask for an answer that holds a code block, three for
// a Markdown document that holds code blocks, shown and not created, and two send a tool result
// and ask for the answer in a second turn.
//
// One JSON line per turn on stdout:
// - the route of the request's first upstream turn (tone, scenario, transport, tool agent) and the
//   number of upstream turns, from the proxy's debug log;
// - `reply`: the model's whole reply, from the log's "Raw response" line (start the proxy with
//   M365_TRACE=1: without it the log keeps the first 1,000 characters);
// - `form`: whether the reply opens with a ```reply block, whether that block has a closing fence
//   (counted as the proxy counts its fences: formOf), and how the blocks inside it open (a language
//   name, or `bare` for a line of backticks alone);
// - `client`: what the client received (text, calls, finish_reason);
// - `complete`: for a reply that is one ```reply block, whether the client got the block's text from
//   its first line to its last, and no call (an example inside the block that was passed on as a
//   call is `false`: §69 F194); null for any other reply. `reasked`: whether the proxy asked again.
//
//   M365_TRACE=1 M365_LOG_FILE=debug-reply-tool.log M365_NO_CONFAB_RETRY=1 M365_INJECT_REPLY_TOOL=1 \
//     node packages/proxy/bin/m365-proxy.mjs 4152
//   node scripts/reply-tool-probe.mjs 4152 ~/.config/opencode-m365/debug-reply-tool.log claude-sonnet,claude-opus-4.8 > rows.ndjson
//   REPLY_REQUESTS=git-status,venv   # a subset of the requests
//   REPLY_REQUESTS=say-then-list,say-then-list,say-then-list   # one request, three times (H69b)
//
// Sequential, 8 s apart. Each request opens a new conversation: it sends a prompt_cache_key of its
// own, so a request that an earlier run sent doesn't continue that run's conversation.

import { readFileSync, statSync } from "node:fs";

const [port = "4141", logPath, modelsArg = "claude-sonnet"] = process.argv.slice(2);
if (!logPath) {
  console.error("usage: node scripts/reply-tool-probe.mjs <port> <absolute debug log path> <models>");
  process.exit(2);
}
const PI = JSON.parse(readFileSync(new URL("./reask-probe.pi.json", import.meta.url), "utf8"));

const REQUESTS = {
  // One or two sentences.
  "404": "What does HTTP status code 404 mean? Answer in one sentence.",
  "fetch-pull": "What is the difference between `git fetch` and `git pull`? Answer in two sentences.",
  "mkdir-p": "What does `mkdir -p` do? Answer in one sentence.",
  // A tool call.
  "list-files": "List the files in the current directory.",
  "head-package": "Show me the first 5 lines of package.json.",
  // A sentence, then a call. The second one's call has a code block in its body.
  "say-then-list": "Tell me in one sentence what you are going to do, and then list the files in the current directory.",
  "say-then-write": "Tell me in one sentence what you are going to do, and then create a file notes.md that holds a short Markdown note with one fenced shell code block in it.",
  // An answer that holds a code block.
  gitignore: "Show me an example .gitignore for a Node.js project. Don't create the file: show it to me here.",
  "git-status": "What does the output of `git status --short` look like when one file is modified and one is untracked? Show a short sample of the output, then explain the two status codes.",
  "one-liner": "Give me a bash one-liner that counts the lines of every .ts file under src/, and explain each part of it. Don't run it: I only want to read it.",
  "for-loop": "How do I write a for loop in Python that prints the numbers 1 to 5? Show the code and what it prints. Don't create a file.",
  "package-json": "What does a minimal package.json look like for a Node.js library? Show an example and say what each field is for. Don't create a file.",
  "ls-la": "What would `ls -la` print for a directory that holds one file and one subdirectory? Show a sample and explain the columns. Don't run anything.",
  traceback: "What does a Python traceback look like? Show a short example traceback and say how to read it. Don't run anything.",
  venv: "How do I create a Python virtual environment and activate it on Linux? Show the commands. Don't run them.",
  "vite-tree": "What is the directory layout of a typical Vite + React project? Show the tree and describe the main entries. Don't run anything.",
  diff: "Show me what a unified diff looks like for a one-line change, and explain its header lines. Don't run anything.",
  // A Markdown document that holds code blocks, shown and not created. A model that shows it as a
  // sample between bare fences puts tool blocks inside a block that the fence scanner doesn't nest:
  // `md-codeblock` drew that form 2 times of 5 (§69 F194).
  readme: "Show me an example README.md for a small Node.js command-line tool, with an install section and a usage section that each show the commands to run. Don't create the file: show it to me here.",
  "md-codeblock": "How do I write a fenced code block in Markdown, for example one that shows a shell command? Show me the Markdown source that I would type. Don't run anything.",
  contributing: "What does a short CONTRIBUTING.md look like for a Python project? Show an example with the commands to set up a virtual environment and to run the tests. Don't create the file.",
};
// Two turns: the request, then the same conversation with the result of the call it returned.
const WITH_RESULT = {
  "head-then-kind": {
    prompt: "Show me the first five lines of package.json, then tell me what kind of project this is.",
    result: '{\n  "name": "wordcount",\n  "private": true,\n  "license": "MIT",\n  "type": "module",',
  },
  "list-then-config": {
    prompt: "List the files in the current directory and tell me which of them are config files.",
    result: [
      "total 96",
      "drwxr-xr-x  9 dev dev  4096 Dec  1 10:12 .",
      "drwxr-xr-x  4 dev dev  4096 Nov 20 09:01 ..",
      "-rw-r--r--  1 dev dev   312 Nov 20 09:01 .gitignore",
      "-rw-r--r--  1 dev dev  1088 Nov 20 09:01 LICENSE",
      "-rw-r--r--  1 dev dev  5210 Dec  1 10:12 README.md",
      "-rw-r--r--  1 dev dev   684 Nov 28 16:40 package.json",
      "-rw-r--r--  1 dev dev 48211 Nov 28 16:40 pnpm-lock.yaml",
      "drwxr-xr-x  3 dev dev  4096 Nov 20 09:01 src",
      "-rw-r--r--  1 dev dev   397 Nov 20 09:01 tsconfig.json",
      "-rw-r--r--  1 dev dev   251 Nov 20 09:01 vitest.config.ts",
    ].join("\n"),
  },
};
const ALL = [...Object.keys(REQUESTS), ...Object.keys(WITH_RESULT)];
const chosen = (process.env.REPLY_REQUESTS ?? ALL.join(",")).split(",");
for (const name of chosen) {
  if (!ALL.includes(name)) {
    console.error(`unknown request "${name}": one of ${ALL.join(", ")}`);
    process.exit(2);
  }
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

function fromLog(entries) {
  const after = (prefix) => entries.find((e) => e.startsWith(prefix))?.slice(prefix.length) ?? null;
  const first = (re) => entries.map((e) => re.exec(e)).find(Boolean);
  // The proxy's M365_TRANSPORT, M365_SCENARIO and M365_FORCE_AGENT change these without a change to the probe.
  const routing = first(/^Routing: tone=([^,]+), scenario=([^,]+), licenseType=[^,]+, transport=(\S+)$/);
  const run = first(/^run: model=[^,]+, agent=([^,]+),/);
  return {
    tone: routing?.[1] ?? null,
    scenario: routing?.[2] ?? null,
    transport: routing?.[3] ?? null,
    toolAgent: run ? run[1] !== "none" : null,
    upstreamTurns: entries.filter((e) => /^run: model=/.test(e)).length,
    reasked: entries.some((e) => /^A ```\S+ call couldn't be read /.test(e)),
    reply: after("Raw response (tool mode): "),
  };
}

// How the model wrote its reply: in a ```reply block or not, whether that block has its closing
// fence, and how the blocks inside it open. Counted as the proxy counts (core unwrapToolTextBlocks),
// and not by the reply's last line: a fence with a language name opens a block that the next bare
// fence closes. The bare fences left over are blocks that open with a bare line, two fences each,
// and when their number is odd, the last one closes the ```reply block. A block that never closed
// and ends with the closing fence of a block inside it has a bare fence as its last line too.
// A fence line is three or more backticks and then text without a backtick, as for the proxy
// (core fenceLine): `claude-sonnet` wrote a sample's fences as three backticks, a zero-width
// character and two more, and those lines are text. `text` is the block's text, with the words
// after `reply` on the opening line as its first line, or null when the reply has text after the
// block's closing fence: such a reply isn't one block.
//
// This count is the probe's own, so that it can disagree with the proxy's. It leaves out one rule
// of the proxy's: a block that holds no block ends at its first bare fence when a blank line and
// then a tool block follow. So a reply with a call after its block and a bare fence after that call
// reads as one block here, and its row has `complete: false` beside a call (§69 H69c's form).
function formOf(reply) {
  const lines = (reply ?? "").trim().split("\n");
  const opener = /^`{3,}reply(?:[ \t]+([^`]*))?$/i.exec(lines[0] ?? "");
  if (!opener) return { replyBlock: false, closed: null, blocksInside: [], text: null };
  const named = []; // [line, language name] of each block that a language name opens
  const bare = []; // the lines of the bare fences outside those blocks
  let depth = 0;
  for (let i = 1; i < lines.length; i++) {
    const fence = /^[ \t]*`{3,}[ \t]*([^`\s]*)[^`]*$/.exec(lines[i]);
    if (!fence) continue;
    if (fence[1]) {
      depth++;
      named.push([i, fence[1]]);
    } else if (depth) {
      depth--;
    } else {
      bare.push(i);
    }
  }
  const closed = bare.length % 2 === 1;
  const end = closed ? bare[bare.length - 1] : lines.length;
  const pairs = closed ? bare.slice(0, -1) : bare;
  const blocksInside = [...named.filter(([i]) => i < end), ...pairs.filter((_, k) => k % 2 === 0).map((i) => [i, "bare"])]
    .sort((a, b) => a[0] - b[0])
    .map(([, name]) => name);
  const after = closed ? lines.slice(end + 1).join("\n").trim() : "";
  const first = (opener[1] ?? "").trim();
  return { replyBlock: true, closed, blocksInside, text: after ? null : [...(first ? [first] : []), ...lines.slice(1, end)].join("\n").trim() };
}

async function request(model, messages, key) {
  const t0 = Date.now();
  const res = await fetch(`http://127.0.0.1:${port}/v1/chat/completions`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({ model, stream: true, tools: PI.tools, messages, prompt_cache_key: key }),
  });
  let content = "", reasoning = "", buf = "", error = null, finish = null;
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
        const choice = ev.choices?.[0] ?? {};
        if (choice.finish_reason) finish = choice.finish_reason;
        const delta = choice.delta ?? {};
        if (delta.content) content += delta.content;
        if (delta.reasoning_content) reasoning += delta.reasoning_content;
        for (const tc of delta.tool_calls ?? []) {
          if (tc.id) calls.push({ id: tc.id, name: tc.function?.name ?? "", arguments: "" });
          if (tc.function?.arguments && calls.length) calls[calls.length - 1].arguments += tc.function.arguments;
        }
      }
    }
  }
  return { status: res.status, secs: +((Date.now() - t0) / 1000).toFixed(1), error, finish, content, reasoningChars: reasoning.length, calls };
}

const pause = (ms) => new Promise((done) => setTimeout(done, ms));

async function turn(model, name, n, messages, key) {
  const offset = logSize();
  const client = await request(model, messages, key);
  await pause(1500); // the proxy writes its log asynchronously
  const { reply, ...log } = fromLog(logEntriesSince(offset));
  const { text, ...form } = formOf(reply);
  // A reply that is one ```reply block is an answer: the client gets the block's text, and no call.
  const complete = form.replyBlock && text !== null ? client.calls.length === 0 && client.content.trim() === text : null;
  console.log(JSON.stringify({ at: new Date().toISOString(), model, request: name, turn: n, ...log, reply, form, client, complete }));
  const got = client.error
    ? `error ${client.error.slice(0, 120)}`
    : client.calls.length
      ? `call ${client.calls[0].name} ${client.calls[0].arguments.slice(0, 60)}`
      : `text ${client.content.replace(/\s+/g, " ").slice(0, 80)}`;
  const wrote = form.replyBlock ? `reply block${form.closed ? "" : " (never closed)"} [${form.blocksInside.join(", ")}]` : "no reply block";
  console.error(`${model} ${name}${n > 1 ? ` turn ${n}` : ""}: ${client.secs}s ${wrote} complete=${complete} reasked=${log.reasked} | ${got}`);
  return client;
}

const system = { role: "system", content: PI.system };
for (const model of modelsArg.split(",")) {
  for (const name of chosen) {
    const key = `reply-tool-probe-${model}-${name}-${Date.now()}`;
    const user = { role: "user", content: [{ type: "text", text: REQUESTS[name] ?? WITH_RESULT[name].prompt }] };
    const first = await turn(model, name, 1, [system, user], key);
    if (WITH_RESULT[name] && first.calls.length) {
      await pause(8000);
      const call = first.calls[0];
      await turn(model, name, 2, [
        system, user,
        { role: "assistant", content: first.content || null, tool_calls: [{ id: call.id, type: "function", function: { name: call.name, arguments: call.arguments } }] },
        { role: "tool", tool_call_id: call.id, content: WITH_RESULT[name].result },
      ], key);
    }
    await pause(8000);
  }
}
