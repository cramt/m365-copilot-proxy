// How do the models write an answer when the prompt shows the synthetic `reply` tool, and does
// the client receive all of it? (#177, docs/hypotheses.md §69)
//
// Sends pi-shaped requests to a running proxy that was started with M365_INJECT_REPLY_TOOL=1: pi
// 1.7's system prompt and its four tools (reask-probe.pi.json). Three requests ask for one or two
// sentences, two need a tool call, four ask for a sentence and then a call (three of the calls
// write a file that holds a code block), one asks for a plan under a heading and then two things
// to look at, five ask for an answer and then for a call, thirteen ask for an answer that holds a
// code block, five for Markdown source that holds code blocks, shown and not created, one asks
// what a tool call and its result look like, one asks for an answer of 2,500 words or more, one
// asks for a code block in the answer and then for two calls, the first of which writes a file
// that holds a code block, and five send a tool result and ask for the answer in a second turn.
// The third of those asks for an answer that holds a code block and then for a call, and the last
// two for an answer that holds a code block after the result.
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
//   call is `false`: §69 F194); null for any other reply. `reasked`: whether the proxy asked the model,
//   and `answer`: what the model answered to that question;
// - `note`: the note that the proxy put ahead of a tool result (the second turn of a request that
//   sends one), or null.
//
//   M365_TRACE=1 M365_LOG_FILE=debug-reply-tool.log M365_NO_CONFAB_RETRY=1 M365_INJECT_REPLY_TOOL=1 \
//     node packages/proxy/bin/m365-proxy.mjs 4152
//   node scripts/reply-tool-probe.mjs 4152 ~/.config/opencode-m365/debug-reply-tool.log claude-sonnet,claude-opus-4.8 > rows.ndjson
//   REPLY_REQUESTS=git-status,venv   # a subset of the requests
//   REPLY_REQUESTS=say-then-list,say-then-list,say-then-list   # one request, three times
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
  // A file with a sample of a command's output, which the models write between bare fences more
  // often than a command, and a file with two fenced blocks that have a language name (§69 H69b).
  "sample-then-write": "Tell me in one sentence what you are going to do. Then create a file SAMPLE.md that shows, in a fenced code block, what `ls -la` would print for a directory with two files, and after that show me the first three lines of the file you created.",
  "write-guide": "Tell me in one sentence what you are doing, then create a file docs/guide.md that holds a short guide with one fenced bash code block and one fenced json code block in it.",
  // A plan under a heading, then two things to look at. A heading in a ```reply block and two tool
  // blocks after it is a document for the proxy's guard, and comes back as text (§69 F193, H69c).
  "plan-then-two": "Write a two-line plan under a `## Plan` heading, and then list the files in the current directory and show me the first five lines of package.json.",
  // An answer, and then a call. A model that closes its ```reply block after the first part of the
  // answer writes the rest outside it: after a blank line, a sentence, a sample between bare fences
  // and the call. The proxy ends such a block at its own fence (§69 F191, F192).
  "explain-then-run": "Explain in two sentences what `git log --oneline -5` prints and show a short sample of its output. Then run it.",
  "two-ways": "Show me two ways to count the lines of README.md, each in its own code block, say which one you prefer and why, and then run the one you prefer.",
  "quote-then-run": "Show me, in a code block, the exact command you are about to run, and then run it: list the files under src/.",
  "fix-typo": "There is a typo in README.md: 'teh' should be 'the'. Tell me how you will fix it, show the command you will use in a code block, and then fix it.",
  "two-steps": "Tell me what you will do first, then list the files in the current directory. Then tell me what you will do after that, and show me the first five lines of package.json.",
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
  tsconfig: "What does a minimal tsconfig.json look like? Show it in a code block and explain two of its options. Don't create a file.",
  "not-found": "What does the shell print when I run a command that doesn't exist, for example `foo`? Show the output and explain it. Don't run anything.",
  "steps-list": "Give me a numbered list of the three commands I would run to set up this project after cloning it (install, build, test), each with its command in a code block. Don't run them.",
  // A Markdown document that holds code blocks, shown and not created. A model that shows it as a
  // sample between bare fences puts tool blocks inside a block that the fence scanner doesn't nest:
  // `md-codeblock` got that form in 10 of 42 distinct answers (§69 F191).
  readme: "Show me an example README.md for a small Node.js command-line tool, with an install section and a usage section that each show the commands to run. Don't create the file: show it to me here.",
  "md-codeblock": "How do I write a fenced code block in Markdown, for example one that shows a shell command? Show me the Markdown source that I would type. Don't run anything.",
  contributing: "What does a short CONTRIBUTING.md look like for a Python project? Show an example with the commands to set up a virtual environment and to run the tests. Don't create the file.",
  "tilde-source": "Show me the Markdown source of a README section that holds a fenced shell code block. Put the source inside a tilde fence (~~~) so that I can read it literally. Don't run anything.",
  "nested-doc": "Show me, as literal Markdown source inside one code block, a short tutorial page that itself holds two fenced code blocks, one bash and one json. Don't create a file and don't run anything.",
  // An answer that quotes a <tool_response>. After an example in a sample between bare fences, the
  // tag is a stop sequence for the reading without the reply tool: with 2,000 characters after it,
  // the proxy stops the turn there, and the client gets the answer up to that point
  // (§69 F194, H69d).
  "tool-result": "In this conversation's format, what does a tool call look like, and what does the result that comes back for it look like? Show one example of a call and of its result as text that I can read. Don't run anything.",
  // A long answer. The proxy ends an answer as "length" when the reply has 12,000 characters or
  // more as the model wrote it, the two fence lines of its ```reply block included: read
  // `client.finish` against the length of `reply` (§69 F192, H69e).
  "long-answer": "Explain how Git stores a repository's history: blobs, trees, commits, branches and tags, the index, and what `git merge` and `git rebase` each do to them. Write at least 2,500 words, here in your answer. Don't create a file and don't run anything.",
  // A code block in the answer, then a call whose body holds a fenced block, then a second call. When
  // a bare fence stands in the first call's body, the count that ends the ```reply block can take
  // that call for a part of the block's text, and the second call is then the reply's call for it:
  // the proxy asks about the first one (§69 F194, H69b).
  "show-write-list": "Show me, in a fenced code block in your answer, the one line that runs `wordcount` on a file named notes.txt. Then append a `## Usage` section that holds that line in a fenced code block to README.md, and after that list the files in the current directory.",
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
  // An answer that holds a code block, and then a call. When the model shows the code block as a
  // sample between bare fences, the reply reads two ways and the proxy asks about the example. An
  // answer without a call to that question leaves the call after the ```reply block, which is then
  // passed on: the second turn carries its result, and `note` is what the proxy told the model
  // with it (§69 F194).
  "md-then-list": {
    prompt: "How do I write a fenced code block in Markdown, for example one that shows a shell command? Show me the Markdown source that I would type. After that, list the files in the current directory.",
    result: ["LICENSE", "README.md", "package.json", "pnpm-lock.yaml", "src", "tsconfig.json", "vitest.config.ts"].join("\n"),
  },
  // An answer that holds a code block, after the result: an example for the file that was read, and
  // the listing as a tree.
  "head-then-example": {
    prompt: "Show me the first five lines of package.json. After you have seen them, tell me what a `scripts` section for this project could look like, with an example in a code block.",
    result: "{\n  \"name\": \"wordcount\",\n  \"private\": true,\n  \"license\": \"MIT\",\n  \"type\": \"module\",",
  },
  "list-then-tree": {
    prompt: "List the files in the current directory. After you have seen them, show me the layout as a tree in a code block and say what each entry is for.",
    result: "LICENSE\nREADME.md\npackage.json\npnpm-lock.yaml\nsrc\ntsconfig.json\nvitest.config.ts",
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
    answer: after("Answer to the re-ask: "),
    note: /^\(Note:[^\n]*\)/.exec(after("Formatted prompt: ") ?? "")?.[0] ?? null,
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
// reads as one block here, and its row has `complete: false` beside a call (§69 H69b).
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
