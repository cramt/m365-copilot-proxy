# Experiments — a runnable catalog

Reusable experiments for this project. Each is a **hypothesis + an exact way to
run it + how to read the result**. This is the "press go" layer; the messy
thinking lives in [`hypotheses.md`](hypotheses.md), confirmed facts in
[`m365-copilot-api.md`](m365-copilot-api.md).

> **Science discipline (see `AGENTS.md`):** change ONE variable, give it a
> `--label`, record the number. Don't trust small differences at `n=1` — use
> `--repeat`. **Run comparative experiments on a RESTED account** — degradation
> (api doc §7) makes `Disengaged` look like a format/prompt failure and poisons
> A/Bs. Pace requests; if `Disengaged`/empty spikes across *fresh* conversations,
> stop until the throttle ends, about an hour after its first refused turn (hypotheses §24 F58).

## Setup

```sh
pnpm build && pnpm run proxy 4141          # one shell; add env flags per experiment
# probes: M365_NO_INTERACTIVE=1 CHROMIUM_PATH=$(which chromium) node scripts/<probe>.mjs
# bench:  node scripts/bench/run.mjs --base-url http://localhost:4141/v1 --model <id> --label <name>
```

Bench scorecards land in `scripts/bench/out/<label>-<ts>.json` — diff them.

### E-RUNTIME-ATTACHMENTS — Cowork/Code files (hypotheses §48 H48b)

- **Read-only discovery:** `node scripts/runtime-attachments-probe.mjs`.
  Prints route status and any exposed attachment/message schemas, never tokens or file listings.
- **Verify:** `node scripts/runtime-attachments-probe.mjs --verify --out=results.json`.
  Renders the PNG and PDF with Playwright's Chromium (`CHROMIUM_PATH` names another browser; on Windows
  an installed Chrome is used when it isn't set), uploads synthetic PNG, TXT, PDF, DOCX and XLSX
  files, then asks for random codes absent from the prompt. One turn on Cowork, a 30-second gap,
  then one on Code. Deletes both probe conversations; prints and optionally saves results.
  Exit 0 requires, on both backends, a run that ended `ok`, every code read, and the conversation
  deleted (a 2xx, or 404 for one already gone).
- **Auth:** the proxy's usual sign-in. On Windows, `M365_AUTH_MODE=wam` uses the Windows account broker
  instead (E-AUTH-WAM; in PowerShell, `$env:M365_AUTH_MODE = "wam"` first).
- **Cost:** discovery uses no chat turns; verification consumes Copilot credits (~77 total in the
  Nov 21 sample). Default model `gpt-6.2-sol-substrate`; `--model=ID` overrides it.

### E-AUTH-WAM — Native Windows broker (hypotheses §44)

- **Hypothesis:** WAM can satisfy token protection for the existing client and
  Sydney scopes when browser PKCE receives `530084`.
- **Run:** build, set `M365_AUTH_MODE=wam` and
  `M365_ENABLE_INTERACTIVE_APPROVAL=1`, then start the proxy as in
  [setup.md](setup.md#windows-token-protection-policies-native-broker). Select the
  work account in the Windows picker. Restart with `M365_NO_INTERACTIVE=1` to
  verify the broker can acquire silently.
- **Read:** authentication must return through the native broker, and an actual
  chat completion must work; `/health` or `/v1/models` alone is not evidence.
  `wam-account.json` stores only the selected account ID. Never print or copy tokens.
- **Cost:** token acquisition uses no chat turns; use one sequential completion
  to verify the service. No tenant-policy or browser-security changes.

---

## A. Tool-call compliance — the headline problem (baseline: 0/5, §8.12)

The model prose-hallucinates instead of emitting tool JSON. Goal: any config that
gets a non-zero `SOLVED` / tool-call rate. **Always diff against the magic baseline.**

### E-C0 — Re-baseline (run first, on a rested account)
- **Why:** the `0/5` was measured while degraded; confirm it holds when fresh.
- **Run:** `node scripts/bench/run.mjs --model m365-copilot --label baseline --repeat 2`
- **Read:** `SOLVED %` + outcome mix. If still ~0 with few disengages → the prose
  failure is real (not throttle). If disengages vanish but prose stays → confirms
  the two failure modes are independent.
- **Cost:** ~25–50 msgs.

### E-C1 — Fenced format vs JSON  ✅ RESOLVED (JSON deleted)
- **Hypothesis (H4):** the model emits ` ```bash `/` ```edit ` blocks far more readily
  than `{"tool":...}` JSON. **Confirmed and then some** — fenced is now the *only* format;
  the JSON format was removed (it scored 0/5 on real agentic tasks). See E-C1b for the win.
- Format per tool: fence info-string = tool name, scalar args as `key: value` header lines,
  one free-form body arg as the fence body, an `old`/`new` pair as an aider-style
  `SEARCH/REPLACE` diff. Code: `packages/core/src/fenced.ts`, wired via `tools.ts`/`agent.ts`.
- **Known weakness:** a `write_file` body that itself contains a ` ``` ` fence can't be
  carried unambiguously — but in practice the model routes file writes through ```` ```bash ````
  heredocs (shell-routing), which sidesteps it.

### E-C1b — Shell-routing ⭐ THE WIN (June 14, hypotheses F12)
- **Result:** fenced format + the proxy's shell-first framing turns 0/5 into real
  multi-turn agent loops (verified 9-tool-call `fix-bug` solve on a NEUTRAL harness
  prompt). The model won't "be an agent" but will write ```bash; the proxy routes
  that block to the harness's shell tool (any name) and executes it. **Shipped as the
  default** (no env flag — fenced + shell-routing is the only path).
- **Run (winning config):**
  ```sh
  pnpm build && pnpm run proxy 4141   # fenced + shell framing are the default
  node scripts/bench/run.mjs --model m365-copilot --label tier1-neutral --tasks fix-bug,count-lines
  ```
- **New bench knobs (this session):** `--system <file>` / `BENCH_SEED=ls|cat`; prompt
  hypotheses live in `scripts/bench/prompts/p*.txt` (p0 neutral … p8/p9 bash-elicitation).
- **Read:** any multi-turn ```bash loop ending in a verifier pass. **Cost:** ~10 msgs
  but **2 threads** — mind F13 thread-throttle; keep runs small and spaced.
- **Caveat:** fakeable create-tasks (count-lines, fizzbuzz) still hallucinate; unfakeable
  ones (fix-bug, find-needle, edit-config) solve. See hypotheses §9 "Remaining gap".

### E-C2 — Task-type sensitivity
- **Hypothesis:** fakeable tasks (fizzbuzz, count-lines) hallucinate success;
  unfakeable tasks (find-needle, fix-bug, edit-config) disengage. Compliance
  depends on whether the model *can* fake an answer.
- **Run:** `--tasks fizzbuzz,count-lines --label fakeable` vs
  `--tasks find-needle,fix-bug,edit-config --label unfakeable`.
- **Read:** outcome mix per group. Confirms the §8.12 pattern; tells us whether
  "force a tool" framing should target fakeable tasks specifically.
- **Cost:** ~15 msgs.

### E-C3 — Anti-hallucination framing
- **Hypothesis:** a system/agent prompt that asserts the model has *no* prior
  knowledge of the sandbox ("the filesystem is unknown to you; you MUST inspect it;
  any claim about a file's contents without a tool_response is a hard error")
  lowers prose-hallucination.
- **Build:** variant of `getAgentInstructions` (or pass via the harness system
  prompt in `scripts/bench/run.mjs` `SYSTEM`).
- **Run:** bench A/B.  **Read:** SOLVED + prose-count delta.  **Cost:** ~25 msgs.

### E-C4 — `tool_choice` enforcement
- **Hypothesis:** sending `tool_choice:"required"` raises tool-call rate on
  actionable tasks (vs the false-bash foot-gun the docs found on prose questions —
  F3 — which the bench's tasks avoid, since all are actionable).
- **Run:** the bench always sends tools; add a flag to set `tool_choice` in the
  request, A/B.  **Read:** SOLVED delta.  **Cost:** ~25 msgs.

### E-C5 — Model comparison (agent path)
- **Hypothesis:** `gpt-5.5` (or another `*_Chat` tone) complies better than `magic` on the
  agent path. (Claude is **not** testable here — the agent forces GPT / disengages,
  §5; it's plain-chat only.)
- **Run:** `--model m365-copilot --label magic` vs `--model gpt-5.5 --label gpt55`
  vs `--model gpt-5.4-quick --label gpt54chat`. (Not `quick`: it now aliases `gpt-5.5`,
  so it would repeat the second arm — hypotheses §19.)
- **Read:** SOLVED per model.  **Cost:** ~25 msgs/model.

---

## B. Throttle / degradation (api doc §7)

### E-T1 — Characterise the throttle  (`scripts/throttle-probe.mjs`)
- **Hypothesis (H8.20):** account degradation is request-rate (RPM) driven with a
  recovery window — staying under some RPM avoids it.
- **Run:** `M365_NO_INTERACTIVE=1 CHROMIUM_PATH=$(which chromium) node scripts/throttle-probe.mjs --rpm 30 --max 25 --recover`
  Sweep `--rpm 10 / 30 / 60 / 120`.
- **Read:** request index where `Disengaged`/empty onset begins per RPM, and the
  recovery delay. Output → a safe client-side pacing config (requests/min the proxy
  should self-limit to).
- **Cost:** up to `--max` msgs/run (bursty by design).

### E-T2 — Is degradation grounding-path dependent?
- **Hypothesis (H8.8):** tenant-graph-grounded turns degrade sooner than ungrounded
  ones. (Pairs with E-O1's search toggle.)
- **Run:** throttle-probe with `plugins:[]` vs default Bing; compare onset.
- **Cost:** bursty.

### E-T3 — Does a fresh login clear throttle, or is it just idle time?  (`scripts/throttle-recovery-ab.mjs`)
- **Hypothesis (H-R1, §11):** re-auth does NOT clear thread-rate throttle (it's
  `oid`-keyed); F13's "fresh login recovered it" was confounded by ~4 min of rest.
  If true, auto-reauth is pure downside — it carries all the F25 login-fingerprint
  flag-risk for zero throttle benefit.
- **Run (needs a DEGRADED account):**
  `CHROMIUM_PATH=$(which chromium) node scripts/throttle-recovery-ab.mjs --rounds=12 --gap=45`
  Add `--induce=20` to force degradation first (burns ~20 threads). Within-episode
  two-token control: OLD (cache) vs NEW (fresh login), same `oid`, alternated probes.
- **Read:** the printed `verdict` — `H-R1_CONFIRMED_TOKEN_IRRELEVANT` (both recover
  together) vs `H-R1_REJECTED_TOKEN_IS_LEVER` (NEW recovers ≥2 rounds earlier).
- **Cost:** ~2 threads/round + one full login. Refuses to run on a rested account.

---

## C. License-free capability unlocks (optionsSets — §8.1)

All run with `scripts/_probe-chat.mjs` overrides; no license needed.

### E-O1 — Web-search toggle (H8.9)
- **Run:** a probe sending `plugins:[]` + `optionsSets:["nosearchall"]` vs default;
  same fresh-fact question.  **Read:** `InternalSearchQuery` frames + latency only
  in the search-on arm.  **Cost:** ~4 msgs.

### E-O2 — Memory / custom-instructions (H8.14)
- **Run:** `optionsSets:["add_custom_instructions","update_memory_plugin",
  "enable_inferred_memory_read"]`; turn 1 plant a code word, NEW conversation ask
  for it.  **Read:** recalled across conversations vs not.  **Cost:** ~3 msgs.

### E-O3 — Image input (H8.10)
- **Run:** POST a PNG to the substrate `UploadFile` endpoint (see PyRIT), attach
  `messageAnnotations`, ask "what's in this image?".  **Read:** pixel-level vision
  vs filename echo.  **Cost:** ~3 msgs.  **Needs:** the upload-flow probe.

### E-O4 — Code interpreter regression (already wired)
- **Run:** `node scripts/code-interpreter-probe.mjs` — SHA-256 oracle.
- **Read:** correct digest = real Python.  **Cost:** 1 msg. Use as a smoke test
  that the agent-less optionsSets path still works after changes.

---

## D. Limits / regression (confirmed once — re-run to catch M365 changes)

### E-L1 — Input ceiling / retrieval depth (F9/F10)
- **Run:** `node scripts/input-size-bisect.mjs` ; `code-interp-egress`-style needle
  tests.  **Read:** still ≥500k-token accept, dispersed-fact recall, benign size
  never disengages.  **Cost:** ~6 msgs.

### E-L2 — Output ceiling (F9)
- **Run:** essay word-target probe (output-ceiling-probe is integer-only; use an
  incompressible task).  **Read:** still wraps ~3k tokens.  **Cost:** ~2 msgs.

### E-L3 — Disengaged tool-count threshold (F6)
- **Hypothesis:** find the tool-count at which a *clean* (non-jailbreak) tool block
  disengages. Note: §8.12 showed tool *count* doesn't change the 0-compliance, but
  the disengage threshold is a separate axis.
- **Run:** `frame-dump-probe.mjs --many-tools` style, escalating tool count, watch
  `dea_violation` + `messageType`.  **Cost:** ~1 msg/step.

### E-METER — are StreamHub `Claude_Auto` turns still not charged to Opus's budget? (§62 F173)
- **Hypothesis:** over StreamHub a `Claude_Opus` turn lowers `ClaudeOpusQueryDaily` and
  `ClaudeOpusQuery75` by 1 and a `Claude_Auto` turn lowers neither. `claude-auto` relies on the second
  half.
- **Run** (premium account, inside `nix develop`): start the proxy with `M365_TRANSPORT=streamhub`, so
  that it sends `claude-opus` over StreamHub too, under `officeweb`, where F173's `Claude_Opus` turn was
  charged as well (`claude-auto` always goes over StreamHub, under the paid scenario):
  ```sh
  M365_TRANSPORT=streamhub pnpm run proxy 4141
  ```
  Then, one step at a time and 45 s or more apart: `node scripts/metering.mjs`, a `claude-opus` request,
  `node scripts/metering.mjs`, a `claude-auto` request, `node scripts/metering.mjs`, another `claude-auto`
  request, `node scripts/metering.mjs`. A request, here for `claude-auto`:
  ```sh
  curl -s localhost:4141/v1/chat/completions -H content-type:application/json \
    -d '{"model":"claude-auto","messages":[{"role":"user","content":"Reply with exactly the single word: pong"}]}'
  ```
  `metering.mjs` reads the allowances with a Chathub paid-scenario turn that no model answers and that
  lowers no budget (`Grok_Auto`, hypotheses §78 F237); StreamHub reports none.
- **Read:** `ClaudeOpusQueryDaily` and `ClaudeOpusQuery75`, each reading against the one before. After the
  `claude-opus` request both must be 1 lower (the control: it shows that the readings include StreamHub
  turns). After a `claude-auto` request both should be unchanged. If either is lower after a
  `claude-auto` request, M365 now charges those turns to Opus's budget: take `claude-auto` out of
  `STREAMHUB_MODELS` and say so in the docs.
- **Cost:** 7 turns, one of them from Opus's 40-a-day budget (three if `Claude_Auto` turns are charged too).
- **Last run:** 2026-11-28 (hypotheses §65): the control 1 lower, both `claude-auto` requests 0.

### E-SOL56 — do the picker's "GPT-5.6 Sol" labels need a tone of their own? (H-SOL56)
- **Answered 2026-11-23 (hypotheses §63 F179): no.** The web client's selector data gives the two items the
  `id`s `Gpt_5_6_Chat` and `Gpt_5_6_Reasoning`. The recipe below stays for a later label that matches no tone.
- **Hypothesis:** the reported "GPT-5.6 Sol" labels use the existing `Gpt_5_6_Chat` /
  `Gpt_5_6_Reasoning` tones, not a new `*_Sol_*` tone.
- **Inspect offline:** `env -u M365_TRANSPORT node scripts/tone-probe.mjs --only=Gpt_56_Sol_Chat --included --dry-run`.
  This prints one selected included-scenario cell without signing in. Change the exact tone to inspect
  another cell. Do not run a full sweep: it includes priority-metered and credit-billed Astra and
  Fable cells. Even an included or unknown tone may incur charges; billing and routing can change.
- **Only after explicit spending approval**, and checking current billing, remove `--dry-run` to run
  that one cell. Each invocation starts a conversation; manually stop on throttling or unexpected
  charges. The script has no throttle-stop and its 1.5-second spacing is not a safe sweep cadence.
  Space separately approved runs generously; do not automate a sequence.
- **Read:** `REJECTED` is a validator error, `REGISTERED_BUT_DEAD` a BotConnection deflection,
  `UNLICENSED` a refusal by licence, and `LIVE` only says a model answered, not which one. Settle
  the labels against the web client's own picker data, not a self-ID (§27 H27a).
- **Cost:** zero messages for the dry run; one message per live cell after explicit approval. Each
  live cell starts a fresh conversation, which counts toward the thread-rate throttle (F13).

### E-REASK — what does the model answer when the proxy asks again about a block it couldn't read? (§68 F190)
- **Hypothesis:** asked about a document's example (`unreadableCallPrompt`, the unreadable-call re-ask of
  §51 F152), the model answers with no call, and its answer replies to the note, not to the user. The
  handler then passes on the first reply (#172), so the re-ask costs a turn, and the client receives what
  it would have received without it.
- **Run** (inside `nix develop`): start the proxy with `M365_DEBUG=1 M365_LOG_FILE=<absolute path>
  M365_NO_CONFAB_RETRY=1 M365_AVOID_THROTTLING=1`, then:
  ```sh
  node scripts/reask-probe.mjs 4141 <absolute path> claude-auto,gpt-5.5-think-deeper 2 > echo.ndjson
  REASK_MODE=transcript node scripts/reask-probe.mjs 4141 <absolute path> claude-sonnet 3 > transcript.ndjson
  ```
  The requests are pi's (its system prompt and four tools). `echo` asks the model to send a document back
  as it is, which is the real two-turn path when the model does; `transcript` puts the document in the
  history as the model's own reply and the note as the next user message, for models that close the
  fences when they echo (`claude-sonnet`, 9 of 9 on Nov 30).
- **Read:** per row, `reasked`, `answerHasCall` and the answer: `answer` (the debug log's "Answer to the
  re-ask" line) in echo mode, `client.content` or `client.calls` in transcript mode. An answer without a
  call that a user could read in place of the first reply (the document, with no words to the note) would
  be a reason to pass such answers on. In echo mode `reasked=false` means the model changed the document:
  it closed the fences, or dropped the outer block, and the example then runs as a call (`client.calls`).
  `client.reasoning` is the chain of thought the client received and `answerThought` the one the debug log
  holds for the answer's turn: after an answer without a call, none of the second is in the first. `tone`,
  `scenario`, `transport` and `toolAgent` are the route of the request's first turn, from the debug log.
- **Cost:** echo 1–2 turns per request, transcript 1. Each request opens a new conversation.
- **Last run:** 2026-11-30; echo mode on `claude-auto` and `gpt-5.5-think-deeper` again on 2026-12-01
  (hypotheses §68).

### E-REPLY — how do the models write an answer with the synthetic `reply` tool, and does the client get all of it? (§69 F191, F194, H69b to H69e)
- **Hypothesis:** with `M365_INJECT_REPLY_TOOL=1`, a model that uses the tool writes its prose answer in a
  ```` ```reply ```` block, with the answer's code blocks inside it, and the client receives the block's
  text from its first line to its last, whichever fences the block holds, and no call for a block inside it.
- **Run** (inside `nix develop`): start the proxy with `M365_TRACE=1 M365_LOG_FILE=debug-reply-tool.log
  M365_NO_CONFAB_RETRY=1 M365_INJECT_REPLY_TOOL=1 M365_AVOID_THROTTLING=1`, then:
  ```sh
  node scripts/reply-tool-probe.mjs 4141 ~/.config/opencode-m365/debug-reply-tool.log claude-sonnet,claude-opus-4.8 > rows.ndjson
  REPLY_REQUESTS=git-status,venv node scripts/reply-tool-probe.mjs 4141 ~/.config/opencode-m365/debug-reply-tool.log gpt-5.5-think-deeper
  REPLY_REQUESTS=md-codeblock,md-codeblock,md-codeblock node scripts/reply-tool-probe.mjs 4141 ~/.config/opencode-m365/debug-reply-tool.log claude-sonnet
  ```
  The requests are pi's (its system prompt and four tools): three for one or two sentences, two for a call,
  four for a sentence and then a call (`say-then-list`, and `say-then-write`, `sample-then-write` and
  `write-guide`, whose calls write a file that holds a code block), one for a plan under a heading and then
  two things to look at (`plan-then-two`), five for an answer and then a call (`explain-then-run`,
  `two-ways`, `quote-then-run`, `fix-typo`, `two-steps`), thirteen for an answer that holds a code block,
  five for Markdown source that holds code blocks, shown and not created (`readme`, `md-codeblock`,
  `contributing`, `tilde-source`, `nested-doc`), one for what a tool call and its result look like
  (`tool-result`), one for an answer of 2,500 words or more (`long-answer`), one for a code block in the
  answer and then two calls, the first of which writes a file that holds a code block (`show-write-list`),
  and five that send a tool result and ask for the answer in a second turn: the third of them after a
  request for an answer that holds a code block and then for a call (`md-then-list`), and the last two for
  an answer that holds a code block (`head-then-example`, `list-then-tree`). `REPLY_REQUESTS` names a
  subset, and a request named more than once is sent that many times, each time in a new conversation.
  `M365_TRACE=1` keeps each reply whole in the debug log, which otherwise holds its first 1,000 characters.
- **Read:** per row, `form` (whether the reply opens with a ```` ```reply ```` block, whether the block has
  its closing fence, counted as the proxy counts the fences, and how each block inside it opens: a language
  name, or `bare`), `complete` (for a reply that is one ```` ```reply ```` block: the client's text is the
  block's text, and the client got no call; null for a reply with anything after its block), `reasked`,
  `answer` (what the model answered to a question of the proxy's) and `note` (the note that the proxy put
  ahead of a tool result in a second turn). `complete=false` is an answer that the client didn't get: text
  that didn't reach it, or an example from the answer that reached it as a call. `reasked=true` on a reply
  that opens with a ```` ```reply ```` block is a reply that read two ways (F194): the proxy asked whether a
  tool block was a call, the request took 2 upstream turns, and `complete` says whether the client still got
  the whole answer. That is expected for an answer with `bare` and then a tool's name in
  `form.blocksInside`, and for one with `form.closed=false`. A model whose prose answers have
  `form.replyBlock=false` doesn't use the tool. For H69b, look at the first-turn rows of the requests for a
  call after a sentence, a plan or an answer (`say-then-list`, `say-then-write`, `sample-then-write`,
  `write-guide`, `plan-then-two`, `explain-then-run`, `two-ways`, `quote-then-run`, `fix-typo`, `two-steps`,
  `md-then-list` and `show-write-list`) that have a call in `reply`: `reasked=true` is a call that the proxy
  had to ask about, and when the model answered that question without a call, the second turn's `note` for
  `md-then-list` starts with "the tool block that the last note asked about was not run". For F192's rule,
  look at the rows of those requests whose `reply` has text between its block and its call: `client.content`
  is the last part of that text, without the lines of a sample. For H69c, look at the `plan-then-two`,
  `readme` and `contributing` rows whose `reply` has a heading in a ```` ```reply ```` block and two or more
  tool blocks outside the blocks: that reply is a document for the guard, and its row has text and no call
  for the client. For H69d, look at the `tool-result` rows whose `reply` holds a `<tool_response`:
  `complete=false` with `reasked=true` is an answer whose turn the proxy stopped 2,000 characters after the
  tag. For H69e, read `client.finish` of the `long-answer` rows against the length of `reply`: the proxy
  ends an answer as `length` when the reply has 12,000 characters or more as the model wrote it, its
  ```` ```reply ```` block's fence lines included.
- **Cost:** 1 turn per request, 2 for each of the five requests that send a tool result, and 1 more for a
  reply that the proxy asks about: 46 turns or more per model for all 41 requests. Each request opens a new
  conversation.
- **Last run:** 2026-12-14 for ten of the requests and 2026-12-13 for sixteen more, the others on 2026-12-12
  and before (hypotheses §69 F191).

### E-THINK — does a tone's `thinkingLevel` change how it reasons? (§73 F211, F212, F221, H73a)
- **Hypothesis:** for a tone whose selector item lists `thinkingLevels` (`chathub-tones.mjs --save`, then the
  item's `thinkingLevels`), a turn at `max` reasons longer than one at `low` and gets a hard problem right more
  often, on the route the proxy sends it on.
- **Run** (an account the selector offers the tone to), one level per turn, interleaved:
  ```sh
  node scripts/thinking-level-probe.mjs --tone Gpt_63_Astra_Reasoning --levels max,low,max,low \
    --transport streamhub --gap 45 --save
  ```
  The default prompt is F211's counting problem (1,172,272); `--prompt "…"` takes another, one not in the
  training data with a known answer. `--transport chathub --scenario OfficeWebPaidCopilot --license-type
  Premium` tries the paid scenario; without `--scenario`, Chathub turns go under the included one. Read the
  account first: GPT-6.3 Astra reasoned only on an account billed in credits (F221), whose metering map
  (`node scripts/metering.mjs`) has `GPT63AstraQuery*` keys.
- **Read:** first-text time and answer per level, and `progress`: "Coding and executing" is the model's own
  sandbox, which can solve a problem fast at any level. A problem from a public contest shows nothing (F211).
  Asking the model for its level doesn't read it out either: to "Respond with only your reasoning effort
  level" GPT-6.3 Astra on the paid scenario said "I can't share that internal setting." at `max` and `low` and
  "Medium" with none, and Fable on the included scenario "Low" at `max` and `low` (Dec 16, n=1 each).
- **Cost:** one turn per level, each a new conversation; credit-billed models charge more at higher levels.
- **Last run:** 2026-12-15, `Gpt_63_Astra_Reasoning` (hypotheses §73).

### E-NEEDLE — how much does one turn read, and how much does a conversation keep? (§47 F128, §73 F213)
- **Hypothesis:** a model reads a message up to its window whole: three codes at 1%, 50% and 99% of log
  filler all come back.
- **Run:** `node scripts/context-needle-probe.mjs --tone <tone> --sizes 780000,900000 --save`, one size per
  turn; then double the size while every code comes back, and halve the gap once one doesn't. `--transport
  chathub --scenario OfficeWebPaidCopilot --license-type Premium` measures the paid scenario's model, which
  the proxy sends `gpt-6.3-astra` to. Count the saved
  prompts' tokens (`scripts/context-needle-out/`) with tiktoken's `o200k_base`. For what a conversation keeps,
  send the same prompt through the proxy as one user message (parts) and as an opening followed by a question.
- **Read:** codes found, `result`, and time. A turn past the window may end in a refusal, in M365's canned
  "Sorry…", or in nothing at all (F213's 3.4M).
- **Cost:** one long turn per size; on a credit-billed model, a costly one.
- **Last run:** 2026-12-15, `Gpt_63_Astra_Reasoning` (hypotheses §73 F213).

### E-OFFICE — what answers an entry of an Office app's Copilot agent, what its turns count on, how much it reads (§78, §82, §85)
- **Hypothesis:** an entry of the pane's model picker reaches a model of its own when its answers differ
  from those of an ID the agent doesn't know (the agent answers any ID), and each of its turns takes one
  unit of the allowance that the app's model contract names for it.
- **Run** (`pnpm build` first), one cell at a time:
  ```sh
  node scripts/office-agent-probe.mjs --contract claude-opus-5.5     # the entries' counts; no turn
  node scripts/office-agent-probe.mjs --ask events --repeat 3 --chat-mode on claude-opus-5.5 NotAModel123
  node scripts/office-agent-probe.mjs --ask recall --repeat 3 --chat-mode on claude-opus-5.5 NotAModel123
  node scripts/office-agent-probe.mjs --contract claude-opus-5.5     # the counts again
  node scripts/office-agent-probe.mjs --needle 1600000,1700000 auto  # how long a turn is read: the second failed on a premium account
  node scripts/office-agent-probe.mjs --needle 1700000,1800000 --chat-mode on auto  # in the Chat mode: the same
  node scripts/office-agent-probe.mjs --fill 3x500000,4x100000 --chat-mode on auto  # what a conversation keeps
  node scripts/office-agent-probe.mjs --ask primes --effort none,low,max gpt-6.1-sol
  node scripts/office-agent-probe.mjs --app excel --contract claude-opus-5  # Excel's counts; no turn
  node scripts/office-agent-probe.mjs --app excel --ask recall claude-sonnet-5.5 auto NotAModel123
  node scripts/office-agent-probe.mjs --app ppt --ask pong claude-opus-5.5 Opus56 NotAModel123  # which ID serves each
  node scripts/office-agent-probe.mjs --app ppt --ask primes --effort none,low,max auto         # the level that each ran at
  node scripts/office-agent-probe.mjs --app ppt --pause 3600 --prompt "Remember the note: K7. Reply: stored" --then "Which note?" auto
  ```
  A model is one of the proxy's names (`/v1/models`, with or without the suffix) or any ID to send as the
  turn's `selectedModel`. `--chat-mode on|off` sends every turn in the pane's Chat mode or without it;
  without the option each model goes as the proxy sends it, so `claude-opus-5.5` and the made-up ID go in
  different modes. `--flight <name>:<value>` sends a session flight with another value, `--field <json>`
  adds fields to the chat signal, `--then <text>` sends a second turn in the conversation, `--resume <id>`
  sends into a conversation that exists, whose chat then stays in Copilot history, and `--history` lists the
  app's chats there, the user's own among them. `--contract` asks about the picker's entries, and about each
  model named besides. `node scripts/metering.mjs` prints what the model contracts of the Office apps' agents
  say of each allowance that the proxy has a model ID for, and reads Word's allowances from Chathub too (the
  `…Word` keys), with a turn that the throttle counts; with `--contracts-only` it sends none. `--app excel`
  asks Excel's agent with the same options: its models are sent without the Chat mode unless `--chat-mode on`
  is given, a made-up ID is the control as for Word, and its allowances are in no map, so only the contract
  shows them (§82 F250). `--app ppt` asks PowerPoint's agent, whose turns name the ID as `agentModelType` and
  whose server names the ID that it serves a turn with and the level that the turn ran at: a turn's printed
  lines have both once the server has named them (`served as PowerPoint/Sonnet55@medium`), and how many
  outputs of each kind came. That agent keeps a conversation in the session it began in, so
  `--pause <seconds>` between a cell's turns, which keeps the session's connection open for at least that
  long, measures how long the agent keeps a conversation (§85 F262). `--resume` doesn't bring a conversation
  back on this agent: a turn on another session had nothing of the conversation that it named.
- **Read:** per turn the result, the time from its signal to the first text and to the end, the number of
  deltas that the text came in and the reasoning's length; the counts from `--contract` before and after, or
  from `metering.mjs`. A reply in the made-up ID's words says nothing about the entry; a dated question that
  the made-up ID can't answer and the entry can does. `events` lets a model write `unknown`, so its counts
  also show how ready the model is to answer, which differs between the two modes: compare turns of one
  mode. `recall` asks for a best recollection in its place; models guess the second to the fourth answer
  right, and some of them the fifth (the Champions League final of May 2026), so the sixth (the NBA finals
  of June) is the one that separates them.
- **Cost:** one turn per cell and per `--then`, and for `--fill` one per log and one for the question, each,
  on a premium account, a unit of the entry's daily and weekly allowance when the entry is metered (Word's
  Opus 5.5 40 a day, Sonnet 5.5 80, GPT-6.2 Sol 40, Opus 5 and Opus 4.8 together 40). `auto`, `gpt-6.1-sol`,
  `gpt-5.6` and `gpt-5.5` counted on none, and on a non-premium account no entry did (F241). On Excel's agent
  Sonnet 5.5 has 80 a day, Opus 5.5, GPT-6.2 Sol and `gpt-6.1-sol` 40 each, and `claude-opus-5` shares 40 with
  `Opus45` to `Opus48`; `auto`, `gpt-5.6` and `gpt-5.5` counted on none (§82 F250). Every turn of Word's
  agent counts towards the account's throttle, with the turns of the `chat` backend (F238), and the turn
  budget counts the other agents' turns in the same way (no throttle on those has been seen). `--contract`
  sends no turn, and the throttle didn't count the asks of Word's contract (F239). With
  `M365_AVOID_THROTTLING=1` each turn waits for the turn budget, and a run stops at its first throttled turn
  (exit 75). A turn of Word's agent that is left running takes its unit when it ends (F229), so read the
  counts again later after a turn that got no reply. The chats that a run opened are deleted from Copilot
  history after each cell unless `--keep` is given. With a `--pause` of more than 5 s a conversation's chat is
  deleted during the pause, 5 s after the turn before it, and the cell's next turn goes into a conversation
  without a chat. On PowerPoint's agent the contract names 80 turns a day for Sonnet 5.5 and 40 for Opus 5.5
  on a premium account, and 15 answered turns on each moved neither count (§85 F265).
- **Last run:** 2026-12-29 on Word's agent (one needle turn of 3.0M characters, §85 F267; before that
  2026-12-26, hypotheses §78), 2026-12-28 on Excel's agent (§82), 2026-12-29 on PowerPoint's agent (§85).

### E-CONCURRENT — does one proxy answer clients on the `chat` backend and on the Office apps' agents at once, and how many? (§83 F257, §85 F262, §86)
- **Hypothesis:** each conversation has a session and a connection of its own, so requests on several
  backends, and several conversations on one, don't wait for each other and don't get each other's replies.
- **Before a run:** this experiment begins several conversations at the same moment, where operating
  principle 1 of `AGENTS.md` has experiments run one conversation at a time: it measures what the proxy and
  M365 do then. Run one command at a time, against a proxy started with `M365_AVOID_THROTTLING=1`: the runs of
  F257 were made in that way, and no turn of them was refused by a throttle.
- **Run:** start one proxy with every backend on, which is the default, and with `M365_AVOID_THROTTLING=1`
  and `M365_DEBUG=1` set, then send it the requests of three clients at once, then those of four clients with
  both of the `chat` backend's transports among them, and then those of six clients:
  ```bash
  node scripts/concurrent-turns.mjs --port 4141 gpt-5.5 "auto(word)" "auto(excel)"
  node scripts/concurrent-turns.mjs --port 4141 gpt-5.5 claude-auto "auto(word)" "auto(excel)"
  node scripts/concurrent-turns.mjs --port 4141 gpt-5.5 "auto(word)" "auto(excel)" gpt-5.5 "auto(word)" "auto(excel)"
  ```
  `claude-auto` goes over StreamHub in every proxy, and `gpt-5.5` over Chathub unless the proxy was started
  with `M365_TRANSPORT=streamhub`, which sends every model of the `chat` backend over StreamHub. The second
  command needs a premium account: M365 refuses a non-premium one `claude-auto`. For real clients, start three
  runs of `scripts/harness-check.mjs` together, each with `--tasks=fix-bug --shim=false`,
  `--gateway=http://127.0.0.1:4141` and its own `--harness`, `--model` and `--out`; the proxy of F257's run
  had `M365_HARNESS_PROMPT=lean`. For PowerPoint's agent, whose conversations each keep a session, name a
  `(ppt)` model twice: `node scripts/concurrent-turns.mjs --port 4141 --rounds 2 "gpt-6.2-sol(ppt)"
  "gpt-6.2-sol(ppt)"` (§85 F262).
- **How many at once (§86):** name the number of clients on a model with `<model>*<n>`, run two rounds in
  which all clients send at the same moment, leave out the round in which they send one after another, and
  have the script read the proxy's log. One such command is a stage:
  ```bash
  node scripts/concurrent-turns.mjs --port 4141 --rounds 2 --no-sequential \
    --log ~/.config/opencode-m365/debug.log "gpt-5.5*8" "auto(word)*3" "auto(excel)*3" "gpt-6.2-sol(ppt)*2"
  ```
  In the first round every client sends its conversation's first request at the same moment, and in the
  second its next one. Before a stage, `node scripts/bench/turn-budget.mjs status --need <n>` has to say
  `a task may start`, with the stage's turns as `<n>`, which is 32 for the command above: the proxy delays
  the requests that the turn budget doesn't allow yet, for up to 15 minutes (one that would wait longer gets
  an error), and the turns then don't begin together. The budget is a model of the account's throttle as a
  bucket of 100 turns that gains 1.6 a minute, and it keeps 20 as a reserve: a full bucket allows 80 turns
  at one moment, so a stage of more than 40 clients has one round. During a stage no other client may use
  the proxy, and no other proxy may write to its log file: the script counts every turn that the file gets.
  Double the numbers from stage to stage, run one stage at a time over all accounts, and stop at the first
  turn that M365 refuses. A non-premium account's turns on `gpt-5.5` also count on its allowance of the day,
  and the turns of the three agents don't (§86 F272).
- **Read:** each round's time against the time of the last round, in which the clients send one after another,
  and the count of right replies: a reply is the running total of its own conversation, so one from another
  conversation or without the history is wrong. A round at once takes as long as its longest request whatever
  the proxy does, and as long as the last round when each request waits for the turn before it. In the proxy's
  log, the times of the lines `Chat turn`, `Word turn`, `Excel turn` and `PowerPoint turn` of a round overlap,
  each from its start to its `ended` line or to its conversation's next line, and the `Routing:` line after a
  `Chat turn` line names that turn's transport. `harness-check.mjs` takes the turns, threads and Disengaged
  turns that it prints from all that the proxy's log got during its run: the turns and threads of the `chat`
  backend alone, and the Disengaged turns of every backend. So with three runs at once take from it whether a
  task was solved and how long that took, and count each client's turns by their lines in the proxy's log.
  With `--log`, `concurrent-turns.mjs` reads those lines itself: for each round at once it prints within how
  long the proxy began the turns, how many turns ran at one moment and for how long all of them did, and
  each turn that the log has with another status than `Success`. A turn of the `chat` backend counts there
  from its `Routing:` line to its `Turn <n> ended` line, which the proxy writes at the frame or the event
  that ends the turn. Where the log has no such line, as with a proxy that doesn't write it yet, the script
  counts each `chat` turn to the close of its socket (`WS closed`), and says so once the log has such a
  close. The close came 0.02 to 0.57 s after the turn's last frame, and 30 s after it for 2 of 259 sockets
  (§86 F273), so the count of turns at one moment and the time for which all ran can then be too high.
- **Cost:** one turn for each client in each round, which is 4 turns a client with the default 3 rounds and
  the round one after another, and 3 turns for each real client in F257's run; `auto(word)`, `auto(excel)`
  and `gpt-6.2-sol(ppt)` count on no allowance.
- **Last run:** 2027-01-01 and 02, the stages of §86: up to 32 clients on `gpt-5.5` with 32 on the three
  agents on a premium account and 30 with 32 on a non-premium account, every reply right and no turn
  refused; for two conversations of the stage of 30 and 32 the proxy opened a second session.

### E-HISTORY — what does the account's Copilot history hold, and what does deleting a chat do? (§83 F258)
- **Run:** `node scripts/delete-conversations.mjs --dry-run` reads the history and deletes nothing: the
  conversations of M365 Copilot Chat (temporary ones too), the chats of the three Office apps' agents, and how
  many chats of other clients it would leave. No option selects only what a test made: `--since <the time
  before the test>` takes every conversation that the history dates from that time on, whoever opened it.
  Those are the conversations of the test, those of any other proxy on the account, and those that the user
  had in the Copilot app, on the web or in an app's pane, also when they were opened before that time and
  answered after it. `--since <that time> --dry-run` counts what it would take, by surface. Delete with that
  `--since` only when nothing else has used the account from that time on and the counts are those of the
  test's own conversations, and without `--yes`, so that the script asks first.
- **Read:** the counts by surface before and after. For "does a conversation continue after its chat is
  deleted": two conversations on one proxy that was started with `M365_DEBUG=1`, the chat of the second
  deleted between their turns, then the second turn of each. For the deletion pass
  `--only chat --since <a time between the two first turns>`, on an account that nothing else uses meanwhile,
  once `--dry-run` with the same options has counted one conversation. For the one that the server no longer
  has, the proxy's log says that M365 has lost the conversation's history, and its `Throttle:` line reads
  `1/600 messages` where the line of the other conversation reads 2.
- **Cost:** the script sends no turn, and the test of a deleted chat takes 5 on the `chat` backend. With
  `--since` and without it, it deletes the user's own conversations too, and a deletion can't be undone:
  delete only on an account whose owner asked for it.

---

## E. Claude Sonnet 5 (paid scenario — §21)

Sonnet 5 is the `Claude_Sonnet_5` tone since 2026-10-06; `Claude_Sonnet` on the paid scenario is now
Sonnet 5.5, which has the same sandbox and a metered budget (80/day) — §26.

### E-S1 — What gates Sonnet 5's own sandbox tools? (F36)
- **Hypothesis:** some client-side field turns `bash_tool`/`create_file` off. Falsified so far for
  optionsSets, plugins, variants and `allowedMessageTypes`; next candidates: `gptDefinitions`,
  `clientOverrides.capabilities`, a different `clientInfo.clientPlatform`.
- **Run:** `node scripts/sonnet5-native-tools-probe.mjs pwd-proxy,pwd-none,pwd-bare,pwd-noprogress`
  (add a cell per candidate; `TONE=Claude_Sonnet` probes Sonnet 5.5 and spends its budget). **Read:** `native tool calls: N` and whether the reply says
  `/home/claude`. **Cost:** 1 fresh thread per cell — needs a paid seat.

### E-S2 — Framing sweep for Sonnet 5 (F37, F43)
- **Done:** `relay_inline` (the relay note inside the first `<user>` block) is falsified: 1/20 vs
  relay's 9/10 in the same session (F43). The variant was removed; F43 gives its prompt layout.
- **Hypothesis under test next (H-opening):** Sonnet 5 settles provenance from how the real message
  opens. Needs two single-change variants registered in `fenced.ts`: (a) relay with the harness
  block moved first, note still untagged; (b) the `<user>`-tagged note + task first, harness block
  after. Predicted: (a) fails like relay_inline, (b) works like relay.
- **Run:** `ARMS="<a> default <b> <a>" TAG=s5c bash scripts/bench/sonnet5-sweep.sh` (it starts
  a proxy per arm), alternating so each variant has a concurrent relay control.
  (`scripts/bench/phase-sweep.sh` now does the proxy and archiving too, and
  `scripts/bench/analyze-arms.mjs` reads the result back; see scripts/bench/README.md.)
  **Read:** SOLVED per arm, then `ChainOfThoughtSummary` frames in the archived
  `~/.config/opencode-m365/s5-sweep/<tag>-<n>-<arm>-frames` for *why* each miss refused.
  **Cost:** ~12 fresh threads per arm; ~190 threads in one day tripped `PerUserThrottled` (F40),
  so run at most ~8 arms per account per day.

---

## Adding an experiment

1. State the hypothesis + falsification criterion in `hypotheses.md`.
2. Add a runnable recipe here (commands + readout + cost).
3. Reuse `scripts/_probe-chat.mjs` (qualitative) or `scripts/bench/` (quantitative).
4. Record the result back in `hypotheses.md` with sample size + evidence pointer.
