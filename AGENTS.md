# AGENTS.md

Guidance for AI agents (and humans) working in this repo.

## What this is

`m365-copilot-proxy` wraps Microsoft 365 Copilot's undocumented SignalR/WebSocket
API in an **OpenAI-compatible** interface so OpenAI-compatible coding agents (notably
[pi](https://pi.dev/)) can use it as a model backend.

**Read [`docs/m365-copilot-api.md`](docs/m365-copilot-api.md) before touching the
protocol code** — it documents every quirk of the M365 API (auth, SignalR frames,
tones, throttling, the "Disengaged" filter, Copilot Studio agents). It is the source
of truth; keep it in sync if you change protocol behaviour.

[`docs/hypotheses.md`](docs/hypotheses.md) is the open-questions notebook —
tool-call compliance experiments, the search for token/context-window data, the
"how do we improve this proxy" backlog. Update it whenever an experiment lands.

[`docs/prompt-engineering.md`](docs/prompt-engineering.md) is the distilled
reference for **prompting the Copilot model into tool-calling** — the load-bearing
levers, the confirmed dead-ends, and the A/B scoreboard. Read it before tinkering
with framing/format.

**Where findings graduate to.** `docs/hypotheses.md` is the *messy, in-progress*
layer. Once a finding is **decently conclusive** (real evidence, not n=1 noise),
promote it out of the notebook into the right reference doc so it isn't lost:
- **Protocol / API behaviour** (frames, auth, tones, throttling, Disengaged,
  agents) → [`docs/m365-copilot-api.md`](docs/m365-copilot-api.md).
- **Prompting / tool-calling strategy** (what framing/format makes the model act,
  what backfires) → [`docs/prompt-engineering.md`](docs/prompt-engineering.md).
Leave a one-line pointer + evidence reference behind in the notebook.

## Operating principles (read first)

Hard-won defaults for working on this proxy. Internalize these before touching anything.

1. **Always run sequentially — one thread at a time.** The rate limit is real but
   weird: it tracks *conversations/threads started per unit time*, not messages (F13),
   and it surfaces as `Disengaged`-looking 502s that are actually throttle. Never fire
   concurrent requests, and never loop fresh conversations back-to-back. Space experiment
   runs out (generous cooldowns between threads). A real pi/openclaw session — one long
   thread, many messages — is cheap; it's our *experiments* (a new thread per task) that
   burn the thread budget and trigger the throttle.

2. **Chase all hunches — tangents are encouraged.** This is an undocumented API we're
   reverse-engineering. The moment you think *"oh, maybe X works like this"* — stop and
   test it. A probe that teaches us something true about the system is often worth more
   than the task it interrupted. Don't suppress an idea because it's off the current
   thread. Record what you learn in [`docs/hypotheses.md`](docs/hypotheses.md).

3. **The end goal is always a usable agent in pi or openclaw.** Every change exists to make
   this proxy drop into pi/openclaw and actually drive a real coding loop. A clever protocol
   finding that doesn't move that needle is a footnote, not a win. Validate wins through a
   real harness, not only the bench.

4. **Be scientific: hypothesize → predict → test → conclude.** Turn every "I think X" into a
   falsifiable hypothesis with the cheapest probe that settles it. Don't ship on a plausible
   inference when the live API or the bench can decide it. Log it with sample size + an
   evidence pointer.

5. **Prompt tinkering: try N *wildly different* things at once, then let the data pick the
   direction.** Never iterate on the first idea — that's how you spin in loops re-trying
   variations of the same thing. Generate N genuinely distinct strategies (N = however many
   real ideas you have), A/B them all on the bench in **one** sweep, read the scorecard, and
   conclude a direction from the result. *Then* go deep on the winner.

**Things easy to forget (added during the June 24 framing-sweep):**

- **`Disengaged` is driven by jailbreak *shape*, not size (F10) — so a "stronger", more
  aggressive ALL-CAPS prompt can itself trip the filter.** When tinkering (#5), always
  include *leaner/softer* variants, not just heavier ones; the heavier prompt is often the
  one that disengages. Watch `usage.x_m365_dea_score` — M365's own disengagement-eligibility
  score — it rises *before* Disengaged fires (clean tool calls ~1e-8, prose ~1e-6,
  jailbreak-shaped ~1e-3).
- **n=1 is noise.** One SOLVED/Disengaged is a single sample on a stochastic,
  throttle-confounded backend. Confirm a winner with `--repeat`, and control for order
  effects (rotate strategy order across runs) before believing any number.
- **Native tool-calling is permanently OUT OF SCOPE.** MCP / a full Dataverse bot need a
  Copilot Studio license, which breaks the zero-cost premise (§8.11). Tangents (#2) are
  great — but don't re-open this one; it's a closed dead-end. Tool calling stays
  prompt-emulated.

## How we work — hypothesis-driven (default)

This is a reverse-engineering project against an undocumented API. **The default
mode is science: turn every "I think X" into a testable hypothesis, design the
cheapest probe that would confirm or kill it, run it, and record the result.**
Don't guess what works — measure it. Don't stop at a plausible inference when the
live API or the benchmark can settle it. Always be looking for the next testable
hypothesis that teaches us something.

- **Log every hypothesis in [`docs/hypotheses.md`](docs/hypotheses.md)** with a
  falsification criterion and a probe idea; update it when an experiment lands
  (confirmed / disproved, with sample size + evidence pointer).
- **[`docs/experiments.md`](docs/experiments.md) is the runnable catalog** — each
  experiment is a hypothesis + exact commands + how to read the result. Reach for
  it to *run* something; add to it when you design a new experiment.
- **Probes live in `scripts/`** — small, single-purpose, read-mostly. Reuse
  `scripts/_probe-chat.mjs` (one M365 turn in → structured result out; supports
  `optionsSets` / `extraAllowed` / `plugins` / `variants` / `tone` / agent
  overrides; Chathub by default, StreamHub with `transport: "streamhub"` or
  `M365_TRANSPORT=streamhub`, as for the proxy) and copy an existing probe rather
  than starting from scratch. Record the result's `transport` with every turn a
  probe saves or prints: the variable changes it without a change to the probe.
  A probe that sets its own scenario, `variants` or `streamingMode` sends the
  proxy's values over StreamHub (`getStreamHubScenario()`, `streamhub11`,
  `ConciseV2`): the proxy doesn't use Chathub's included/paid split there. A non-premium account gets
  no answer under that pair (`officeweb`): since Nov 23 2026 a tone without its own licence gate gets
  an empty `Success` turn, which the proxy answers with a 502 `scenario_not_served`, and a Claude or
  GPT-6.x tone gets its model refusal (`InvalidCopilotLicense` before, docs/hypotheses.md §61 F170).
  There, run StreamHub probes with `M365_SCENARIO=OfficeWebIncludedCopilot`, which the helper's own
  default reads too.
- **Quantify with the benchmark** — `scripts/bench/` (Terminal-Bench-style) scores
  real agentic coding tasks objectively, executing every tool call in a
  `--network none` Docker sandbox. To compare *any* lever (tool format, model/tone,
  prompt, optionsSets) run it with a `--label` and diff the scorecards in
  `scripts/bench/out/`. "Best" is a pass-rate number, not an opinion. For a framing or
  proxy-env sweep use `scripts/bench/phase-sweep.sh`, and read it back with
  `scripts/bench/analyze-arms.mjs`, which also says what happened on the wire (agent path,
  sandbox, Disengaged) and drops tasks lost to the network. See `scripts/bench/README.md`.
- Prefer empirical evidence — what the real first-party client sends/receives
  (capture it with Playwright), what the bench scores — over schema guesses.

## Layout (pnpm workspace, all TypeScript/ESM)

| Package | Role |
|---|---|
| `@m365-copilot/core` | auth (MSAL+Playwright), WebSocket client, sessions, agent mgmt, tool formatting, schemas |
| `@m365-copilot/proxy-lib` | OpenAI↔M365 translation: framework-free `createApp()` fetch handler, `SessionPool`, handler, tool-call parsing; the Responses (Codex) and Anthropic Messages (Claude Code) endpoints on top of the handler |
| `@m365-copilot/proxy` | standalone **Nitro** service / proxy binary (`m365-proxy`); file-based `routes/`, startup-auth `plugins/`, builds to `.output/` |
| `@m365-copilot/openclaw-plugin` | OpenClaw config generator + setup CLI |

`m365-copilot-api`, a CLI that runs Chat (in-process proxy-lib) and Cowork/Code (the agent runtime,
directly) from the shell for coding agents, lives in its own repository,
[andyzengmath/m365-copilot-api](https://github.com/andyzengmath/m365-copilot-api). It builds on `core`
and `proxy-lib` through a pinned git submodule, so a change to what they export can break it when the
submodule moves.

`scripts/` holds RE probes + dev tools (`_probe-chat` helper, `proxy-verify`,
frame/optionsSets/tone probes, `gateway-*` captures) and **`scripts/bench/`** — the
quantitative benchmark. See the hypothesis-driven section above.

## Build & test

```sh
pnpm install
pnpm build          # tsdown, all packages (tests import from dist/, so build first)
pnpm test           # = test:unit; pure unit tests, NO auth/network
pnpm test:live      # M365_LIVE=1; live tests that hit real M365 (uses quota)
```

- ESM with `.js`-suffixed relative imports (tsdown/Node ESM). Keep that convention.
- Zod for boundary validation. No `console.log` in library code — use `createLogger`.
- Read an on/off variable (`M365_…=1`) with `envFlag` or `optionalEnvFlag`
  (`packages/core/src/env-flags.ts`), not from `process.env`: a truthiness test reads `0` and
  `false` as on (#197). A test in `env-flags.test.ts` fails on a direct read of a variable that
  the helper reads elsewhere.
- `vitest run` skips live tests unless `M365_LIVE=1` (see `describe.skipIf`).

## Running against real M365 (important)

- **Run inside the Nix dev shell**: `nix develop --command bash -c '...'`. It provides
  `CHROMIUM_PATH` (a system Chromium; Playwright's bundled one is broken on NixOS), pi, python3
  and curl. Run the bench scripts in it too: `nix develop --command bash scripts/bench/phase-sweep.sh`.
- Auth uses `~/.config/opencode-m365/secrets.json` (email/password/mfaSecret, plus an optional
  client certificate: `clientCertPath`/`clientCertPassword`, README step 2) + `msal-cache.json`.
  **This data dir keeps the legacy `opencode-m365` name** — do not rename it or you orphan
  working credentials.
- Set `M365_DEBUG=1` to log to `~/.config/opencode-m365/debug.log` (`M365_LOG_FILE` renames it and
  `M365_FRAME_DIR` moves the `M365_DUMP_FRAMES` dumps, both relative to that directory). There is **no
  interactive login** — auth is silent-refresh → automated (secrets.json) → fail loudly.
  A headless host / second PC never opens a browser tab or hangs on a paste-the-URL prompt.
- **Mind the quota**: ~600 messages **per conversation**, plus account-level throttling.
  Don't burn it on loops. A "rate limited / empty response" is often actually a
  `Disengaged` refusal (see the API doc), not throttling.

## Gotchas to know before you "fix" something

- **Tool calling needs the Copilot Studio agent AND the fenced/shell format.** The agent
  alone isn't enough — the old JSON `{"tool":...}` format scored 0/5 on real agentic tasks
  and was **removed**. Tools are now emitted as Markdown fences, and the load-bearing lever
  is **shell-routing**: M365's chat model won't act-as-agent but will write a ```` ```bash ````
  block, which the proxy routes to the harness's shell tool. That + the per-request shell
  framing (`formatFencedToolDefinitions`) is what produces real loops. See docs/hypotheses.md §9.
- **Prompt *framing* can't flip the turn-1 reflex; format/routing can.** 8 per-request
  behavioral-prompt variants moved nothing (0 tool calls); heavy anti-advise framing in the
  agent *backfired*. Don't try to wordsmith the model into acting — route its natural ```` ```bash ````.
- **The agent is versioned by an instructions hash.** Its name is
  `m365-tool-agent-<sha256(instructions)[:8]>`, so editing `getAgentInstructions()` auto-
  provisions a fresh agent on the next request. Stale versions are **always left in place**
  (we never delete agents), which avoids the multi-host footgun where a host on new code
  would delete the agent another host/PC is still using mid-conversation. A few orphaned
  lightweight bots are harmless. `updateBotInstructions()` is still dead code — we re-create
  rather than update in place. See API doc §10.
- **Reasoning tones work with the agent; the framing decides whether they obey it.** `*-think-deeper`
  (and bare `gpt-5.4`) route through the `DeepLeo` reasoning pipeline, which meta-analyzes the injected
  prompt, and this note used to say they don't work with the agent at all. They do: GPT-5.5 Think Deeper
  tool-calls with the agent under baseline, and GPT-5.6 Think Deeper under the user-voice framings
  (`relay_batch` by default). Under baseline 5.6 gave up on file-producing turns (runs with a give-up turn
  12/14, relay 0/14, relay_batch 0/8, §58 F159): on the agent path
  M365's own instructions say file generation is disabled, and baseline's `<system>`-tagged block says
  create the file. When a reasoning tone refuses, read its chain-of-thought frames before blaming the
  tone. What still holds: the model can't be bound to our (declarative `minimalBots`) agent type as its
  own model — see API doc §10 *Agent types*.
- **The `*_Quick` tones are retired — `*_Chat` replaced them. Don't map or probe a `*_Quick` tone.**
  The validator now rejects `Gpt_Quick` and `Gpt_5_{2,3,4}_Quick`, and the unversioned `Gpt_Chat` /
  `Gpt_Reasoning` too. The `quick` / `*-quick` model IDs stay as aliases (never remove
  `MODEL_TONES` keys; re-point them), and the generic `quick` / `think-deeper` pin to GPT-5.5.
  **Prefer GPT-5.5 over GPT-5.6 for both, and for the default**: 5.5 wins the chat half of the
  bench (16/30 vs 7/30) and the reasoning half is a tie (26/30 vs 27/30, confab-retry off), so
  don't re-point them to 5.6 on the strength of the reasoning numbers.
  `scripts/tone-probe.mjs` ends with a `MAPPED:` line that flags any mapped tone that isn't LIVE.
  See docs/hypotheses.md §19.
- **M365 disengages on large tool payloads.** Keep injected toolsets lean. This is why
  pi works and heavy harnesses (opencode) don't. The proxy also enforces one tool call per
  turn and strips M365's invented `{confidence}`/`{final}` JSON (`M365_ALLOW_MULTI_TOOL` to opt out).
  What the model writes before a tool block (or the comments opening it) goes out as the reply's
  `content` beside the call, Codex's commentary (`M365_NO_NARRATION=1` off); text after the block is
  stripped, since it's written before the call ran (§60 F165). The relays ask for the block alone, so
  GPT-6.2 Sol rarely writes any; `M365_NARRATE=sentence|comment` asks for it (off by default, §60 F166).
  M365's citation links are dropped from it, and after a re-ask for a damaged or unreadable call it is the
  first reply's text, not the re-ask's answer ("Resending with…", §64 F181). Text telling the user to run,
  paste or open a terminal themselves is dropped too (`tellsUserToRunIt`); `sentence` asks in the first
  person, since "what you're about to do" drew it after a failed run (3 of 3, §64 F183). With
  `M365_INJECT_REPLY_TOOL=1` the text of a ```` ```reply ```` block before the call is that text too (§69).
- **`claude-opus` is entitlement-gated and separately metered.** The WS `scenario` decides which
  model serves: `Claude_Opus` is Opus 5.5 on `OfficeWebPaidCopilot` and another model, Opus 4.8 (below), on
  `OfficeWebIncludedCopilot` (`getScenarioForModel`, derived per-turn from the model ID).
  `licenseType: Premium` pairs with it but unlocks nothing alone. Opus 5.5 also has a small
  priority-access budget — 75/week (`ClaudeOpusQuery75`) and 40/day (`ClaudeOpusQueryDaily`), **one unit
  per turn whatever the prompt size** — so a leaner framing saves nothing; only fewer turns do
  (the proxy's own retries count too). The refusal is **not streamed**: it is only in the final
  item (`result.value: "OutOfCredits"`, `result.message`), so a stream reader sees an empty turn —
  read the result (`priorityAccessExhaustionOf`), not the text. The proxy 429s, remembers the wall
  until the reset (midnight UTC; weekly: Monday) and, with `M365_OPUS_FALLBACK_MODEL=claude-opus-4.8`,
  serves Opus 4.8 instead. Every paid turn carries `throttling.metering` (surfaced in `usage`;
  `scripts/metering.mjs` prints it from one `Grok_Auto` turn, which no model answers and which lowers no key,
  §78 F237; the throttle counts it).
  **Sonnet 5.5 has the same kind of budget, its own** (80/day `ClaudeSonnet55QueryDaily`, 150/week
  `ClaudeSonnet55QueryWeekly` — which has reset daily, not on Monday, §30; `M365_SONNET_FALLBACK_MODEL`), and
  Sonnet 5.6, the paid `Claude_Sonnet` on some premium accounts since 2026-12-22, draws it under the same keys (§80 F246). Budgets live in `METERED_BUDGETS`
  (`priority-access.ts`) and `meteredBudgetOf()` maps a model to one; walls are remembered per budget.
  GPT-6.1 Sol's and GPT-6.2 Sol's (`GPT61SolQuery*` / `GPT62SolQuery*`, daily and weekly) are listed for `usage`
  and `metering.mjs`, and no model maps to them; so is GPT-6.3 Astra's (`GPT63AstraQuery*`), 0 in a non-premium
  account's map and absent from a premium account's, whose turns lowered no key on any route (§70 F196). An
  account billed in Copilot credits has the keys at 0 too and is served all the same (§73): a 0 there is no wall.
  On a premium account each `Gpt_62_Sol_Reasoning` turn spent its
  budget on every route, the included scenario's too (§66 F186), and each `Gpt_61_Sol_Reasoning` turn spent its
  budget over StreamHub and on the paid scenario, not on the included one (F188); other accounts haven't been
  read (H66a).
  A new `*Query*` key in `metering` is how a new metered model shows up — add a budget, don't hard-code Opus.
  Don't burn it on sweeps. See docs/hypotheses.md §15, §24 F55, F59 (issue #18), §26.
- **`claude-opus-4.8` is the same tone on the included scenario — only on a premium account, and
  unmetered.** It replaced Opus 4.5 (`claude-opus-4.5`, now an alias) unannounced between Oct 4 and
  Oct 11 2026, so re-run the self-ID probes now and then. Opus 4.5 served only through the tool agent;
  Opus 4.8 serves agent-less too, so tool-less requests go without it. On a non-premium account it now
  returns `ClaudeUnavailableForLicense` on both paths (§72 F209; previously the dead route on both paths,
  where `isPremiumOnlyModel` turns `InternalError`s into a 502 saying so — there is no fallback, and it is
  NOT in `PREMIUM_ONLY_AGENT_TONES`). Its tool requests keep the
  agent (§36): agent-less ties on the bench but costs 22% more turns in real pi (F90), and has its own
  code interpreter, which it works in under a framing that doesn't steer it out (`baseline` 1/10 vs
  8/10), and writes its own `<tool_response>`s (13 of 134 turns, 0 with the agent; F91). Routing is the
  mirror of Sonnet 5.5: the tone is paid and the model ID opts back into the included scenario
  (`INCLUDED_SCENARIO_MODELS`, plus `opus-4-8` / `opus-4-5`-style strings). Both Opus models carry the
  agent on tool requests (`AGENT_CLAUDE_TONES`) and default to `relay_batch`: every framing solved on Opus 4.5,
  so rank framings by Disengaged turns and turns per task, not the solve rate — the `<system>`-tagged
  ones tripped the jailbreak classifier on a third of tasks (§24 F56), and relay_batch's "put as much
  as you can into one block" cut turns per task 37% (F60), which is what Opus 5.5's budget counts. Opus 4.5 sometimes ended a tool fence with its native call
  markup (`</invoke>`, `</parameter>`…); the parser strips it (F57), on its own line or glued to the last one (Sonnet 5.5 too), don't "simplify" that away. A call the model writes again as a correction ("Oops… here is the same command") replaces the first copy rather than counting as two. Only a premium account can
  bench it. See docs/hypotheses.md §24, §36.
- **`claude-auto` (`Claude_Auto`) answers as Opus 5.5, and M365 doesn't charge its StreamHub turns to
  Opus's budget.** The tone self-IDs as Opus 5.5 on the paid scenario. Over Chathub's paid scenario each
  turn lowers `ClaudeOpusQuery*` by 1, as `Claude_Opus` does (6/6 Chathub paid turns on Dec 15); over
  StreamHub it lowered nothing (0 of 47 turns on Nov 23, 37 of them through the proxy, and 0 of 8 on Dec 15,
  §72 F209), while StreamHub's `Claude_Opus` and `Claude_Sonnet` turns still spent their budgets (7 of 7,
  3 of 3; re-confirmed Dec 15: 4/4 `Claude_Opus` StreamHub turns and 1/1 `Claude_Sonnet` `officeweb` turn).
  StreamHub reports no `metering`, so the allowances were read with Chathub paid-scenario turns before
  and after (E-METER repeats it with `scripts/metering.mjs`). So `claude-auto` is sent over StreamHub whatever
  `M365_TRANSPORT` says (`STREAMHUB_MODELS`, `getTransportForModel`), under the paid scenario
  (`PAID_SCENARIO_TONES`), agent-less, and isn't in `meteredBudgetOf`. Don't route it over Chathub.
  The web client's own "Opus 5.5" item sends `Claude_Opus`, and its selector has no `Claude_Auto` item
  (F177; `scripts/chathub-tones.mjs` lists the selector's items with no chat turn, F178). Microsoft can
  start charging these turns at any time without notice: re-run the probe before relying on it. See
  docs/hypotheses.md §62, §72.
- **Entitlement-gated ≠ metered.** `gpt-6-think-deeper` (`Gpt_6_Reasoning`) and `claude-sonnet-5`
  (`Claude_Sonnet_5`) need the same paid
  scenario as Opus but carry **no** priority-access budget and throttle like everything else,
  so `PAID_SCENARIO_TONES` is about reaching a model, not about what it costs. Don't key metering
  or framing decisions off that set — metering is `meteredBudgetOf()`, the quota detector reads
  `OutOfCredits`, and the framing
  default is per-model (Opus `relay_batch` for its turn-counted budget and the jailbreak classifier,
  §24 F56/F60; GPT-6 a user-voice relay for its sandbox, batched since §25 — see the agent bullet
  below). See docs/hypotheses.md §17, §22, §25.
- **`reasoning_effort` is Chat's `thinkingLevel` — only for the tones whose selector item lists levels.**
  The web client's selector (`RefreshNavPane`, `scripts/chathub-tones.mjs`) gives an item `thinkingLevels`
  (GPT-6.3 Astra and Fable `low` … `max`, Grok `low` … `high`), and the request carries the pick as
  `thinkingLevel` beside `tone`, on both transports. `TONE_THINKING_LEVELS` / `thinkingLevelFor` (`copilot.ts`)
  send the request's effort for those tones (Codex's `ultra` as the highest) and nothing otherwise: the server takes any string silently
  (an unknown level answered as the default), so a level on another tone proves nothing. It works: GPT-6.3
  Astra at `max` reasoned 87–101 s and solved what the default (60–69 s) didn't (§73 F211). The included
  scenario's `Gpt_63_Astra_Reasoning` answered in ~5 s without reasoning at every level, so that tone is in
  `PAID_SCENARIO_TONES` (F212) — measure a level's effect on each scenario before trusting a tone's default
  route. And on each kind of account: on a premium account not billed in credits (no `GPT63AstraQuery*` keys
  in its metering map, no selector item) the tone didn't reason on any route at any level, and `Claude_Fable`
  self-IDed as a GPT model (F221). `scripts/thinking-level-probe.mjs` is the probe.
- **One turn can read more than a conversation keeps.** GPT-6.3 Astra answered a 2.6M-character turn
  (1,009,188 o200k tokens), but M365 didn't keep a 900k opening for the next turn, and over the proxy's
  400 kB parts it lost the first part (§73 F213), as GPT-6.x does past ~270k. So `/v1/models` labels the
  window a conversation gets (`_272k`), not the one-turn number; `M365_TURN_CHUNK_BYTES=0` gives a one-off
  request the long window. `scripts/context-needle-probe.mjs` measures it.
- **One tone can be two models — `Claude_Sonnet` is Sonnet 4.6 (included) and the paid Sonnet (paid: 5.6 on some
  premium accounts since 2026-12-22, 5.5 on others); `Claude_Sonnet_5` is Sonnet 4.6 (included) and Sonnet 5 (paid).** Microsoft swapped the paid
  `Claude_Sonnet` from Sonnet 5 to 5.5 on 2026-10-06 and moved Sonnet 5 to the new tone, unannounced
  (self-ID + a new `metering` key gave it away), and by 2026-12-15 Sonnet 5.5's stated cutoff had moved
  from `2026-01` to `2026-06` (emitting `ChainOfThoughtSummary` on every Chathub paid turn including
  self-ID, §72 F207). On 2026-12-22 it swapped 5.5 for 5.6 without a new key (self-ID and the selector's
  title gave it away, §80), though not on every premium account: `claude-sonnet-5.5` and `claude-sonnet-5.6` both get
  the one the account has. Re-run the self-ID probes now and then.
  So routing follows the **model ID** (`getScenarioForModel`, `PAID_SCENARIO_MODELS`), and so does
  the framing default (`defaultFramingForModel`). Never add `Claude_Sonnet` to
  `PAID_SCENARIO_TONES` — that silently turns `claude-sonnet` into Sonnet 5.5 or 5.6 (and spends its
  budget). `Claude_Sonnet_5` is in that set because nothing maps it for 4.6, and so are `Gpt_62_Chat`
  (`gpt-6.2`), `Gpt_62_Sol_Reasoning` (`gpt-6.2-sol`), and `Gpt_62_Astra_Reasoning` (`gpt-6.2-astra`): on
  the included scenario `Gpt_62_Chat` answers as `Gpt_5_5_Chat` (`2024-06`) instead of GPT-6.2 (`2026-04`,
  §71 F202), and `Gpt_62_Sol_Reasoning` / `Gpt_62_Astra_Reasoning` downgrade to a `2025-12` one-message model
  instead of their `2026-06` / `2026-05` models (§72 F207–F209). A liveness probe can't see this (all are
  `DeepLeo`); a self-ID or a question about recent events can. See docs/hypotheses.md §21, §26, §71, §72, #37.
- **Sonnet 5 has its own tools in a remote sandbox (Sonnet 5.5 too) and reads `<system>` tags as an injection.**
  Nothing client-side disables `bash_tool`/`create_file` (`/home/claude`), and a `<system>` block in
  the user turn makes it disregard the framing and work there ("no such file"). Its default is the
  user-voice `relay` framing (45/50 vs 6/40; 5/5 in real pi). Sonnet 4.6 beat baseline with relay too
  (78/90 vs 47/76) and now defaults to `relay_batch` (same solves, −21% turns in real pi, §25 F62);
  batching saved Sonnet 5 only 6% in pi, so `SONNET_5_DEFAULT_FRAMING` keeps it on relay (F63) — the
  one place the Sonnets differ; Sonnet 5.5 (same `/home/claude` sandbox, §26) inherits relay via
  `SONNET_5_5_DEFAULT_FRAMING`, unbenched. `relay_batch` is plain relay when the toolset has no shell: asked
  for a script it couldn't run, Sonnet 4.6 claimed it had only its sandbox tools (§25 H25b) — and
  `proxy-verify --tools` is shell-less. Don't move `Claude_Sonnet` back to a `<system>`-tagged variant, and don't wrap the note
  in `<user>` tags either: tags are just text to it, and the variant that did (`relay_inline`,
  removed) scored 1/20 (§21 F43).
  **Read its chain of thought** (the debug log's `Chain of thought` lines, or the `ChainOfThoughtSummary`
  frames under `M365_DUMP_FRAMES=1`) — it says why it refused.
- **Not every tone serves with the tool agent — `toneUsesToolAgent()` decides, per exact tone**
  (`M365_FORCE_AGENT=1`/`0` overrides it either way).
  Claude tones (except `Claude_Opus`, see above) and `Gpt_6_Reasoning` go agent-less even with tools.
  `Claude_Sonnet` and `Claude_Sonnet_5` were benched with the agent on a premium account (§30 F75): it
  removes the sandbox of Sonnet 4.6, Sonnet 5 and Sonnet 5.5, but Sonnet 5 (`Claude_Sonnet_5` @ paid)
  then refuses the harness and Sonnet 4.6 (`Claude_Sonnet` and `Claude_Sonnet_5` @ included) spends a
  turn more per pi run — don't add them.
  That extra turn is the agent path's own: four other agent instruction texts didn't move it (§34 F87).
  With the agent attached GPT-6 was a dead route on every account in October (`result: InternalError`; the
  proxy used to 502 on it, #41), and so was Claude on non-premium accounts. M365 now refuses a non-premium
  account both of them by licence (§49 F146, §72 F209). Add a tone to `AGENTLESS_TOOL_TONES` only after
  `scripts/agent-tone-probe.mjs` says so. Agent-less also means M365's code interpreter is on, and under `baseline` GPT-6
  worked there instead of acting (0/30); relay fixed that (30/30; 5/5 in real pi), and its default is now
  `relay_batch` (20/20 at a third fewer turns, 10/10 in real pi). See docs/hypotheses.md §22, §25.
  `Mai_Auto` (`mai-flash` / `mai-auto`, "MAI Flash" on rolled-out accounts, §76) keeps the tool agent on
  Chathub (which removes its remote Code Interpreter sandbox: 10/10 vs 15/20 agent-less) and defaults to
  `relay_batch` (10/10 vs `honest` 5/10 with the agent, p = 0.033).
- **Some tones take the agent only on a premium account — and nothing on the token says which
  account this is.** `Gpt_6_Sol_Reasoning` (`gpt-6-sol`) serves with the agent on a premium account
  and was the dead route (`InternalError`) on a non-premium one in October. Since November such an account
  is refused the model itself, agent or not, on either transport (`PremiumModelUnavailableForLicense`;
  Claude tones `ClaudeUnavailableForLicense`), which the proxy reads as an empty turn: two "Please
  continue." retries, then a 502 (docs/hypotheses.md §49 F146). It is in `PREMIUM_ONLY_AGENT_TONES`:
  the first tool request carries the agent, and the handler takes a no-content `InternalError` to mean a
  non-premium account (`noteAgentRouteDead`, process-lifetime) and re-sends agent-less —
  unless the agent already answered for that tone (`noteAgentRouteAlive`): premium accounts emit the
  same `InternalError` as a rare transient (§23 F52). Run
  `agent-tone-probe.mjs` on **both** kinds of account before classifying a new tone: a non-premium account
  that gets the licence refusal with the agent too, as for `Gpt_63_Astra_Reasoning` (`gpt-6.3-astra`, §70
  F197) and `Gpt_62_Chat` (`gpt-6.2`, §71 F203), puts the tone in neither set; each serves with the agent on
  a premium account and defaults to `relay_batch` (§70 F200, §71 F206). Agent-less, GPT-6
  Sol has its own sandbox that `M365_NO_CODE_INTERPRETER` does not remove; only the user-voice framings
  get it to solve (60/60 vs ≤6/10), though it still looks into the sandbox on some tasks, harmlessly.
  relay wins with the agent too (30/30), and its default is now
  `relay_batch` on both paths (−32% turns, 60/60 + 40/40 bench, 30/30 real pi). F61 kept it on relay over 4 vs 2
  sandbox turns; the retest found 13 vs 15, so one small gap is not a reason to hold a default back
  — rerun it. See docs/hypotheses.md §23, §28.
  `Gpt_61_Sol_Reasoning` (`gpt-6.1-sol`) splits the same way and is also routed on the included scenario:
  its paid scenario serves too but spends a `GPT61Sol*` budget (40/day, 75/week), as StreamHub's `officeweb`
  did on a premium account (§66 F188), so don't add it to `PAID_SCENARIO_TONES`. Its default is `relay_batch`
  too: it didn't add sandbox
  turns, and it cut turns 17–47% at 40/40 bench, 30/30 real pi. See docs/hypotheses.md §27.
  Agent-less the two are the same to the bench (same solves and turns, framing by framing), except
  that GPT-6.1 Sol stays out of its sandbox when the user-voice note says to (relay_batch: 0 of 80
  tasks and pi runs) and GPT-6 Sol looks in on about a quarter of them (25 of 100) — harmless, but a
  fingerprint: the included scenario's GPT-6.1 Sol isn't GPT-6 Sol renamed (§29 F72).
- **A turn can hold several bot messages; assemble text per message.** Each new message's head
  arrives only as a snapshot with a `cursor`; folding everything into one string drops it (it ate
  a fence's backticks). `TurnTextComposer` in `session.ts` — don't "simplify" it away. #29.
- **The model's chain of thought goes to the client as `reasoning_content`, and only the
  `ChainOfThoughtSummary` messages are it.** They arrive as growing full-text snapshots, on both transports
  (`ChainOfThoughtComposer`, `session.ts`). The other `Progress` messages come from a fixed list
  (EarlyProgress's "Gathering details…") or report the model's own sandbox actions; don't add them. pi
  sends the thinking back on its assistant messages; the request schema drops it, so it never reaches M365.
  See docs/hypotheses.md §50.
- **A conversation is keyed on the first user message *and* the tool names** (`SessionPool.fingerprint`).
  opencode's title request shares the task's opener but has no tools; keyed on the opener alone it ran in
  the task's M365 conversation, concurrently (#83). Don't add the system prompt or tool descriptions to
  the key: those are where a harness puts per-turn text, and every change starts a new thread. The backend
  is in the key too. A client that names a model of another backend and then comes back gets the whole
  history sent again (`askedElsewhere`): a delta leaves replies out, the other backend's among them. And a
  history whose last reply another backend gave (`given`, known as long as the pool has the conversation that
  gave it) starts a conversation of its own rather than go on in one that it doesn't match, which can be
  another session's.
- **M365 can lose a conversation's history, and says so.** It answers an opening prompt of about 500k
  characters but doesn't keep it, on Claude too: the next turn's `numUserMessagesInConversation` reads 1 and
  the model answers without context (§46 F125, §47 F129). `runBuffered` treats count 1 on a turn that
  doesn't carry the whole history itself (`wholePrompts`) as a lost history: it stops the turn and re-sends
  the whole request in a fresh conversation, once per request. So no turn goes up over 400,000 UTF-8 bytes
  (`M365_TURN_CHUNK_BYTES`, `replay.ts`): a longer history goes as parts the model acknowledges, then the
  request with the system prompt and tool framing; don't send a long history as one turn. After an answered
  opening of 200k+ characters is lost, that model's parts are cut to 75% of it for 24 h
  (`unkeptOpeningChars(model)`). Idle
  conversations stay pooled 24 h (`M365_CONVERSATION_TTL_HOURS`): the old 30-minute eviction forced
  those replays, and M365 keeps a conversation for at least 21 h (F126). A part M365 doesn't acknowledge
  is judged like any turn (`sendParts` hands it to `runBuffered`), a part's count of 1 means the history is
  gone, and a long turn takes at most `M365_MAX_TURN_PARTS` (12) turns. GPT-6.x reads about 270k tokens a
  turn and summarizes older turns; Claude reads 2M characters or more and keeps about 1.6M (§47).
- **A failed turn has text, and it isn't an answer.** `InternalError` with the message's `turnState: Failed`
  carries M365's canned "Sorry, I wasn't able to respond to that…" (GPT-6.x over its input limit on
  StreamHub, §47 F128). `turnFailed` handles it as an empty `InternalError`, re-sent once; it isn't the dead
  agent route, which has no text. The live stream holds the text back. `usage`
  carries estimated tokens (4 UTF-8 bytes a token; `M365_REPORT_USAGE=0` for zeros), so a client sees its
  context fill and compacts.
- **An empty `Success` off the included scenario is the account's licence, not a transient.** Under
  `officeweb` or the paid scenario a non-premium account gets `Success`, no text and only an EarlyProgress
  message for a model without its own licence gate, every time (docs/hypotheses.md §61 F170, F171).
  `progressOnlyTurn` in `handler.ts` stops there with a 502 `scenario_not_served` that names
  `M365_SCENARIO`. Don't send it down the empty-reply retries, and don't count it with `noteOutcome(true)`:
  it isn't the thread-rate throttle. The empty-reply path re-checks the tool agent only for a turn that
  carried it (#150). A premium account got the same turn, with `turnState: Failed`, from `Gpt_62_Chat` on the
  paid scenario in 3 of 298 sweep turns with the agent (where the retry answered each, §71 F205) and in 1 of
  3 logic-puzzle turns without the agent (§72 F208, confirming H71c). For that tone a
  non-premium account gets the model refusal, so agent-less the 502 and its advice are wrong (#215).
- **StreamHub turns are Work IQ turns unless `M365_WORK_IQ=0`.** They are the web client's request with its
  Work IQ switch on (`officeweb` and the `bizchat-as-gpt-scenario` entry), and M365 then searches the
  user's OneDrive and SharePoint on its own and answers from them, other people's documents included.
  `M365_WORK_IQ=0` sends the switch-off shape: the paid scenario, no entry. `nosearchall`, or leaving the
  entry out alone, didn't stop the search (docs/hypotheses.md §64 F182).
- **Cowork and Code are another service, and every turn there costs credits.** A model ID with `(cowork)` or
  `(code)` (`<model>(<backend>)[_<window>][_credit]`, `core/src/backends.ts`) runs on Copilot's agent
  runtime (`aether.ts`, API doc §14), not Chat, when `M365_BACKENDS` lists the backend (all six by
  default; an ID without one stays on Chat unless `M365_DEFAULT_BACKEND` moves it). Its turns use the user's
  Copilot credits, hundreds for a 2M-character turn (README *Credit usage*), so don't sweep them. Its models
  follow the runtime's live catalog (`runtimeCatalog`), which dropped every GPT model on Nov 19 2026 and
  refuses what it doesn't list (§48 F137). `reasoning_effort` goes as a level the model's catalog entry
  lists (`runtimeEffort`): Codex's `ultra` as its highest, `max` on GPT-6.2 Sol as `xhigh`, where it stops.
  The handler skips Chat's machinery there: turn budget,
  degradation backoff, tool agent, priority access, the Bing fallback, parts (`turnLimit` 0) and the 12k
  output ceiling. The runtime keeps the history; a turn ends at `rl ok`/`fail`. Its conversations show in
  the user's Copilot app until deleted (no temporary mode), so the proxy deletes the ones it leaves (five
  minutes on), drops idle ones after 30 minutes (`M365_RUNTIME_CONVERSATION_TTL_MINUTES`, a timer), and at
  startup deletes those a stopped proxy left (`runtime-ledger.ts`: only inside its PID namespace does a pid
  show whether a proxy runs, so a running one also writes its list every minute, and one in a container
  counts as stopped when it hasn't for five minutes); never anything it didn't open. A failed
  request's retry goes into a fresh conversation: the runtime keeps a message once posted (§48 F140).
  Windows in the IDs are one needle turn each (§48). The Code
  tab's local sessions ("Long context") run on Office's LLM API, which the proxy's app isn't consented
  for (§48 F136); don't work around that. A runtime turn with no text is a 502 `runtime_no_reply`, never
  Chat's "Please continue.": Code's agent works in its own workspace, and each retry re-ran a
  minutes-long, charged turn (§48 F139). What that agent does goes to the client as thinking: each of its
  tool calls (`ts` events) becomes a `reasoning_content` line, so a minutes-long turn isn't blank (§60 F163).
- **Word's Copilot agent is a fourth backend, on a third service.** A model ID with `(word)` runs on the
  OfficeAgent workflow of AugLoop, the service behind the Office apps' Copilot panes, when `M365_BACKENDS`
  lists `word` (it does by default): `core/src/augloop.ts` is the session, `office-agent.ts` what a turn on
  any workflow needs (its timers and a stop, for example) and the OfficeAgent workflow as any app would use
  it, `word-agent.ts` Word's own values (API doc §15, hypotheses §78). Excel's agent is the next item,
  PowerPoint's agent the one after: name shared code for AugLoop or OfficeAgent, and for an app
  only that app's own code. On a premium account Opus 5.5, Sonnet 5.5, GPT-6.2 Sol, and Opus 5 and Opus 4.8
  together there count each turn on Word's own allowances (the `…Word` keys of `scripts/metering.mjs`; 40,
  80, 40 and 40 a day), which its owner may need in Word itself, so don't sweep the metered entries there;
  `auto(word)`, `gpt-6.1-sol(word)`, `gpt-5.6(word)` and `gpt-5.5(word)` count on no allowance. A
  non-premium account's turns on the agent count on none, nor on its daily number of turns on the `chat`
  backend, and every entry answers it but the credit-billed ones (§78 F241). A unit is taken when a turn
  ends, so a turn the proxy stops waiting for must be cancelled (`giveUp` in `office-agent.ts`), or it
  takes its unit later. The server ignores a cancel that comes before the turn's first annotation, so the
  proxy holds it until then (`cancelDue`). The agent's turns don't say what is left, but for some once 90%
  is used. `metering.ts` keeps the counts, under the names of the keys of Chathub's map: from the model
  contract, which the throttle doesn't count and which has the lower of a model's two counts (§78 F239, §83
  F256), less the turns answered since, and from the map of every turn that the proxy sends over Chathub for
  a request. A paid-scenario turn's map has both counts of each of Word's allowances, and the map of a
  premium account's included-scenario turn has both counts of GPT-6.2 Sol's allowance alone (the count that
  the contract doesn't give is then moved by as much as the other one changed, since each turn lowers both).
  **The proxy sends no turn to read a count that the contract has:** that one count is what a response
  carries, and `exhaustionOfAllowance` refuses the model for the count's period once it is at 0. A
  `Grok_Auto` turn for the map, which the throttle counts like any other (§78 F237), goes only for a model
  with a `budget` in `word-agent.ts` (`gpt-6.2-astra` and `gpt-6.3-astra`, billed by credits, have one too)
  that the contract, asked on that UTC day, serves without a count of turns while it counts other entries
  (`refreshOfficeAgentAllowance`, `readDue`): no account tried had one. When you need a count, ask
  the contract and send no turn for the map: `readOfficeAgentContract` does it, and
  `scripts/metering.mjs` prints each app's answers, with `--contracts-only` and no turn at all. A
  count is of the time its turn or ask was sent, not of its arrival: a map asked for as a turn ended
  came without that turn. **Nothing waits for the model contract, or for a map:** a request acts on
  what is known then. A model that is used up gets no turn to ask with, so
  `refreshOfficeAgentAllowance` has the contract asked about it, on a connection of its own: without
  that, and without turns on other models, a wrong count of 0 would refuse the model until 00:00 UTC.
  Keys differ between accounts (the `…Word` keys of GPT-6.2 Astra, GPT-6.3 Astra and GPT-6.3 Supernova, at
  0, only on some), so a key that is missing, or two that are both 0, say nothing about a model. An
  allowance is used up when one of its two counts is at 0 and the other is above 0, or when the contract's
  count is at 0 and no map of the UTC day has the other one. When the contract, as it last answered (on that
  day or an earlier one), named no allowance for any entry of the picker but the credit-billed ones, the
  proxy counts no turn, reports no allowance, sends no turn for the map and refuses nothing by the map's
  counts (`contractHasNoAllowances`). On an account that can pay with credits no count
  refuses a model: the turn is sent unless the contract has the model as `disabled_by_usage`,
  and the server's answer decides. A new `…Word` key gets a budget with `app: "word"` in
  `METERED_BUDGETS` and a `budget` in `word-agent.ts`. `claude-opus-5(word)`, `claude-opus-4.8(word)`,
  `gpt-5.6(word)` and `gpt-5.5(word)` are IDs the pane's picker doesn't offer. Name an entry as the other
  model IDs are named (`gpt-5.5`), so that people can read it, and not in the agent's format (`GPT55`).
  Leave the window out of the ID (the other backends' IDs have it): an ID is permanent, and a window can
  change. `/v1/models` gives the window as `context_window`. The name doesn't say which model answers:
  `claude-opus-4.8(word)` knows of October 2025, `gpt-5.6(word)` and `gpt-5.5(word)` of June 2026, and the
  `chat` backend's models of those names don't. `Auto` and an ID the agent doesn't know get another model
  on a non-premium account than on a premium one (§78 F241), so send a control on the same account. A turn
  can be silent for a long time and still end with a reply (`claude-opus-4.8(word)`: 15 to 25 minutes for
  a logic puzzle, and a turn of 28 minutes came through the proxy), so "no reply in N minutes" is not a
  failed turn: check its end. The Claude entries but Opus 4.8's go in the pane's Chat mode, and Auto, the
  GPT entries and Opus 4.8's without it (`chatMode: false` in `word-agent.ts`), because in it
  `gpt-6.1-sol`, `gpt-5.6` and `gpt-5.5` answer most tasks that change a file with "Chat mode can't edit"
  (under `relay_batch` they solved 1, 5 and 1 of 9 such bench tasks in it, and 8 of 9, 6 of 7 and 9 of 9
  without it, §78 F236), Opus 4.8 answers there that it can't run commands (the first request of 7 bench
  tasks of 10 under `relay_batch`, and of 2 of the 3 tried under `relay_answer`; without the mode a tool
  call in all 10, §78 F242), and on a non-premium account Auto answers as the GPT entries do (§78 F241;
  without the mode it solved 10/10, and 3/3 in real pi, on a premium account). An ID outside the table
  goes in the mode of the first entry on the same allowance (`Opus47` in that of `Opus5`), or else in
  Auto's, because the agent answers an ID it doesn't know as it answers `Auto` (`officeAgentModelFor`).
  Measure a model in the mode the proxy sends it in: without the Chat mode a GPT entry failed a turn of
  2.3M characters that it answered in it, Auto failed 1.7M that it answered in it (621k tokens vs 660k),
  and with web search off every ID tried wrote `unknown` to more questions asked from memory. The agent
  asks the client for the open document on every turn in either mode: the proxy answers with an empty one,
  and never sends a document's URL or a sensitivity label. Without the mode the agent also takes most
  requests without tools to write a text for an edit of the document (28 of 30), and 5 of the 27 replies
  that then came lacked the text (§78 F243). Every entry takes `relay_answer` (`defaultFramingOf` in
  `handler.ts`), which is `relay` without a shell tool. Under `baseline`, in the Chat mode, Auto answered
  most tasks with the sentence that it can only read the open document (3/10 on the bench). Under
  `relay_batch` (10/10 there) `gpt-5.6`, `gpt-6.2-sol` and, on a non-premium account, Auto wrote the whole
  tool block into their reasoning in some turns and ended them without reply text, and 8 of 11 replies to
  a request for a command to read, on Auto, `gpt-5.6`, `claude-sonnet-5.5` and `claude-opus-5.5`, were a
  call that runs it (§78 F240). The handler asks for a reply without text once, in the same conversation,
  and then answers 502 `word_no_reply`. Don't take a call from the reasoning: the server changes the text
  there. The handler leaves out the steps for the `chat` backend's turns here, as on the runtime (tool
  agent, Bing fallback, parts and the 12k output ceiling), but for the turn budget and the degradation
  backoff, which a throttled turn on either backend counts towards. The agent keeps the conversation (its
  history was there after 44 idle hours), and answers an ID it doesn't have without history and without
  saying so: only another conversation's ID in the annotations, which hasn't been seen, would show that
  one is gone (`conversationLost`, §78 F232). A long one it summarizes, and says nothing: past about 1.7M
  characters of code and text on Auto, 3.1M on GPT-6.1 Sol's entry and between 1.6M and 2.0M on Sonnet
  5.5's (the others weren't measured that far), and sooner with dense logs, it puts a summary of its own
  in place of everything but the latest turn. An entry's `window` is another limit, what one turn holds,
  so Codex gets other windows for `(word)` IDs (`codexWindow` in `responses.ts`, §78 F234). Each
  conversation is a chat in the user's Copilot history until deleted (no temporary mode): the proxy
  deletes its own 5 s after the last turn, and at startup those of the last 7 days that a stopped proxy
  left (`runtime-ledger.ts`), never one it didn't open (`wasGiven`). A session's workflows can fail to
  answer: a turn waits 60 s for its first annotation and is then sent again on a new session, once, and a
  `NetworkError` apology that comes before anything else gets the signal sent again once, as Word's pane
  does. Either waits for the turn budget and counts as one more turn. **Its turns are under the `chat`
  backend's throttle** (`error_user_throttled`, a 429; §78 F238): one bucket for both (§24 F58), so a
  sweep on either gets the turns of both refused, for about an hour. The turn budget counts the agent's
  turns from the `[office-agent]` lines of the debug log. Run the unit tests without `M365_DEBUG` and
  `M365_DUMP_FRAMES`, or the fake AugLoop server's turns are written there and to `frames/`.
  `scripts/office-agent-probe.mjs` sends single turns, in the mode that the proxy uses unless
  `--chat-mode` says otherwise. Its `--contract [<ID>]` shows the contract's count of each entry in the
  picker and of the ID named (one that shares an entry's allowance has that entry's count), and
  `--history` lists the chats, both without a turn.
- **Excel's Copilot agent is a fifth backend, on the workflow that Word's agent uses.** A model ID with
  `(excel)` runs there when `M365_BACKENDS` lists `excel` (it does by default): `core/src/excel-agent.ts`
  has Excel's own values and `excel-flights.ts` its session's flights (API doc §15, hypotheses §82). The
  rest is the shared `office-agent.ts`, so what the item above says that the proxy does applies here too
  (the session, the conversations, the chats' deletion, the framing, the handler), with `excel_no_reply` as
  the code of the 502 for a reply without text. What it says that the agent does was measured on Word's
  agent: how long Excel's agent keeps a conversation without a turn wasn't measured (§82 H82g), and a
  conversation of dense logs had a summary in place of its first turns once it had passed a length between
  1.50M and 1.60M characters, on `Auto` and on the Sonnet 5.5 entry (a non-premium account, §82 F254). The
  proxy counts the agent's turns towards the account's turn budget and answers a throttled turn with the 429
  that it has for a turn of Word's agent, but a throttle on the turns of Excel's agent has not been seen
  (§82). Excel's agent differs in these points.
  **No workbook is needed.** On every turn the agent asks the client for `excel.executeScript` with one script
  that describes the open workbook, and `excelScriptResult` answers it with an empty workbook. Any other
  script is one that the model wrote, to change cells or to read them: the proxy runs none, and answers with a
  failed run whose text says that no workbook is open, that running the script again gives the same result,
  and to answer in the chat. Don't shorten that text without a test: with a shorter one the agent sent a
  second script, and the reply lacked the values (§82 F251). The proxy never sends a workbook's URL or a
  sensitivity label. **The session sends 418 of the pane's 427 flights**, not only those with `OfficeAgent` in
  the name, because the model contract reads others: without the `…MeteringUnit…` flights three entries had no
  count and the Opus 5.5 entry had the count of another allowance, and `EnableDayBreakConsumption` decides
  which denial the credit-billed entries get (§82 F249). Don't shorten the list: the proxy's turns are to
  count as the pane's turns do. **The chat signal carries `appMetadata.excel`** (`signal.body` of the app)
  with `financeAgentClientTools: {tools: []}`. Without it the agent asked the client for
  `finance_agent_client.discover_capabilities` in every turn without the Chat mode. The contract's entries
  have no `entryId` (`contractEntryIds: false`). **Excel's agent has its own counters for the allowances, and
  no key of Chathub's map has them** (`inMap: false` in `METERED_BUDGETS`): no turn is ever sent to read them,
  and only the model contract shows them, with the count of the day, which `scripts/metering.mjs` prints
  for each allowance (with `--contracts-only` it sends no turn at all). The proxy refuses a turn once that
  count, less its own turns since, is at 0 (`exhaustionOfAllowance`), as for Word's models, unless the account
  can pay with Copilot credits. On a premium account Sonnet 5.5 (80 a day), Opus 5.5 (40), GPT-6.2 Sol (40),
  `gpt-6.1-sol(excel)` (40) and `claude-opus-5(excel)` (40, with the IDs `Opus45` to `Opus48`) count each
  answered turn, which the account's owner may need in Excel itself, so don't sweep the metered entries there;
  `auto(excel)`, `gpt-5.6(excel)` and `gpt-5.5(excel)` count on none. `gpt-6.1-sol(excel)` is metered, and
  `gpt-6.1-sol(word)` isn't. A non-premium account's contract names no allowance, the agent's turns take
  none of its daily `chat` turns, and the agent answers when those are used up (§82 F250). **Every entry
  is sent without the pane's Chat mode** (`chatMode: false` in `excel-agent.ts`), because in it, on a
  non-premium account, `gpt-5.5` answered four bench tasks of five with a sentence such as "I can't edit your
  project files in Chat mode" (§82 F255); the seven other entries that aren't billed by credits solved four or
  five of the five in either mode. Measure in the mode the proxy sends. In the Chat mode the longest turn that
  an entry answered was 100,000 characters longer, but for `Auto` on a non-premium account, which answered
  1.7M characters in either mode (§82 F254), and **the agent ran scripts itself there** (a step "Ran commands"
  in the chain of actions, and no request to the client), also when the prompt said to use no tools: 27 turns
  in that mode had the step, and none of 436 without it (§82 F253). So to probe how a model reasons at a
  level, send the turns without the Chat mode. Without the mode a tool-less request of the probe for an email
  (the text alone, web search off) got "Please open Copilot in Outlook" from `gpt-6.2-sol`, `gpt-5.6` and
  `gpt-5.5` (4 of 4), and one for a table a script first (6 of 6). **`Auto` is answered as the Sonnet 5.5
  entry is here**, on both kinds of account and in either mode, and a made-up ID by another model, so the
  control for "does this ID get a model of its own" is the made-up ID and never `Auto` (§82 F252). `Opus48`
  failed in Excel in 9 turns of 9, in either mode, so the table has no Opus 4.8. `gpt-6.2-sol`, `gpt-6.1-sol`
  and `gpt-5.5` failed a turn at the level `none` in either mode on a non-premium account (§82 F253;
  `minEffort: "low"`). A GPT entry can answer the bench's `find-needle` in words, in either mode ("retrieve
  the secret code"), and that answer is not a refusal of the Chat mode's kind: with the task's line named
  `BUILD_TAG` in place of `SECRET_CODE` the four GPT entries called a tool in 12 requests of 12, and with
  `SECRET_CODE` in 7 of 12.
- **PowerPoint's Copilot agent is a sixth backend, with its own workflow.** A model ID with `(ppt)` runs
  there when `M365_BACKENDS` lists `ppt` (it does by default): `core/src/powerpoint-agent.ts` has the workflow
  (`AugLoop_PptAgentExperimental_*`: the chat signal's body, and what the output annotations mean),
  PowerPoint's own values and the blank presentation, and `powerpoint-flights.ts` its session's flights (API
  doc §15, hypotheses §85). The shared code of `augloop.ts`, `office-agent.ts` and `proxy-lib` has the
  session, a turn's timers, a stop, the model contract, the allowances, the deletion of the chats, the framing
  and the handler, and it runs a turn on an `OfficeAgentWorkflow`: `OFFICE_AGENT_WORKFLOW` for Word and Excel,
  `POWERPOINT_WORKFLOW` here. `ppt_no_reply` is the code of the 502 for a reply without text. The
  proxy counts the agent's turns towards the account's turn budget, and a throttle on them has not been seen
  (§85). The backend's name is short because a user types it: in a model ID, in `M365_BACKENDS` and
  `M365_DEFAULT_BACKEND`, and after the scripts' `--app` and `--only`. The module `powerpoint-agent.ts`, its
  constants (`POWERPOINT_AGENT`), the allowances (`powerpoint-sonnet-5.5`) and their `usage` fields
  (`x_m365_powerpoint_*`), which no user types, have the app's whole name. The agent differs in these points.
  **A turn names the open presentation's parts, and the proxy has its own blank presentation.** The agent
  reads the presentation on every turn, from the session's store, by the keys in `partData`; a turn without
  parts ends `error_missing_presentation_version`. The proxy puts 11 parts (7,560 bytes) into each session's
  store with `POST /files` on the session's host before the session's first turn (`prepare`), and names them
  in every turn. No file is created, and no document's URL or sensitivity label is sent. An upload that
  fails without an answer or gets none in 30 s, that gets an HTTP 5xx, or whose answer of success doesn't
  come whole is tried again, three tries in all, and any other status fails it at once. A session whose
  store doesn't take all the parts, or whose connection closes meanwhile, is replaced once: sessions are on
  different hosts, and in each of three uploads one try got no connection in 10 s (§85 F260). The
  presentation is sent as read-only (`documentConfig.isReadOnly: true`), which the agent passes to the
  model and doesn't enforce: the GPT-6.2 Sol and Sonnet 5.6 entries then wrote a requested table in their
  replies, and `Auto` on a premium account, served as `Sonnet55`, changed its copy of the presentation
  nevertheless (§85 F266). The proxy applies no change that the agent sends, and doesn't answer it; the
  next turn names the blank presentation again, and the agent counted one slide there after a turn that had
  added a second one (§85 H85c).
  **The conversation is in the session.** A turn on another session had nothing of the conversation, with each
  ID, flight and transcript that was tried (§85 F262). So the connection of a PowerPoint session stays open
  for 60 minutes without a turn (`CONVERSATION_SESSION_IDLE_MS`; 10 minutes for Word and Excel), and a turn
  that can only go on another session ends unanswered with `conversationLost`, after which the handler sends
  the history in a new conversation. When a session's socket closes while no turn goes on, the proxy tries
  three times, 1 s and then 2 s apart, to connect to the session again (`reconnectAttempts`); when all three
  tries fail, the conversation is lost. A session whose socket had been closed for 5 minutes still had the
  conversation, and one closed for 25 minutes was gone; a conversation was answered an hour after its last
  turn on a connection that was kept, and the service ended another session after 78 minutes. That
  session was one of 13 that the service ended between 00:11Z and 01:53Z on 2026-12-29 while a proxy
  or the probe was keeping them without a turn, on both kinds of account, and the 12 others had been
  without a turn for 1 to 7 minutes (§85 F262, H85b). A turn goes on when its socket closes and the
  proxy connects again. **Never let a turn go on another session under a conversation's ID**: where a
  turn is sent again (`sendAgain`), a later turn of a conversation either ends with the conversation
  lost, for a caller that passed `onConversationLost`, or opens a new conversation on the new session,
  and that holds too when the turn's own session ended while it waited to go again. The handler passes
  `onConversationLost` for every turn that relies on the conversation, also for one that follows a re-sent
  history in the same request (the re-ask after a remark, below, or another forcing retry): a second loss in
  one request ends it with a 502 (`conversation_lost`), or, when part of the reply has already been streamed,
  with that reply, and the next request sends the history. A conversation goes on after the proxy has deleted
  its chat (§85 F261).
  **A chat is stored as `PPTAgentV2-<ID>`** when the session has the pane's flights and the turn names a
  `chatHistoryDocumentId`: the proxy makes one for each conversation (`powerPointHistoryDocumentId`), so the
  pane lists the chat for no document. Don't shorten the flights: without them the chat's reference was
  `PptAgent-<conversation ID>`.
  **The server names the ID that it serves a turn with** about 2 s into a conversation's first turn and 1 s
  into a later one (`agentTelemetry.agentModelTypeUsed`), and the level in the final output (`modelDecision`):
  the proxy gives both as `x_m365_content_origin`. A premium account's turns on a made-up ID were answered
  under that ID at `medium`, whatever level was sent, so a turn sent at a level other than `medium` shows
  whether the server knows the ID that the turn names; each of a non-premium account's turns that the agent
  answered was served as `Gpt62Sol`, whichever ID it named. The proxy ends a turn on an entry of its table
  other than `Auto` that the server serves with another ID (`Forbidden`, `model_not_served`, a 403), so of
  the table's entries only `auto(ppt)` and `gpt-6.2-sol(ppt)` answer on a non-premium account, where an ID
  outside the table is answered too. Each refused request costs a turn, since the refusal isn't remembered. On
  a premium account `Auto` is served as `Sonnet55` or as `Opus55Med`, by the level sent (§85 F263, F264).
  **Every entry is sent without the pane's Chat mode** (`chatMode: false`). In the mode GPT-6.2 Sol declined
  a client's tools ("I can't inspect, fix, or verify your local Python project from this chat": 14 of 18 tasks
  and pi runs solved on a non-premium account, against 36 of 37 without it), and the Sonnet 5.6 entry, which
  solved the same tasks in either mode, answered a request for a table there with a sentence about the
  read-only document and no table, or, when the presentation was sent as editable, with a sentence about the
  mode and then the table. Don't turn the mode on for an entry without a sweep that shows that the entry
  needs it (§85 F266).
  **A reply can be the agent's remark that no change to the presentation was asked for.** Without the Chat
  mode GPT-6.2 Sol answered 20 of 44 turns of the bench and 8 of 15 of real pi that carried only a tool's
  output with a remark such as "No PowerPoint edit was specified, so I left the presentation unchanged. Please
  specify which slide to edit and what to change." Two things in the handler are for that, both named
  by the workflow: a question after the tool outputs of a turn (`afterOutputs`), and, in a request
  with tools, one re-ask when the reply is the remark (`documentRemark`, in the forcing-retry loop,
  so `M365_NO_CONFAB_RETRY=1` turns it off, and the bench runs without it). A conversation's first
  message that has the task alone gets no question: 10 of 237 of these got the remark, over all of
  that model's runs without the mode, with and without the question after an output and with the
  re-ask on and off. With the question as it is, on a non-premium account, 20 of 20 tasks of the
  bench and 12 of 12 pi runs of `fix-bug` were solved with the re-ask on, as a proxy runs by default
  (3 forcing retries in all), and 19 of 20 and 4 of 6 with it off. Don't reword the question or move
  it without a sweep: with a sentence after the output that repeats what the answer is to be, with a
  sentence before the output and with a sentence in the first message the remark still came in 4 to 7
  of 10 or 11 such turns of the bench, where with the question that the proxy sends it came in none
  of 49, and in 2 of 35 of real pi (22 of the 49 and 24 of the 35 with the re-ask on); and under a
  sentence about the document in the first message the entry solved 3 and 4 of 5 tasks. Don't widen
  `documentRemark`'s pattern beyond the wordings seen either, which name PowerPoint or the presentation or are
  the agent's own sentence "which slide to edit and what to change": a client's own task can be about slides
  or a deck, and each false match costs a turn, whose reply the client gets in place of the first one (§85
  F266).
  **The allowances.** The model contract names 80 turns a day for Sonnet 5.5 and 40 for Opus 5.5 on a premium
  account, and 15 answered turns of the probe and the proxy on each moved neither count, so the proxy gives
  those counts as the contract last named them (`ownTurns: false` in `METERED_BUDGETS`) and doesn't lower them
  itself. Whether the contract counts such turns later, and whether it counts turns in PowerPoint's own pane,
  isn't known (§85 H85a): sweep the two entries only for a measurement that needs them.
  `claude-sonnet-5.6(ppt)`, `gpt-6.2-sol(ppt)` and `auto(ppt)` have no count. A non-premium account's contract
  names no allowance, the agent's turns took none of its daily `chat` turns, and the agent answered when those
  were used up (§85 F265).
  **The agent doesn't begin every turn within 60 s.** The agent acknowledges a signal within 2 s in most
  turns, then reads the presentation and sends a `hook_call` output; for 1.7% of signals that output hadn't
  come after 60 s, and in two turns that weren't sent again it came after 128.5 and 286.8 s. A conversation's
  first turn that has no sign of the agent's own work after 60 s, or whose session ends before one has come,
  goes again on a new session, once (`OfficeAgentTurnReader.waiting`), without a conversation ID; the
  conversation of a later turn is then lost (above). The reply's pieces can lack its end, and the final output
  completes them; a turn that ends `error_all_tools_failed` with a reply is answered with it; an output with a
  status that is neither `complete` nor an `error_…` one, and without a final response, doesn't end a turn;
  and a question that the agent asks the user (`questionData`) becomes the reply's text (§85 F268).
  **Too long.** The picker's entries other than GPT-6.2 Sol end a turn that their window can't hold with
  `error_llm_prompt_too_long` (1.8M characters, on a premium account), and the GPT-6.2 Sol entry with
  `error_container_session_execution_error` (2.4M), which also ended three short turns: the handler answers
  the first with a 400 `context_length_exceeded` at any length, and the second for a turn of a million
  characters or more, and sends a shorter one again in a new conversation. AugLoop refuses the message of a
  turn of 3.0M characters (`413 payload too large`, which names no message): the session ends a turn of a
  million bytes or more at once then (`message_too_large`), and the handler answers it with the same 400
  (§85 F267).
  **The time limits don't depend on the reasoning level.** A turn at `xhigh` or `max` has the limits of every
  turn of an Office app's agent: 3 hours without a frame (`TURN_SILENCE_MS`), with the session's connection
  kept open and the model contract asked every 5 minutes meanwhile. Don't add a limit that a long silent turn
  can reach: under these limits the 8-house logic puzzle at `max` on `claude-opus-5.5(ppt)` was answered in 1
  run of 1, after 316 s, a turn of Claude Code at `max` on `auto(ppt)` after 143 s, and a turn of Word's agent
  after 27 minutes (§85 F264, §78 H78g). The proxy sends a streaming client an empty chunk every 15 s
  meanwhile. A turn sent at `none` runs at the entry's own level, so a request's `none` goes as `low` on
  `claude-sonnet-5.5(ppt)`, `claude-sonnet-5.6(ppt)`, `claude-opus-5.5(ppt)` and `gpt-6.2-sol(ppt)`
  (`minEffort: "low"`), and as `none` on `auto(ppt)` (§85 F264).
- **One proxy serves the `chat` backend and the Office apps' agents at once; keep it so.** Each
  conversation of the pool has a session and an upstream connection of its own (a Chathub or StreamHub socket
  for each turn, an AugLoop session for each Office conversation), the pool's key has the backend, and nothing
  makes a request wait for another conversation's turn: with three to six conversations at once, over Chathub,
  over StreamHub and over both in one proxy, the turns of a round began within a second and before any of them
  ended, and each reply had the history of its own conversation (§83 F257). What they share is the account's
  state: the turn budget (`awaitTurnBudget` decides one request at a time, and that is all that it
  serializes), the degradation backoff, the allowances' counts, and the sign-in. So module-level state must be
  keyed by the app's backend, and what several conversations can start at the same moment must be shared, not
  repeated: `getTokenForScope` shares one acquisition for a set of scopes, since each Office conversation asks
  for AugLoop's token as its session opens and a browser login has one profile; `getOrCreateAgent` shares one
  provisioning, since two conversations that begin without a cached agent would each create one; and the
  contract's cache keeps the answer of the later ask when an earlier ask's answer arrives after it. `getToken`
  and a scope's acquisition can still start a browser login each at the same moment (Chathub's and AugLoop's
  tokens are of different scopes): that has not been seen, and is not handled (§83 H83b). The check on a live
  account is E-CONCURRENT in `docs/experiments.md`. It begins several conversations at the same moment, where
  operating principle 1 has experiments run one conversation at a time: read its entry before a run.
  In two conversations with PowerPoint's agent that were asked at the same moment, each on its own session,
  each reply had the history of its own conversation (§85 F262). The budget reads each turn from its line
  in the debug log. The lines of two turns that begin in the same millisecond can have the same time and
  the same first words: the budget numbers such lines, and each of them counts (`nth` in `turn-budget.ts`,
  §86 F271). The proxy writes `Turn <n> ended` to the log at the frame or the event that ends a turn of
  the `chat` backend; for a turn that a frame ends, the close of its socket (`WS closed`) comes later, so
  read a turn's end from the first of the two (§86 F273). With 32 conversations on `gpt-5.5` over Chathub
  and 32 on the three agents that began at the same moment, on a premium account, and 30 with 32 on a
  non-premium account, every reply was right and no turn was refused. From the first frame of its socket to
  the last, M365 answered a Chathub turn in about the time of the turn of a conversation that ran alone; for
  two of the 62 conversations on a non-premium account the proxy opened a second session. Larger numbers,
  and turns that take minutes in such numbers, were not tried. Up to these numbers, the limits on an
  account's turns and conversations count them over time, and not at one moment: besides the allowances of
  single models by day and week (§24 F55), on which no model of these runs counts, its turns, which the turn
  budget counts; on a non-premium account also the allowance of the day, which its turns over Chathub lower
  and which is no part of the budget; and the conversations that an account starts on the `chat` backend,
  with an onset at about 75 in 35 minutes (§9 F13), which these runs, with at most 36 over Chathub, don't
  test (§86 F269, F270, F272).
- **M365 stores every conversation, the temporary ones too, and deleting the chat of a `chat` conversation
  ends it.** `disableMemory=1` keeps a conversation out of the web client's sidebar, and M365 stores it:
  `GetChats` with `threadType: "appchat"` and no product lists it, with the chats of the Office apps' agents
  (a conversation of M365 Copilot Chat has a `tone`, an app's chat a `copilotReferenceId`), up to 1,000 a
  page with `syncState` for the next (`core/src/copilot-history.ts`, API doc §8, §83 F258). Without a manual
  deletion, a temporary chat is not deleted any sooner than one that is not temporary. The proxy deletes
  none of the chats of its conversations on the `chat` backend: the server no longer has a conversation
  whose chat is deleted, and the proxy then sends the whole history again in a new conversation, which takes
  one more turn, or one for each part of a long history. It handles the loss as that of an opening too long
  for M365 to keep: when the conversation had opened with a turn of 200,000 characters or more, it sends
  that model's histories in smaller parts for 24 hours (`noteUnkeptOpening`). So the time to delete is after
  a conversation's last turn, and the proxy doesn't know which turn is the last (§83 H83a). It does delete
  the chat of a turn that it sends only for a metering map (`readMetering`), as `scripts/metering.mjs`
  deletes the chat of its own turn. `scripts/delete-conversations.mjs` deletes every conversation of M365
  Copilot Chat and every chat of an Office app's agent (`--dry-run` first; never on an account whose
  owner hasn't asked for it: it deletes the user's own chats too). `DeleteConversation` deletes the
  conversations of one request one after another, about 0.4 s each, and several requests at the same time:
  send 10 a request and several requests at once, and give a request that names more than about 40
  conversations more time than the 15 s that the proxy gives a request of its own deletions.
- **A tool turn is stopped once the model's own `<tool_response>` after a call runs past 2,000 chars**
  (#65, `runBuffered` in `handler.ts`): waiting for M365 to finish let invented continuations run for
  minutes, past pi's timeout. Not at the tag itself: M365 keeps the whole message, Sonnet 4.6 seems to
  follow a short tail as its plan, and stopping at the tag cost it 10% more turns in real pi; the
  2,000-char cap costs none measurable and still ends the runaways (hyp §35 F88, F89). The
  after-the-fact cut stays; the stop only ends the turn sooner. `M365_EARLY_STOP_AFTER` sets the cap
  (`0` = at the tag), `M365_NO_EARLY_STOP=1` opts out.
- **Two default-on retries spend an upstream turn when a tool turn ends without a call.** First, if the
  reply had a tool block the parser couldn't read (a fence never closed, an edit without its markers, a
  tool fence inside another block that never closed; `unreadableToolFence` in `fenced.ts`), the proxy
  asks once, in the same conversation, saying what was wrong and that the model may reply without it
  (`M365_NO_FENCE_RETRY=1` off; hyp §51 F152, §67 F189). When the answer has no call, the client gets
  the first reply, and neither the answer nor its chain of thought (`reasoning_content`): both are about
  the note, which the client never saw ("That `bash` block was part of the README text…"; 17 of 17
  answers to the handler's own re-ask, §68 F190). Otherwise the give-up / confabulation forcing retry
  (`M365_NO_CONFAB_RETRY=1` off, `M365_CONFAB_RETRIES`). Each costs a turn from the F58 bucket, and on
  Opus a priority-access unit. Transport/filter retries (Bing-overflow and `Apology` / `Disengaged` in
  `runBuffered`) run before the re-ask; the forcing retry never follows a re-ask (it would force the
  call the model was just told it could skip), while `strippedTypeMember` runs after and still guards
  any PowerShell call the re-ask returns. The re-ask's evidence is a scripted-model run, a 900-reply
  parser replay and a probe of what the models answer to the note (`scripts/reask-probe.mjs`, §68), not
  a live A/B. On PowerPoint's agent the forcing retry also asks once more when the reply is the agent's
  remark that no change to the presentation was asked for (`documentRemark`, in the item on that agent).
- **The fence scanner nests fences, which CommonMark doesn't; keep that.** Inside an open fence, an
  opener with an info string and at least that fence's length nests, and a bare line at least as long
  closes the innermost (`scanFences`). Same-length nesting keeps a document's ```` ```bash ```` examples
  from running. Longer nesting keeps a call whole when the file it writes holds a four-backtick block:
  GPT-5.6 and GPT-5.5 Think Deeper write a Markdown guide that way, with a heredoc or pi's `write`.
  Read the CommonMark way, the guide's ````` ```` ````` line ended the call, so bash ran the heredoc
  without its `EOF` and the model spent a turn writing the file again (every such call in §67's runs).
  It also ends a ```` ```python ```` block holding a four-backtick example at its own closer, where the
  outer's own ```` ``` ```` used to open a block that held the call after it (#139). A longer opener
  whose closer never comes is read as body after all, as CommonMark reads it, every one still open at
  the end in one more scan: one scan each made a reply that repeats such a line take a scan per line.
  A scan can still push an opener that the scan before read as body, so after 8 scans a longer opener
  no longer nests, as on main (a crafted reply took a scan per repeated unit). Not one that names a
  tool inside a block that isn't one, which is the call after that block, nor one whose run inside a
  tool block holds a closer and an opener (```` ``````write_file ```` stays body and is asked about).
  Exception: a non-empty shell call outside an open heredoc can split a doubled run such as
  ```` ``````bash ```` into the first call's closer and the next tool opener. Only identical adjacent
  parsed calls collapse; a distinct next command remains a second call. Empty first blocks and heredocs
  are not split. A tool fence inside a block that never closed is asked for again, or read when a native
  closer ends it; one inside a block that closed, or inside a ```` ```markdown ```` document, is an
  example and stays prose (hyp §67 F189).
- **The synthetic `reply` tool's block is the model's answer in text, and no call: read it before the
  checks, read the calls with the request's own list and outside the blocks that closed, and ask where a
  tool block could be either.** `M365_INJECT_REPLY_TOOL=1` (or the `reply_tool` framing variant) adds a
  `reply` tool to the tools that the prompt shows, and `claude-sonnet` and `claude-opus-4.8` then write
  nearly every prose answer in a ```` ```reply ```` block, with the answer's code blocks inside it (52 of 53
  and 23 of 23; `gpt-5.5-think-deeper` 1 of 12, §69 F191). The handler builds the shown list once per
  request (`effectiveToolDefinitions`), for the prompt and to know that a ```` ```reply ```` block is the
  proxy's. `parseReply` returns a reply that passes on no call as its text, each block replaced by what it
  holds (`replyToolAnswer`), ahead of the checks on a reply without a call, so the forcing retry, the
  remote-artifact 502, the re-ask for a call that couldn't be read and #172's rule read the answer. Keep
  that order, and keep all of the reply: the text beside a block and a second block are part of the answer,
  so don't pass on the first `reply` call's text in its place. Count where a block ends
  (`unwrapToolTextBlocks` in `fenced.ts`), and don't scan for it: `scanFences` ends a block at the first
  bare fence inside it, and the models open code blocks inside their answer with a bare ```` ``` ```` line
  (20 of 38 answers). Of the bare fences that close no block inside, the last one closes the ```` ```reply
  ```` block when their number is odd, and an even number means that it never closed. One rule ends a block
  earlier: a block that holds no block ends at its first bare fence when a blank line follows that fence.
  The model closed the block there, and a call comes after it (20 of the 33 live replies with a call after a
  block; the other 13 hold a code block and end at their own closing fence), or more of the reply's text.
  Don't ask for a tool block after the blank line: where a sentence and a sample between bare fences come
  after it, the count to the last bare fence takes the block's fence and the sample's opening fence for a
  pair, and the sample's lines go out as the text beside the call (a `claude-sonnet` reply of Dec 13). A
  sample's own opening fence has the sample's first line after it, in each of the 40 live blocks that hold a
  sample and no other block (§69 F191, F192). The words after `reply` on the opening line are the block's
  first line. At the block's own level, skip a block of the other fence character (`~~~` … `~~~`) and a
  `<tool_response>` element whole when they close: the backtick fences inside them are their text, and
  counted, two of them end the block inside a tilde block that follows it, where a guide's `rm -rf dist` is
  then a call, or put its end after the call that an invented result follows (§69 F192). An element closes
  only ahead of the next ```` ```reply ```` opener at the block's level: an opening tag in one block and a
  closing tag in a later one are no element, and skipped as one they take the first block's fence and the
  call between the two blocks with them. Parse the calls with the request's own list, in the reply without
  its blocks that closed (`withoutReplyBlocks`). Don't give the parser the shown list: a block then counts
  as a call, and beside one the parser reads no call that ends in native markup without a closing fence and
  none in the JSON or ```` ```tool_call ```` form, compares a restated call with the block, and the document
  guard counts one call more. Don't give it the blocks that closed either: a tool block inside one is an
  example in the answer. A block that never closed stays in the parser's text as it was written, without its
  samples between bare fences, and a tool block inside it nests. The scanner can still end such a block at a
  place that the count did not take for its end (a closer glued to a line, a fence inside a
  `<tool_response>` element, the bare fence after a longer opener that never closed), and the tool block
  after that place is then a call of the handler's reading. Don't confirm such a call with
  `withReplyOpenersAlone`: that reading has the same lines for the block, so it is no second reading. A call
  that the handler doesn't read in the text ahead of the first block that never closed goes out only where
  the reading without the tool passes on the same calls, as for a closer glued to a line, and otherwise the
  reply is read as without the tool: with the scanner's end for such a block, `rm -rf dist` after "Don't run
  it yet" is a call, where the proxy at `82177f0` asks about it (§69 F194). The blocks that are left out are
  read in three places only: between two copies of a restated call, for the correction that the model wrote
  there (`leftOut`); by the document guard, which measures the text of each block in the block's place, as
  for the same reply written as prose (`textAroundToolCalls`), and counts the tool blocks of the reading
  without the tool where that reading is a document with the handler's first call as its first tool block
  and more tool blocks than the count has (a README in two blocks, an example after each and a sample of
  output at the end has one call for the count, and its `npm install` is an example); and for the text
  beside the call, which is the reply up to the call that was read, with its blocks replaced by their text
  (`textAheadOfFirstToolCall`). What the model wrote after the call, for the next request's note, is found
  in the reply as written (`textAfterFirstToolCall`), and the output ceiling measures the reply as written
  too, so `finish_reason` is the same with the option on and off (§69 F192, F193). The count and the scanner
  place a tool block differently in three forms: a block that never closed and then a tool block; a block, a
  call and a bare fence after the call, which is the call's own closing fence when its opener follows prose
  on its line; and an answer's sample between bare fences. An example and a call have the same fence lines
  there, so don't decide those forms with one reading: the scanner alone runs an answer's example (9 of the
  live answers to "How do I write a fenced code block in Markdown […] Don't run anything"), and the count
  alone returns a call as text. `parseReply` reads such a reply as without the tool too
  (`readWithoutReplyTool`), and where the two readings differ in the calls that go to the client
  (`readsTwoWays`) the handler asks the model once, with the re-ask for a call that couldn't be read. Where
  it can't ask (`M365_NO_FENCE_RETRY=1`, or the reply is itself the answer to a re-ask or a forcing retry)
  it reads the reply as without the tool. Don't pass on a call that only the count has: where the reading
  without the tool passes on none, the handler's call goes to the client only when a reading of the scanner
  has it as its first tool block, in a document or with the words of a block's opening line on a line of
  their own (`withReplyOpenersAlone`), and otherwise the reply is read as without the tool. When the model
  answers the question without a call, the first reply's call is passed on under the same condition, the
  block in question not counted, and otherwise the reply goes out as text: the count then took two tool
  blocks into a block, and the question was about one. Pass that call on only where the reading without the
  tool passes on a call of the reply itself. Where that reading has none (a document, or a reply that it
  returns as text), a request without the option runs nothing of the reply, so the reply goes out as text:
  after "I did not mean to run anything", a guide's last example (`rm -rf dist`) is not run. The cut at a
  `<tool_response>` reads where a block ends in the whole reply and is made only where the cut reply still
  holds a call, and the early stop reads the reply both ways and stops at the earlier of the two places. The
  question costs an upstream turn: those 9 of the 42 distinct answers to that request, and each model that
  was asked live answered that it had not meant to run anything (7 of 7, §69 F194, F195). With
  `M365_ALLOW_MULTI_TOOL` every call of the handler's reading goes out, so don't pass on its calls after
  those that the reading without the tool passes on unless the reading with the words on their own line
  passes on the same calls. Read a text with more than 64 ```` ```reply ```` opening lines as it is written
  (`MAX_REPLY_BLOCKS` in `tools.ts`): `scanFences` reads to the end of the text for each block that never
  closed and ends in a closer glued to a line, and without the limit 2,000 such blocks in 50,000 characters
  take the handler 2.9 s; no live reply holds more than one opening line. Nothing is added to an empty tool
  list, and a request's own tool named `reply`, in any letter case, is that request's, whose calls go to the
  client (`isSyntheticReply`). `scripts/reply-tool-probe.mjs` repeats the runs (E-REPLY).
- **Array/object tool params come back in two shapes; the parser reads both.** The tools block shows
  `edits: <edits>`. Opus writes inline JSON (`edits: [{…}]`); Sonnet 4.6 writes a YAML block list under
  an empty `edits:`, which used to arrive as `edits: []` — 44 of its 47 pi `edit` calls, each a wasted
  round trip (#50). `parseYamlBlockValue` in `fenced.ts` reads the YAML subset models write; keep both
  paths. The bench can't catch a regression here (no array-typed tools), so test with real pi's `edit`.
  Multi-line *strings* have a shape of their own: in a tool whose params are all header lines (no
  body, no edit pair; opencode's `edit` with `oldString`/`newString`) the model writes `oldString: <first
  line>` and the rest of the text below it, so a string value runs on to the next `key:` line (#82). A
  tool with a body still ends its header at the first line that isn't `key:`; don't extend the run-on to it.
- **Claude Code and Codex arrive as `claude-cli/…` / `codex…` user-agents, straight to `/v1/messages` and
  `/v1/responses` or through copilot-api.** The two endpoints (`messages.ts`, `responses.ts`) turn each
  request into one chat-completions request for `handleChatCompletion` and re-emit its stream
  (`chat-events.ts`); keep the M365 side in that one handler. `/v1/models` serves Codex its catalog
  (`codexCatalog`: the brief, direct tools, §47's windows), which Codex 0.157 fetches only with
  `model_catalog_url` + a provider key + `api_key_model_discovery` (§74 F218). Codex 0.173 sends every tool in
  a namespace: the model sees `<namespace>__<name>` (`functions__exec`) and calls go back with their
  `namespace` (F220); `m365/<id>` model names are read as `<id>`. Claude Code 2.1 sends a
  `system` message between turns: it goes as user text, never `<system>` (F217). Its `auto` permission
  mode vets commands with a fresh 142k-character conversation each, so M365 settings pin `acceptEdits` (F216).
  Codex's Code Mode `exec` (`functions__exec` there) runs JavaScript, not a shell: `findShellTool`
  keeps it as the last resort and every shell fence routed to it becomes a nested
  `tools.exec_command` call (`codeModeShellScript`) — don't route fences to it raw or drop the
  wrapper. Through copilot-api, for those user-agents a stream that fails after its 200 ends as
  assistant text (`M365_STREAM_ERROR_MODE`): copilot-api can't parse the error chunk, and Claude Code
  retried the turn ten times, each retry opening fresh conversations. The native endpoints read the
  chunk themselves (`streamErrors: "chunk"`) and answer with their API's error: the handler's status
  when the client doesn't stream, `response.failed` or an `error` event when it does — text there
  would read as a finished turn. Through `/v1/responses`, every custom (freeform) tool has one
  `input` param, so `findShellTool` takes an `input`-only tool for the shell only when its name reads
  like one (never `apply_patch`). Claude Code's `Bash` is Git Bash on
  Windows, so it gets no PowerShell note (`shellDialect` reads it as POSIX). The client's
  `prompt_cache_key` (its session id) scopes the conversation key, on top of the opener and the
  tool names. Their identity lines ("You are a Claude agent, built on Anthropic's Claude Agent
  SDK", "…running in the Codex CLI") and `<system-reminder>` blocks make M365's models refuse ("I'm
  Microsoft Copilot") — not Disengage. `M365_HARNESS_PROMPT=clean|lean` strips them (`harness.ts`;
  Sonnet 5 in Claude Code 0/3 → 6/6). See docs/claude-code-codex.md, docs/hypotheses.md §39, §74.
- **Account degradation is THREAD-rate, not message-count** (docs/hypotheses.md §9 F13).
  Microsoft throttles *conversations started*, not messages sent — the per-conversation
  counter resets each thread. A bench that opens one fresh conversation per task burns the
  thread budget fast; a real pi session (one long thread, many messages) is fine. When
  everything starts empty-503-ing, it's thread-throttle, **not** the Disengaged content
  filter (check: no `messageType:"Disengaged"` → it's throttle). **It is explicit on the wire:**
  the final `type:2` item says `result.value:"Throttled"`, `errorCode:"PerUserThrottled"`, and
  the proxy now returns 429 `m365_throttled` without retrying (#35). ~190 fresh threads in a
  day tripped it on the premium account. The bench and phase-sweep stop at the first throttled
  task, and `TASK_GAP` paces bench tasks. F58's per-turn bucket fits the onsets better than any
  thread count, and by it a busy pi session drains the account too: every turn takes one, mid-thread
  or not. `M365_AVOID_THROTTLING=1` waits for that bucket: the bench before each task, the proxy
  before each upstream turn, inside the open stream (§37). The model is `packages/core/src/turn-budget.ts`;
  `scripts/bench/turn-budget.mjs` re-exports it, so tune it in one place. **A fresh login does NOT clear it:** the throttle is
  keyed on the account's `oid`, which a new token keeps (API doc §2/§7, hypotheses §11 H-R1 —
  F13's "fresh login clears it" was n=1 and confounded with a rest), so the proxy's degradation backoff
  replaced the old auto-reauth. The throttle ends by itself: an end 60 to 75 minutes after its first
  refused turn fits every `PerUserThrottled` case timed so far (§24 F58, #237), with or without turns sent
  meanwhile. Space experiment runs; don't loop new conversations.
- The `nativeclient` OAuth redirect bounces to `/common/wrongplace`; the auth code is
  scraped from the navigation request, not a settled URL.

## Verifying changes end-to-end

```sh
# proxy smoke + tool call + multiturn (run unsandboxed, inside nix develop):
nix develop --command bash -c 'M365_DEBUG=1 node scripts/proxy-verify.mjs --tools --multiturn --model=claude-sonnet'
```

`--tools` is load-bearing — without it no tools are sent and "NO TOOL CALL" is the
correct result, not a failure. Use a **Claude** model: those route agent-less,
which is the path that tool-calls (~5s). The `m365-copilot` default resolves to
the magic tone, which does not tool-call right now and confabulates "no
file-reading tool is available to me" — that is upstream's current state, not a
regression, so don't chase it (re-confirmed 2/2 on 2026-09-21; §9 F-route).
On a non-premium account, which is refused every Claude tone (§49 F146), use
`--agent --tools --multiturn --model=gpt-5.5-think-deeper` (passed on 2026-12-23).

## Conventions

- Conventional Commits (`fix:`, `feat:`, `docs:`, `chore:`, `build:`). No `Co-Authored-By` lines.
- Small, focused files; handle errors explicitly; prefer immutable updates.
