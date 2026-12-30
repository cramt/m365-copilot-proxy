# Claude Code and Codex

> **Status: experimental; first live runs Nov 10 2026** (Windows 11, premium account, three runs
> per arm, so read the numbers as direction, not rates). The path works end to end and never tripped
> `Disengaged`. What failed was the model: M365's Claude models often refuse to act as Claude Code
> or the Codex CLI ("I'm Microsoft Copilot…"), reading the harness's identity lines and
> `<system-reminder>` blocks as an injection. `M365_HARNESS_PROMPT=lean` strips those. With it,
> Claude Code on `claude-sonnet-5` solved 6/6, against 0/3 without it. Codex still refuses about one
> task in three. Details: [hypotheses §39](hypotheses.md) F102–F104.
>
> **Dec 5 2026: no gateway needed.** The proxy serves both clients' APIs itself. Live, one task each:
> Codex 0.157 on `gpt-6.2-sol` (3 M365 turns), the Codex app's engine (0.173, Code Mode) on
> `claude-sonnet-5` (3 turns) and Claude Code 2.1.337 on `claude-sonnet-5` (4 turns) solved theirs
> ([hypotheses §74](hypotheses.md)).

Claude Code only speaks the Anthropic Messages API. Codex only speaks the OpenAI Responses API: it
dropped `wire_api = "chat"` in February 2026
([openai/codex#7782](https://github.com/openai/codex/discussions/7782)). The proxy serves both: each
request becomes the chat turn any other client's would, and the turn's stream comes back live in the
client's own events.

```
Claude Code ── Anthropic Messages (/v1/messages) ──┐
                                                    ├─▶ m365-proxy ──▶ M365 Copilot
Codex ─────── OpenAI Responses (/v1/responses) ────┘
```

[copilot-api](https://github.com/caozhiyuan/copilot-api) (npm `@jeffreycao/copilot-api`) still works
as a translator in front, with the proxy as an OpenAI-compatible provider
([Setup through copilot-api](#setup-through-copilot-api)). Going direct removes a hop with failure
modes of its own: it refuses Codex's hosted tools with a 400, appends "Tool Call Tips" that contradict
the shell routing, and can't read the proxy's error chunks.

## Setup

Installing everything from scratch, with Windows and macOS commands and whether you need the
copilot-api repo (you don't): [setup.md](setup.md). The steps below are the reference.

**1. Start the proxy on a port other than 4141.** copilot-api also defaults to 4141.
`M365_HARNESS_PROMPT=lean` removes what the models refuse (see
[What the proxy does](#what-the-proxy-does-for-these-clients)), and `M365_AVOID_THROTTLING=1` paces
turns before the account's throttle trips:

```sh
M365_HARNESS_PROMPT=lean M365_AVOID_THROTTLING=1 M365_DEBUG=1 m365-proxy 4143
```

On a managed Windows PC (Entra-joined, Intune) the one-time sign-in can be silent. If the Chrome
policy `CloudAPAuthEnabled` is on, Chrome signs in with your Windows account. Set
`M365_ENABLE_INTERACTIVE_APPROVAL=1`, `CHROMIUM_PATH` to `chrome.exe`, and `M365_LOGIN_UA` to a
Windows Chrome user agent; the default is a Linux one. On Windows `CHROMIUM_PATH` is required, because
the proxy finds a browser with `command -v`. Edge doesn't work when policy forces browser sign-in
(`BrowserSignin=2`): Playwright never gets a window.

**2. Claude Code** (`.claude/settings.json`, or a file passed with `--settings`):

```json
{
  "env": {
    "ANTHROPIC_BASE_URL": "http://127.0.0.1:4143",
    "ANTHROPIC_AUTH_TOKEN": "not-needed",
    "ANTHROPIC_MODEL": "claude-sonnet-5",
    "ANTHROPIC_DEFAULT_HAIKU_MODEL": "claude-sonnet-5",
    "CLAUDE_CODE_SUBAGENT_MODEL": "claude-sonnet-5",
    "DISABLE_NON_ESSENTIAL_MODEL_CALLS": "1",
    "CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC": "1",
    "CLAUDE_CODE_ENABLE_PROMPT_SUGGESTION": "false",
    "CLAUDE_CODE_ENABLE_AWAY_SUMMARY": "0",
    "CLAUDE_CODE_TOTAL_TOKENS_REMINDER": "off",
    "CLAUDE_CODE_MAX_RETRIES": "1"
  },
  "permissions": { "defaultMode": "acceptEdits" }
}
```

Run it with a lean toolset, `claude --tools "Bash,Read,Edit,Write"` (why: step 3 of
[Setup through copilot-api](#setup-through-copilot-api), which also has the notes on which model to
pick; here the IDs have no `m365/` prefix). `ANTHROPIC_AUTH_TOKEN` is the proxy's `M365_PROXY_KEY`
when it has one. Keep the permission mode off `auto`: there Claude Code has the model vet each
command it can't approve on its own, and on M365 every check is a fresh conversation with a
~140k-character prompt ([F216](hypotheses.md)). Claude Code also sends the API key it holds for
Anthropic, in `x-api-key`, to whatever base URL it's given; the proxy reads that header only when no
bearer token came, to compare it with its own key, and doesn't log it.

**3. Codex** (`~/.codex/config.toml`):

```toml
model = "gpt-6.2-sol"
model_provider = "m365"
web_search = "disabled"

[model_providers.m365]
name = "M365 Copilot (m365-copilot-proxy)"
base_url = "http://127.0.0.1:4143/v1"
wire_api = "responses"
model_catalog_url = "http://127.0.0.1:4143/v1/models"
experimental_bearer_token = "not-needed"   # the proxy's M365_PROXY_KEY, when it has one
request_max_retries = 1
stream_max_retries = 1
stream_idle_timeout_ms = 900000

[features]
api_key_model_discovery = true
```

The catalog is what fits Codex to M365. Every model gets a three-sentence brief as its
instructions instead of Codex's own ~40k-character prompt, which M365's models refuse to play; direct
tools, not Code Mode; and the context window M365 keeps whole, 450,000 tokens for Claude and 225,000
for the rest, with others for the [`(word)`](../README.md#words-copilot-agent-as-a-backend-word),
[`(excel)`](../README.md#excels-copilot-agent-as-a-backend-excel) and
[`(ppt)`](../README.md#powerpoints-copilot-agent-as-a-backend-ppt) models
(Codex compacts at 90%). Codex 0.157 fetches a custom provider's catalog only with
`model_catalog_url`, a provider key (`experimental_bearer_token` or `env_key`) and the
under-development `api_key_model_discovery` feature, which it warns about at startup; newer Codex
also finds one by itself at an `https` base URL ([F218](hypotheses.md)). `codex debug models` shows
whether it took, without a turn. A Codex that can't fetch it can read the same JSON as a file:
`curl "http://127.0.0.1:4143/v1/models?client_version=0" -o m365-models.json`, then a top-level
`model_catalog_json` pointing at it. The `M365_CODEX_*` variables change the catalog
([README](../README.md#environment-variables)).

**Model names: the catalog's are bare.** The proxy's catalog lists `gpt-6.2-sol`, not
`m365/gpt-6.2-sol`. A `config.toml` or saved thread that still names `m365/<id>` (copilot-api's
names) is served all the same, since the proxy reads `m365/<id>` as `<id>`, but Codex finds no catalog
entry for it ("Model metadata for 'm365/gpt-6.2-sol' not found. Defaulting to fallback metadata")
and sends its own bundled prompt and tools instead of the brief. Name models bare with
`model_catalog_url`; to keep `m365/<id>` names, use a static `model_catalog_json` whose slugs carry
the prefix.

**Tools: direct mode sends fourteen.** Under the default `tool_mode: "direct"`, Codex 0.178 sent 14
tools (`exec_command`, `write_stdin`, `apply_patch`, `view_image`, `list_agent_models`,
`request_user_input`, five `multi_agent_v1` tools and three `goals` tools), `multi_agent_version:
null` notwithstanding; `M365_CODEX_TOOL_MODE=code_mode_only` sent two (`exec`, `wait`). Fourteen is past
the ~12 tools at which M365 starts to disengage on the agent path
([api §9](m365-copilot-api.md#the-disengaged-filter)), which GPT-6.x and Opus take on tool requests.

Codex's hosted tools (`web_search`, `tool_search`, `image_generation`…) are dropped, since nothing
runs them here, so a GPT-5.5 model name no longer breaks a request. On Windows pick
`-s workspace-write`; the first command in a new workspace waited about four minutes while Codex set
up its sandbox, and the next ones ran at once ([F219](hypotheses.md)).

**The Codex app** (Codex 0.173 inside) goes direct the same way: point the provider's `base_url` at
the proxy and keep the app's settings from step 5 of
[Setup through copilot-api](#setup-through-copilot-api) (`requires_openai_auth = true` with
`experimental_bearer_token`, one provider, a top-level `model_catalog_json`). A catalog built from
copilot-api's keeps working: the proxy reads `m365/<id>` as `<id>`, so model names and saved threads
carry over. Keep its Code Mode entries there: Code Mode hides the app's plugin and MCP tools behind
`exec`, and direct tools would send M365 every one of them (for an app that fetches the proxy's
catalog instead, start the proxy with `M365_CODEX_TOOL_MODE=code_mode_only`). The engine sends every tool in a namespace
(`functions.exec`); the model sees `functions__exec`, and its calls go back in their namespace
([F220](hypotheses.md)).

## Setup through copilot-api

Step 1 above (the proxy) applies here too.

**2. Add the proxy to copilot-api as a provider.** Edit `config.json`
(`~/.local/share/copilot-api/`, or the directory given to `--api-home`):

```json
{
  "providers": {
    "m365": {
      "type": "openai-compatible",
      "baseUrl": "http://127.0.0.1:4143",
      "apiKey": "not-needed",
      "models": {
        "claude-sonnet": { "contextWindow": 1000000, "maxOutputTokens": 32000 },
        "gpt-5.5-think-deeper": { "contextWindow": 1000000, "maxOutputTokens": 32000 }
      }
    }
  }
}
```

Then run `npx @jeffreycao/copilot-api@latest start`. With a provider configured it starts
in provider-only mode, so you don't need a GitHub Copilot login. Models appear as
`m365/<model id>`.

**3. Claude Code** (`.claude/settings.json`):

```json
{
  "env": {
    "ANTHROPIC_BASE_URL": "http://localhost:4141",
    "ANTHROPIC_AUTH_TOKEN": "not-needed",
    "ANTHROPIC_MODEL": "m365/claude-sonnet",
    "ANTHROPIC_DEFAULT_HAIKU_MODEL": "m365/claude-sonnet",
    "CLAUDE_CODE_SUBAGENT_MODEL": "m365/claude-sonnet",
    "DISABLE_NON_ESSENTIAL_MODEL_CALLS": "1",
    "CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC": "1",
    "CLAUDE_CODE_ENABLE_PROMPT_SUGGESTION": "false",
    "CLAUDE_CODE_ENABLE_AWAY_SUMMARY": "0",
    "CLAUDE_CODE_TOTAL_TOKENS_REMINDER": "off",
    "CLAUDE_CODE_MAX_RETRIES": "1"
  }
}
```

Run it with a lean toolset:

```sh
claude --tools "Bash,Read,Edit,Write"
```

By default Claude Code offers 27 tools: about 90k characters of tool definitions on top of
a 14k-character system prompt. That is far past the ~12 tools at which M365 starts to
disengage (on the agent path,
[api §9](m365-copilot-api.md#the-disengaged-filter)). The lean set is 4 tools, about 17k
characters, the same count as pi. Add `WebSearch`/`WebFetch` only if you want them (see
[Search](#search)).

Which model: on a premium account, `m365/claude-sonnet-5` (Sonnet 5 on the paid scenario, with no
priority-access budget) solved 6/6 live with `M365_HARNESS_PROMPT=lean`. On a non-premium account, which
is refused every Claude and GPT-6.x model on the `chat` backend, use `m365/gpt-5.6-think-deeper` in place
of the examples' models, or one of the `(word)` models, such as `m365/claude-sonnet-5.5(word)`
([Word's Copilot agent](../README.md#words-copilot-agent-as-a-backend-word) answers such an account on
Claude and GPT-6.x models). Of those, `auto(word)` has been run in Codex and `claude-sonnet-5.5(word)` in
Claude Code, each on one small task that it solved, on a premium account ([hypotheses §78 F242](hypotheses.md)).
The `(excel)` models are served the same way
([Excel's Copilot agent](../README.md#excels-copilot-agent-as-a-backend-excel)): on a task of that kind
`auto(excel)` was run in both clients, `claude-sonnet-5.5(excel)` in Claude Code and `gpt-5.6(excel)` in
Codex, and each solved it, on a premium account ([§82 F255](hypotheses.md)).
So are the `(ppt)` models
([PowerPoint's Copilot agent](../README.md#powerpoints-copilot-agent-as-a-backend-ppt)): on a task of that kind
`auto(ppt)` was run in both clients, `claude-sonnet-5.6(ppt)` in Claude Code and `gpt-6.2-sol(ppt)` in Codex,
and each solved it, on a premium account ([§85 F266](hypotheses.md)). On a non-premium account the agent
serves each turn as `Gpt62Sol`, the ID of its GPT-6.2 Sol entry, under `auto(ppt)` and `gpt-6.2-sol(ppt)`.
GPT-5.6 Think Deeper was tested in both clients, though only on a premium
account (below). `claude-opus` (Opus 5.5) and `claude-sonnet-5.5` spend small daily
budgets (40 and 80 turns), shared with your own Copilot Chat use, and every tool call is a turn.

GPT models need more care ([F105](hypotheses.md), §40):
- On Nov 10, `gpt-6.1-sol`, `gpt-6-sol`, `gpt-6-think-deeper` and `gpt-5.5-think-deeper` refused every
  prompt with `InputTokenLimitExceeded` ("prompt is too long"), even a 46-character one. Neither the
  prompt nor the tone was the cause: GPT-6.1 Sol is refused under the old included scenario and GPT-6 and
  GPT-5.5 Think Deeper with the Bing plugin attached. The proxy now re-sends such a refusal once without
  Bing and remembers that for the model; `M365_TRANSPORT=streamhub` moves every model of the `chat`
  backend to the new web client's transport and scenario, where all four answer. A refusal that survives
  both fails fast with a 400 `context_length_exceeded`.
- Best GPT result: `gpt-6.1-sol` over StreamHub (`M365_TRANSPORT=streamhub`), Codex 7/7 at 2.1
  M365 turns per task (Nov 11).
  `gpt-5.6-think-deeper`: Claude Code 3/3 and Codex 5/8. Without the tool agent GPT models need the
  user-voice framing and no code interpreter, or they work in their own cloud sandbox (`/mnt/data`)
  instead of yours: `M365_FRAMING_VARIANT=relay_batch M365_NO_CODE_INTERPRETER=1 M365_NO_IMAGE_GEN=1`.
  Leave the first out if you use the `(word)`, `(excel)` or `(ppt)` models too, whose framing it replaces:
  the `chat` backend's models from GPT-6 on, and `gpt-5.6-think-deeper`, take `relay_batch` by default.
  `gpt-5.6`, `gpt-5.5` and `gpt-5.5-think-deeper` (`m365/think-deeper`) don't: for those run a second proxy
  that sets it.
- In Codex, don't name a GPT-5.5 model: Codex then adds its hosted `tool_search` tool, which copilot-api
  rejects. `m365/think-deeper` is the same tone under a name Codex doesn't know.
- For Codex's commentary between steps (the sentence its own models write before a command), set
  `M365_NARRATE=sentence`: the framings otherwise ask for the command alone, and GPT-6.2 Sol then rarely
  writes any ([hypotheses §60 F166](hypotheses.md)).
- To keep M365 from searching your OneDrive and SharePoint on its own and answering from those files
  instead of the ones Codex reads, set `M365_WORK_IQ=0` (premium accounts; [hypotheses §64 F182](hypotheses.md)).
- For a long context, the Cowork and Code backends (on by default) read about three times as much per
  turn as Chat's GPT-6.x, at a charge to your Copilot credits on every turn:
  `m365/claude-opus-5.5(cowork)_640k_credit`, and `m365/gpt-6.2-sol-substrate(cowork)_885k_credit` while the
  runtime's catalog lists it ([Backends](../README.md#backends-chat-cowork-and-code),
  [hypotheses §48](hypotheses.md)). Live: a Codex Responses request and a Claude Code Messages request
  through copilot-api, and an Opus 5.5 bash tool call; not yet benched. Word's agent answered a turn of
  854k tokens on `m365/gpt-6.1-sol(word)` and `m365/gpt-5.6(word)`, whose turns count on no allowance
  ([README](../README.md#words-copilot-agent-as-a-backend-word)). Neither has been run in Codex or Claude Code.

**4. Codex** (`~/.codex/config.toml`):

```toml
model = "m365/claude-sonnet"
model_provider = "m365"
web_search = "disabled"
model_instructions_file = "/path/to/m365-brief.txt"   # optional, see below

[model_providers.m365]
name = "m365 via copilot-api"
base_url = "http://localhost:4141/v1"
env_key = "M365_GATEWAY_KEY"   # any non-empty value; export it
wire_api = "responses"
request_max_retries = 1
stream_max_retries = 1
stream_idle_timeout_ms = 900000   # Cowork/Code turns at high effort can run past 5 minutes
```

`model_instructions_file` replaces Codex's own ~40k-character instructions, which are written for GPT
and name the Codex CLI throughout. A three-sentence brief with no identity cut Codex's M365 turns per
task from 5.3 to 2.3 live, but didn't stop the remaining refusals. The brief used:
"I'm working on a project in the current directory of my computer. My terminal tools run the commands
and file edits you ask for, and I send you back their output. Please work through the task step by step
with those tools, and finish with a short answer."

`web_search = "disabled"` is required for now. Through an OpenAI-compatible provider,
copilot-api rejects Codex's hosted search tool with a 400 ("Responses Messages fallback
does not support tool 'web_search'"). On Windows, Codex's default read-only sandbox
refused to start even `echo`; pick `-s workspace-write` (or wider) for real work.

Codex 0.160+ can load copilot-api's catalog (`model_catalog_url =
"http://localhost:4141/models"`), which puts gateway models in Codex **Code Mode**. The
proxy handles both modes; see below.

**5. The Codex app** (Desktop, on Codex 0.169) needs copilot-api 2.9.7 or later and three more
settings ([hypotheses §41](hypotheses.md)):

- **copilot-api 2.9.7 or later.** The app adds context of its own to a turn, such as its page snapshot
  (`agent.codex_apps_open_page`), as `function_call_output` items with a `namespace` and a `name` but no
  `call_id`. Earlier versions reject the whole request with "function_call_output.call_id is required";
  2.9.7 sends those items as user text (copilot-api #500). If your npm registry serves an older version,
  build a release tag ([setup.md](setup.md), step 3) (F124).
- **Your ChatGPT account.** With `requires_openai_auth = false` (the default, `env_key` included) the
  app's account menu shows the provider's name instead of your account and hides Remote. Set it to
  `true`, with a placeholder bearer, so Codex doesn't send your ChatGPT token to the gateway:

  ```toml
  [model_providers.m365]
  requires_openai_auth = true
  experimental_bearer_token = "not-needed"   # instead of env_key
  ```

  `requires_openai_auth = true` on its own sends the ChatGPT access token. With `env_key` and the
  variable unset (a shell opened before you exported it), 0.169 sends no request at all. copilot-api
  with no `auth.apiKeys`, on loopback, accepts any bearer and forwards only `accept` and `user-agent`
  upstream (F113).
- **Models and context windows.** 0.169 has no `model_context_window`: a model's window is its catalog
  entry's `context_window`, and Codex compacts at 90% of it. With no catalog the app lists the GPT
  models it ships with, not `m365/*`, so no Claude. copilot-api's `/models` serves a Codex catalog
  (to a `codex…` User-Agent) with `m365/<id>` Code Mode entries, Claude included. By default it caps
  that catalog at 1 MiB and drops some models by name (2.9.12 served 18 of 53 entries here);
  `x-full-model-catalog: true` returns all of it. An entry copied from an upstream model of the same
  name, such as `m365/gpt-6.1-sol`, also carries that model's window (272,000), not the route's.
  `node scripts/codex-catalog.mjs --all --out=~/.codex/m365-models.json` asks for the full catalog,
  keeps the models `/v1/models` advertises, and windows each by the gateway's advertised window.
  Use explicit `MODEL[=WINDOW]` arguments for a smaller picker or
  [per-model context overrides](setup.md#long-context-catalog). The script sets `context_window` and
  `max_context_window`; point a top-level `model_catalog_json` at the output file. A top-level catalog
  applies to every provider and overrides both discovery and `model_catalog_url` (F114).
  For `m365/*` models, 225,000 for GPT-6.x and 450,000 for Claude make Codex compact before M365
  summarizes or drops turns (hypotheses §47). For the `(word)` models it takes 375,000 (`auto` and Claude),
  388,000 (`gpt-6.2-sol`) and 650,000 (the other GPT ones, §78 F234). The proxy's own catalog gives the
  `(excel)` models 375,000 (`auto` and Claude) and 650,000 (the GPT ones). On `auto(excel)` and
  `claude-sonnet-5.5(excel)` Codex then compacts before the agent's summary; whether it does on the
  other `(excel)` models isn't known (§82 F254, H82f). The same catalog gives the `(ppt)` models the same
  two windows, 375,000 (`auto` and Claude) and 650,000 (`gpt-6.2-sol`); whether PowerPoint's agent
  summarizes a long conversation isn't known (§85 F267). Name these windows after `--all` too
  (`'m365/auto(word)=375000'`): the window that it takes from `/v1/models` is what one turn can hold.
- **One provider for every model.** The app saves the model you last picked as `model` in
  `config.toml`, without its provider. With a second provider, picking one of its models breaks new
  threads: copilot-api answers "This model does not support the responses endpoint". Put the other
  backend behind copilot-api as a provider too, and map its bare model names with `modelMappings`
  (`"<model>": "<provider>/<model>"`). Threads keep the provider they started with (F115).

## What the proxy does for these clients

- **It speaks their APIs.** `/v1/messages` and `/v1/responses` turn each request into one
  chat-completions request for the same handler as any client's, and send its stream back live as
  Messages or Responses events: the chain of thought as a thinking block or reasoning summary, the
  text, each tool call. Codex's freeform `apply_patch` becomes a function with one `input` string and
  goes back as a `custom_tool_call`; its hosted tools are dropped; `previous_response_id` gets a 400,
  since Codex sends the whole conversation (`store: false`). A tool in a namespace, as Codex 0.173
  sends them all, is `<namespace>__<name>` to the model and goes back in its namespace, and
  copilot-api's `m365/<id>` model names are read as `<id>`. Claude Code's `system` messages between
  turns go as user text ([F217](hypotheses.md)), its session id (`metadata.user_id`) keys the
  conversation, and its effort is the Cowork/Code runtime's, the level that a `(word)`, `(excel)` or `(ppt)`
  turn carries, or on Chat the thinking level of a tone that has levels. `/v1/messages/count_tokens` estimates
  (4 UTF-8 bytes a token, leaving out base64 images and documents, which go up as attachments), and
  `/v1/models` answers an `anthropic-version` request with Anthropic's
  list and Codex with its catalog. Neither endpoint keeps state of its own.
- **Errors are their APIs' errors.** A request that doesn't stream gets the handler's status (a 429
  with its `Retry-After`, a 400 for a prompt too long); one that streams ends in `response.failed` or
  an `error` event (`rate_limit_error` for a throttled turn). `M365_STREAM_ERROR_MODE` and the
  user-agent's assistant-text errors are for clients behind a gateway, not these endpoints.
- **Images in tool output reach the model.** An image a tool returns (Claude Code's `Read` of a PNG,
  Codex's `view_image`) goes up with the turn that carries the result, as a user's image does. That is the
  `chat` backend: the agent runtime and the Office apps' agents (those of Word, Excel and PowerPoint) take no
  images.
- **No output cap.** Messages' `max_tokens` and Responses' `max_output_tokens` are accepted and not
  applied, like Chat Completions' `max_tokens`: M365 has no such setting. The proxy only marks an answer
  at Chat's ~12k-character ceiling as cut off (`stop_reason: max_tokens`, `status: incomplete`).
- **Shell routing knows their shells.** Claude Code's `Bash` was always caught. Codex's
  `exec_command` (unified exec) and `shell_command` are new. Before this, a ```` ```bash ````
  reply to Codex produced no tool call at all.
- **Codex Code Mode.** There the one shell-like tool, `exec` (`functions__exec` through
  copilot-api), runs **JavaScript** in a V8 isolate, and a raw ```` ```bash ```` body is a
  SyntaxError.
  - The proxy shows the model that tool as an ordinary shell. Its 11k-character
    JavaScript API description is not passed on.
  - Each shell block is wrapped as a nested `await tools.exec_command({ cmd })` call that
    prints the command's output (`codeModeShellScript`).
  - Transcripts and result labels show the original command, not the wrapper.
  - A body that is already Code Mode JavaScript passes through untouched.
- **Claude Code on Windows.** Its `Bash` tool runs Git Bash ("not cmd.exe or
  PowerShell"), so the proxy no longer tells the model that `Bash` runs PowerShell.
  ```` ```powershell ```` blocks go to Claude Code's own `PowerShell` tool when it has one.
- **Sessions are keyed on the client's session id.** copilot-api passes Claude Code's and
  Codex's session ids as `prompt_cache_key`. Codex opens every session in a repo with the
  same environment message, which used to merge separate sessions into one M365
  conversation. Subagents share their parent's session id, so the first user message
  stays part of the key, and so do the request's tool names (as for every client): a
  tool-less side request gets a conversation of its own.
- **copilot-api's "Tool Call Tips" are removed.** For Codex, the gateway appends
  instructions to write JavaScript for `functions__exec` and says `exec_command` doesn't
  exist. That contradicts the shell routing, so the proxy strips the block.
- **Errors end the turn instead of triggering retries.** After a streaming response's
  HTTP 200, the proxy reports a failure (Disengaged, throttle, priority-access wall) as an
  OpenAI-style `error` chunk. copilot-api can't parse that chunk. Claude Code saw "API
  Error: 500 Unexpected token 'd'…" and retried 10 times in ~150 s, and every retry of a
  Disengaged turn opens fresh M365 conversations. For `claude-cli/…` and `codex…`
  user-agents the proxy now sends the reason as the assistant's text
  (`[m365-proxy: disengaged] …`) with `finish_reason: "stop"`. Nothing retries: one
  failed turn costs 2 M365 turns (the proxy's own F22 retry) instead of ~22.
  `M365_STREAM_ERROR_MODE=text|chunk` forces either behaviour for any client.
- **The harness's identity and reminders can be stripped (`M365_HARNESS_PROMPT`, off by default).**
  Even with `--system-prompt-file`, Claude Code sends Anthropic's billing header, "You are a Claude
  agent, built on Anthropic's Claude Agent SDK." and `<system-reminder>` blocks in the user turn, one of
  which names the model ID. M365's models answer that they're Microsoft Copilot and refuse. `clean`
  drops those lines and blocks, plus Claude Code's and Codex's own "You are …" lines; the environment
  and date reminders are kept as plain text. `lean` also cuts each tool description to ~700
  characters, so Bash keeps its Git Bash line and loses the git and PR protocol. Claude Code's first
  turn goes from 17.2k to 5.1k characters.
- **Smaller fixes from the live runs (any client).** A sub-1000 value for a parameter the tool's
  schema documents in milliseconds is read as seconds: GPT-5.6 wrote `Bash` `timeout: 30`, Claude Code
  backgrounded every command after 1 s, and `claude -p` never exited. M365's canned
  "Sorry, it looks like I can't chat about this" (`contentOrigin: "Apology"`) is retried once in a fresh
  conversation, like a Disengage. A turn refused as `InputTokenLimitExceeded` fails fast with a 400.

## Search

Disabling Codex's hosted `web_search` doesn't rule out search:

- **Claude Code `WebSearch`.** With copilot-api's `messageApiWebSearchModel` set to `""`,
  the search sub-request falls through to the proxy as plain, tool-less chat. On the real
  proxy that is an agent-less turn, and those always carry M365's built-in Bing plugin.
  The routing is checked; real M365 answers are not.
- **Codex standalone search.** Set `supports_standalone_web_search = true` on the provider
  and `web_search = "live"`. Unless Codex loads copilot-api's catalog (whose
  `use_responses_lite` turns it on), also set `[features] standalone_web_search = true`.
  Codex then drops the hosted tool and gives the model a `web.run` function. It runs
  searches itself through copilot-api's `/v1/alpha/search`, and that needs either a
  `codex` (ChatGPT) or Copilot login, or an `openai-responses` search provider.
- **Planned:** a search-only `/v1/responses` in this proxy, backed by one Bing-grounded
  M365 turn, as that provider for both clients.

## Known limits

- **The models refuse the harness.** Live, no turn disengaged; the failures were the model saying it is
  Microsoft Copilot with its own sandbox, not Claude Code or the Codex CLI. Without
  `M365_HARNESS_PROMPT` Claude Code solved 1/3 (Sonnet 4.6) and 0/3 (Sonnet 5); with `lean`, Sonnet 5
  solved 6/6. Codex solved 2/3 in every arm. Its remaining refusals quote the proxy's
  `<harness_system_prompt>` wrapper and Codex's PTY tools (`exec_command`, `write_stdin`)
  ([F103](hypotheses.md)).
- **Quota.** A headless run of these small tasks cost one conversation and 2–5 M365 turns. Every turn
  draws on the account's throttle bucket (~100 turns, refilled at ~1.6 a minute); once it runs dry,
  `PerUserThrottled` refuses everything for about an hour, and a fresh login doesn't help. Run the
  proxy with `M365_AVOID_THROTTLING=1`. Fan-out to subagents spends the bucket fastest (issue #94).
  Opus 5.5 and Sonnet 5.5 also have small daily budgets, shared with your own Copilot Chat use.
- **Thread budget ([F13](hypotheses.md)).** A headless session opens one M365
  conversation, plus one per `WebSearch` call and one per subagent
  ([F101](hypotheses.md)). Compaction and `WebFetch` summaries open more, and so may
  interactive-mode extras such as titles, prompt suggestions and recaps; those haven't
  been measured. The settings above turn off the avoidable ones.
- **One tool call per turn, and on the `chat` backend about 3k output tokens per turn.** A
  large `Write` or heredoc gets cut off there. Codex's `apply_patch` isn't used; edits go
  through the shell.
- **M365 deletes `[word]:` from a reply's final text** ([F111](hypotheses.md)): `[regex]::Replace(`
  becomes `:Replace(`, a Python `-> list[str]:` loses the token and the line break after it. Before the
  fix, Codex's in-place PowerShell edits emptied the file 4 times in 4. The proxy now
  restores the text from the streamed deltas, asks for full dotted .NET type names on Windows, and won't
  run a PowerShell command that still lost one (it asks again, then answers 502 `damaged_tool_call`).
  A short reply without deltas can still carry a broken Python/JS line; the model usually sees the
  syntax error and fixes it.
- **Estimated token counts.** M365 reports none, so the proxy estimates them (4 UTF-8 bytes a token;
  `M365_REPORT_USAGE=0` for zeros), and the harness sees its context fill and compacts at the window it
  assumes for the model. The proxy sends only new messages per turn, and M365 holds the conversation
  (600 messages each); a history replayed into a fresh conversation goes up in parts M365 keeps
  (`M365_TURN_CHUNK_BYTES`, hypotheses §47).

## Checking it without quota

```sh
pnpm build
node scripts/gateway-fake-m365.mjs 4143      # the real proxy, M365 turn faked
claude -p "Say hello from the shell." --tools "Bash,Read,Edit,Write" --allowedTools "Bash(echo hello-from-m365)"
codex exec "Say hello from the shell."
```

With the settings of [Setup](#setup) both clients reach the fake directly. Through copilot-api,
start it too (`npx @jeffreycao/copilot-api@latest start`, provider "m365" → http://127.0.0.1:4143)
and point the clients at it instead.

The fake answers with a ```` ```bash ```` block, then `done` once the tool result
arrives. It has the `chat` backend only: an ID of another one, such as `claude-sonnet-5.5(word)`,
gets a 400. Each prompt the proxy would have sent is written to `gateway-fake-m365-out/`.
`FAKE_MODE=disengaged` makes every turn Disengage, to check the error path, and `FAKE_REPLY` sets
the first answer (a `python -c` block brings out Claude Code's command vetting in `auto` mode, F216).
`scripts/harness-check.mjs --cooldown=0` (below) also runs against the fake.

## Running the open questions live (hypotheses §39: H39a–c)

These need a signed-in account and spend real conversations: about 12 in total, spaced
out (F13). Run them one at a time.

1. **Start the proxy** with a debug log and frame dumps.
   `M365_ENABLE_INTERACTIVE_APPROVAL=1` opens a browser for a one-time sign-in when no
   token is cached:

   ```sh
   M365_DEBUG=1 M365_DUMP_FRAMES=1 M365_ENABLE_INTERACTIVE_APPROVAL=1 m365-proxy 4143
   ```

   In PowerShell, set them first (`$env:M365_DEBUG='1'`, and so on).

2. **Start copilot-api** with the provider block above. For Claude Code's `WebSearch`,
   also set `"messageApiWebSearchModel": ""`, so search sub-requests reach the proxy
   (Bing).
3. **H39b: what a Bing-grounded answer looks like** (1 conversation):

   ```sh
   node scripts/search-citations-probe.mjs --proxy=http://127.0.0.1:4143
   ```

   It reports the queries M365 ran, its `sourceAttributions` (count, keys, first
   entries), and how the answer cites them (private-use `turnNsearchM` markers, `[^n^]`,
   Markdown links). `--from-dump=<frames/…ndjson>` re-reads a dump without spending a
   turn.
4. **H39a + H39c: real harness loops** (6 conversations, 90 s apart):

   ```sh
   node scripts/harness-check.mjs --harness=claude,codex --tasks=fix-bug,find-needle,edit-config
   ```

   For H39d's prompt arms, restart the proxy with `M365_HARNESS_PROMPT=off|clean|lean` between
   runs, and pass `--claude-system-prompt-file=F`, `--claude-append-system-prompt-file=F` or
   `--codex-instructions-file=F` (with `--label=NAME` to tell the result files apart).

   Per run you get:
   - the outcome, from a verifier;
   - M365 turns and conversations, Disengaged turns and the highest `dea_violation`
     score, all from the proxy's debug log;
   - every request the harness made, from a pass-through shim.

   Each task runs in a throwaway temp directory on this machine. On Windows Codex runs
   unsandboxed there, because its `workspace-write` sandbox refuses every command. A
   throttled run stops the loop.
5. **H39c: what searches and subagents cost** (Claude Code; about 4 conversations):

   ```sh
   node scripts/harness-check.mjs --harness=claude --tasks=web-search,subagent
   ```
