# m365-copilot-proxy

Use Microsoft 365 Copilot as an LLM backend for OpenAI-compatible coding agents like [pi](https://pi.dev/) and [OpenClaw](https://docs.openclaw.ai/). Wraps M365 Copilot's WebSocket/SignalR API in an OpenAI-compatible interface with tool calling support.

> **Want the gory protocol details?** See [docs/m365-copilot-api.md](docs/m365-copilot-api.md) — a full write-up of M365 Copilot's undocumented WebSocket API: auth, SignalR frames, tones/models, throttling, the "Disengaged" filter, and the Copilot Studio agent trick that makes tool calling work.

## How it works

M365 Copilot uses a SignalR WebSocket protocol, not the OpenAI API. This project translates between the two:

1. **Standalone proxy** — HTTP server with `/v1/chat/completions` and `/v1/models` endpoints. Works with any OpenAI-compatible client (pi, OpenClaw, etc.). It also serves the Responses API (`/v1/responses`) for Codex and the Anthropic Messages API (`/v1/messages`) for Claude Code.
2. **OpenClaw plugin** — Config generator + setup CLI for OpenClaw's provider system.

### Tool calling

M365 Copilot doesn't support OpenAI-style `tool_calls` natively. Instead, tools are
emulated via a **Markdown-fence format** (the JSON `{"tool":...}` format was removed —
it scored 0/5 on real agentic tasks; see [hypotheses §9](docs/hypotheses.md)):

- Tool definitions are injected into the prompt as fenced templates inside a `<tools>` block
- The model emits a fenced tool call — a code block whose info-string is the tool name
  (scalar args as `key: value` header lines, one free-form body arg as the fence body,
  `old`/`new` edits as aider-style `SEARCH/REPLACE` diffs)
- The proxy/handler parses that and converts it to OpenAI `tool_calls` format
- **Shell-routing (the key lever):** M365's chat-tuned model won't "act as an agent" on
  demand but *will* reflexively write a ```` ```bash ```` block. When the toolset includes a
  shell tool (`bash`/`shell`/`run`/`run_command`/… — any name), the proxy injects "do the
  whole step by writing one ```` ```bash ```` block" framing and routes that block to the
  shell tool. This exploits the one agentic behavior Microsoft's system prompt permits, and
  is what turns 0/5 into real multi-turn loops (verified 9-tool-call bug fix).
- **Reliability comes from the Copilot Studio agent (below) + the fenced/shell framing** —
  without the agent, M365 ignores tool instructions and answers in prose

### Agent mode

On first use, the system creates a **Copilot Studio agent** with tool-calling instructions baked into its server-side system prompt. This is done via the PowerPlatform API:

1. Discovers the environment URL via the BAP API (`api.bap.microsoft.com`)
2. Creates a bot with instructions in the Copilot Studio `minimalBots` API
3. Publishes the bot to get a `TitleId`
4. Uses the agent ID (`T_{titleId}.{botId}.gpt.default`) in WebSocket chat requests
5. Caches the agent ID in `~/.config/opencode-m365/agent-id.json`

### Conversation reuse

Each agent session reuses the same M365 conversation (same `sessionId` + `conversationId`). The WebSocket reconnects per turn but M365 maintains server-side context. This saves quota — the 600 message limit applies per-conversation.

### Chain of thought (`reasoning_content`)

Some models send M365 their reasoning as they work, which the web client shows in its chain-of-thought
card: Claude Sonnet 5.5, Sonnet 5, Opus 5.5 and Opus 4.8, and GPT-5.5 Think Deeper. Not on every turn: an
easy step usually has none. The proxy returns it as `reasoning_content`. A streamed reply carries it in
`delta.reasoning_content` chunks as it arrives, ahead of the answer, on tool turns too, while their text
is held back to be parsed. An unstreamed reply has it in `message.reasoning_content`. pi and opencode show
it as thinking with no configuration. It never goes back to M365: pi sends it back on its assistant
messages, and the proxy drops it there. `M365_NO_REASONING=1` leaves it out. When the proxy asks the model
again about a tool block it couldn't read (`M365_NO_FENCE_RETRY`), the chain of thought of the model's
answer goes out only with a call from that answer, once that answer's turn has ended.

## Packages

```
@m365-copilot/core          — Shared: auth, WebSocket client, tool formatting, proxy server, agent management, session
├── @m365-copilot/proxy     — Standalone HTTP proxy binary
└── @m365-copilot/openclaw-plugin  — OpenClaw config generator + setup CLI + skill
```

## Setup

### Prerequisites

- Node.js 24+
- pnpm 10+
- A **work or school (Entra ID) account** with M365 Copilot Chat. Personal Microsoft
  accounts — Microsoft 365 Personal/Family, Outlook.com, copilot.microsoft.com — are
  not supported: the proxy talks to the enterprise M365 Copilot service, and the Office
  client it signs in as rejects personal accounts ("You can't sign in here with a
  personal account", #64). "Every account" elsewhere in this README means every work
  or school account, premium or not.
- A way to sign in, either:
  - **TOTP-based MFA with the base32 secret in hand** — the automated login types the
    6-digit code itself, so it needs the seed, not an app on your phone. See
    [Getting the TOTP secret](#getting-the-totp-secret). This is the headless-friendly
    option; prefer it if your tenant allows it.
  - **or a display and 30 seconds** — set `M365_ENABLE_INTERACTIVE_APPROVAL=1` and sign
    in by hand once. Required if your tenant has [no TOTP option](#if-your-tenant-has-no-totp-option)
    (push-only MFA, FIDO2, Okta/Ping/Duo).

### 1. Install

```sh
git clone https://github.com/cramt/m365-copilot-proxy
cd m365-copilot-proxy
pnpm install
pnpm build
```

### 2. Configure credentials

Create `~/.config/opencode-m365/secrets.json`:

```json
{
  "email": "you@company.com",
  "password": "your-password",
  "mfaSecret": "YOUR_TOTP_BASE32_SECRET"
}
```

`mfaSecret` is the **base32 seed** your authenticator app derives its 6-digit codes
from — not a code itself. It looks like `JBSWY3DPEHPK3PXP`: 16–32 characters, `A`–`Z`
and `2`–`7` only, no spaces.

#### Getting the TOTP secret

**Already using a password manager for TOTP? Just read it back out.** 1Password,
Bitwarden, KeePassXC, Aegis, Ente Auth and friends all keep the seed and will show it
on demand — open the item's one-time-password field and reveal it. You'll get either a
bare base32 string or an `otpauth://totp/...?secret=JBSWY3DPEHPK3PXP&...` URI; in the
second case the `secret=` parameter is the bit you want. No re-enrollment needed.

**If the seed is trapped in Microsoft Authenticator, enroll a second method.** That app
deliberately never exposes it, and Microsoft's security-info page won't re-display the
key after enrollment either — between them that's the only case where the seed is
genuinely unrecoverable. Enroll a fresh entry and copy it on the way past:

1. Go to <https://aka.ms/mfasetup> (**My Account → Security info**).
2. **Add sign-in method → Authenticator app**.
3. Click **"I want to use a different authenticator app"**. This step is the one that
   matters — the default path assumes Microsoft Authenticator and registers a
   push-only method with no seed you can extract.
4. At the QR-code screen, click **"Can't scan image?"**. It reveals a **Secret key** —
   that's your base32 string.
5. Generate a code from it to finish enrollment — `oathtool --totp -b <secret>`, or
   paste the seed into your password manager — and enter that code.

Store it somewhere that will give it back (see above) so this is a one-time chore. The
new entry sits alongside your existing sign-in methods; you don't have to remove
Microsoft Authenticator.

#### If sign-in asks for a client certificate

Some organizations sign users in with a certificate (Entra certificate-based authentication),
or admit only registered devices and read the device's certificate during sign-in. In both
cases Microsoft's sign-in server asks the browser for a TLS client certificate. Give the
proxy the certificate as a PKCS#12 bundle (`.p12` / `.pfx`) in `secrets.json`:

```json
{
  "email": "you@company.com",
  "password": "your-password",
  "mfaSecret": "YOUR_TOTP_BASE32_SECRET",
  "clientCertPath": "/path/to/client-cert.p12",
  "clientCertPassword": "the-bundle-password"
}
```

The Playwright logins, headless and visible (`M365_ENABLE_INTERACTIVE_APPROVAL=1`), pass it
to Playwright's `clientCertificates` option for each of these origins. Which of them asks
for it depends on the tenant:

- `https://certauth.login.microsoftonline.com`
- `https://certauth.login.microsoftonline.us`
- `https://device.login.microsoftonline.com`

A relative `clientCertPath` is read from `~/.config/opencode-m365/`, and `~/` is your home
directory. A missing file stops the login with an error that names the path. The Selenium
login can't present a certificate.

For a **device certificate** (issuer `MS-Organization-Access`, subject the device ID), also
set `M365_LOGIN_UA` to a macOS or Windows Chrome user agent, for example:

```sh
export M365_LOGIN_UA='Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/156.0.0.0 Safari/537.36'
```

Entra doesn't ask a Linux browser for a device certificate. With the proxy's default Linux
user agent the sign-in page shows the device as "Unregistered" on Linux, and a policy that
requires a registered device refuses the sign-in. Only the browser login uses the
certificate: the silent token refresh from `msal-cache.json` doesn't open a browser.

#### If your tenant has no TOTP option

Plenty of tenants can't do the above, and then there is no seed to extract:

- the authenticator-app / software-OATH method is disabled by tenant policy;
- MFA is push / number-matching only, FIDO2, Windows Hello, or certificate-based;
- sign-in is federated to a third-party IdP (Okta, Ping, Duo) that owns the MFA step.

The stored-credentials flow above cannot work in those cases — the automated login has
no code to type, and no amount of configuration fixes that.

**Use interactive approval instead.** Skip `secrets.json` entirely and set:

```sh
export M365_ENABLE_INTERACTIVE_APPROVAL=1
m365-proxy 4141
```

A real browser window opens; you complete SSO/MFA by hand exactly as you would in
Outlook — push, FIDO2, Okta, whatever your tenant enforces. The proxy captures the
resulting OAuth code and from then on refreshes tokens silently from the MSAL cache,
so the window is a **one-time cost**, not a per-run prompt. It also kicks in when
stored credentials exist but stop working (policy change, MFA method swap).

Contributed by [@EatonWu](https://github.com/EatonWu). Two honest caveats:

- It is **opt-in on purpose.** Without the flag a headless host (systemd, CI, a second
  PC) fails loudly instead of hanging on a window nobody can see. Set
  `M365_NO_INTERACTIVE=1` to veto it outright.
- The redirect capture and token exchange are the same ones the automated path uses in
  production, but **nobody has yet run this end to end against a federated Okta/Ping/Duo
  tenant.** If that's you, please report in
  [#4](https://github.com/cramt/m365-copilot-proxy/issues/4) — working or not.

> **Not device code.** The obvious headless alternative — `login.microsoft.com/device`
> with a short code — is permanently dead here, not merely unimplemented. Initiation
> returns a valid code, but redeeming it fails with `AADSTS7000218`: Entra treats
> Microsoft's own Copilot client as confidential for that grant and demands a
> `client_secret` only Microsoft holds. No tenant admin can grant it. Measured, with the
> sign-in actually completed, in [§13 H13.2](docs/hypotheses.md).

#### On WSL: sign in through Windows Edge

With Windows Edge installed, you can use its existing profile for sign-in instead
of storing credentials in `secrets.json`. Set `M365_EDGE_LOGIN=1` to explicitly
opt in to opening Edge. This is the only switch: `M365_ENABLE_INTERACTIVE_APPROVAL=1`,
a WSL host, an installed Edge or an existing `secrets.json` do not turn it on, so without
`M365_EDGE_LOGIN=1` the existing headless/automated login policy is unchanged.
`M365_NO_INTERACTIVE=1` always vetoes it. With `M365_EDGE_LOGIN=1`, Edge is tried
instead of `secrets.json` and the Playwright logins, once silent sign-in has failed.
Edge may ask you to choose an account or complete MFA; silent sign-in depends on your
tenant and session.

This path requires Node.js 22.13 or newer with `node:sqlite` available. It copies
the selected Edge History database and, if present, its write-ahead log into a
temporary directory while polling for the matching OAuth redirect. The copy can
contain your browsing history and authorization codes; it is removed after each
read, but may remain after a crash. The redirect may also remain in Edge history.
Access to your temporary directory and Edge profile should be restricted.

| Variable | Default |
|---|---|
| `M365_EDGE_PROFILE` | `Default` (profile directory name, e.g. `Profile 1`) |
| `M365_EDGE_PATH` | standard Edge install path (Linux/WSL executable path) |
| `M365_EDGE_USER_DATA` | Windows Edge user-data root discovered from `%LOCALAPPDATA%` |

Set `M365_EDGE_USER_DATA` to a **Linux/WSL filesystem path**, e.g.
`/mnt/c/Users/Alice/AppData/Local/Microsoft/Edge/User Data`, not a Windows
`C:\Users\...` string and not the `Default` / `Profile 1` subdirectory.
The resolved root is used both for History lookup and, after conversion with
`wslpath -w`, Edge's `--user-data-dir`; `M365_EDGE_PROFILE` selects the same
profile within that root. `wslpath` and Windows interop must be available.

#### First run

On first run, the system does an automated browser login (via Playwright/Chromium) to get OAuth tokens. After that, tokens refresh silently from the MSAL cache.

### 3. Use with pi (or any OpenAI-compatible agent)

Start the proxy:

```sh
m365-proxy 4143        # or: pnpm run proxy 4143
```

Point [pi](https://pi.dev/) at it via `~/.pi/agent/models.json`:

```json
{
  "providers": {
    "m365": {
      "baseUrl": "http://localhost:4143/v1",
      "api": "openai-completions",
      "apiKey": "not-needed",
      "compat": {
        "supportsDeveloperRole": false,
        "supportsReasoningEffort": false,
        "supportsUsageInStreaming": false
      },
      "models": [
        { "id": "gpt-5.5-think-deeper", "name": "M365 Copilot (GPT-5.5, recommended)" },
        { "id": "m365-copilot", "name": "M365 Copilot (Auto)" }
      ]
    }
  }
}
```

> `apiKey` is a placeholder unless you set `M365_PROXY_KEY` on the proxy, in which case
> it must match. The proxy binds to `127.0.0.1` and refuses browser origins by default.

To let the model see images — a screenshot, a chart the agent drew, a PNG it `read`s — add
`"input": ["text", "image"]` to each model entry. pi then sends them as `image_url` parts and the proxy
uploads them to M365 the way the web client does.

Documents (PDF, Office files, text) work as OpenAI `file` parts, `{ "type": "file", "file": { "filename":
"spec.pdf", "file_data": "data:application/pdf;base64,…" } }`. Like the web client, the proxy uploads them
to your OneDrive's "Microsoft Copilot Chat Files" folder, where they stay.

Then run pi (use `gpt-5.5-think-deeper` — the reliable tool-calling model — and keep the
toolset lean; M365 "disengages" on very large tool payloads, see
[docs/m365-copilot-api.md](docs/m365-copilot-api.md#the-disengaged-filter)):

```sh
pi --models "gpt-5.5-think-deeper" -p --tools read,list,edit,write "your task"
```

This is verified working end-to-end, including multi-tool calls and real file edits.

**Long sessions.** Every turn draws on the account's throttle budget, about 100 turns refilled at
~1.6 a minute. A busy pi session can run it dry, and M365 then refuses every turn for about an hour
(`PerUserThrottled`). Start the proxy with `M365_AVOID_THROTTLING=1` (and `M365_DEBUG=1`, so it can
read the budget from its logs) and it slows the session down instead. Once the budget is down to a
reserve, it waits before each turn, inside the open stream so pi doesn't time out. See
[`M365_AVOID_THROTTLING`](#environment-variables).

### 4. Use with OpenClaw

```sh
# Configure and start in one command
m365-openclaw-setup --start

# Or configure only, then start separately
m365-openclaw-setup
m365-proxy 4141
```

The proxy uses session reuse and delta messages — follow-up turns only send new messages, saving M365 quota. New conversations are detected automatically when the message array shrinks or the first user message changes.

### 5. Use as standalone proxy

```sh
npx m365-proxy 4141
# or
pnpm run dev
```

Then point any OpenAI-compatible client at `http://localhost:4141/v1`.

#### Temporary chats

Proxy conversations use M365 **temporary-chat mode by default**
(`disableMemory=1` on the authenticated Chathub URL), so they are not added to
the Copilot history sidebar while multi-turn context still works for the live
conversation. Set `M365_SAVE_HISTORY=1` before starting the proxy only if you
deliberately want proxy chats saved in Copilot history. The Cowork and Code
backends have no temporary mode: their conversations show as tasks in the
Copilot app's sidebar while in use. The proxy deletes the ones it leaves, five
minutes on, drops idle ones after 30 minutes (`M365_RUNTIME_CONVERSATION_TTL_MINUTES`),
and on startup deletes what a stopped proxy left; `M365_SAVE_HISTORY=1` keeps them all.
The `word`, `excel` and `ppt` backends have no temporary mode either: each conversation is a
chat in Copilot history, which the proxy deletes 5 seconds after the conversation's
last turn. On startup it deletes the ones of the last 7 days that a stopped proxy
left (`M365_SAVE_HISTORY=1` keeps them).

M365 stores a temporary chat too. The sidebar doesn't show it, and the list that
the history serves has it. Without a manual deletion, temporary chats are not
deleted any sooner than chats that are not temporary. The proxy deletes none of
the chats of its conversations on the `chat` backend, except the chat of a turn
that it sends for a metering map. These commands show what an account's history
has, and delete it:

```bash
node scripts/delete-conversations.mjs --dry-run   # counts by surface, deletes nothing
node scripts/delete-conversations.mjs             # asks once, then deletes
```

It deletes every conversation of M365 Copilot Chat (the ones that the `chat`
backend opened over Chathub or StreamHub, temporary and saved, and the ones that
you had yourself in the Copilot app or on the web) and every chat of the agents
of Word, Excel and PowerPoint, the ones that you had yourself in an app's pane among
them. `--only chat,word,excel,ppt` names the surfaces, and with `--yes` it doesn't
ask first. `--since 2026-12-27` takes only the conversations that the history
dates from 00:00 UTC of that day on, your own among them. A time needs its zone
(`2026-12-27T10:00:00-08:00`). On a premium account a conversation opened since
about 2026-12-18 had the time of its latest answered turn as its date, so one
that was opened earlier than the time you name and answered since is taken too.
One opened until 2026-12-16 had the time of its first request. On a non-premium
account the script deleted about 17 conversations a second. It leaves the chats
of other clients (Outlook, for example) and the Cowork and Code tasks. A
deletion can't be undone, and it ends a `chat` conversation on the server: a
proxy that is running sends such a conversation's whole history again, in a new
conversation, at its next turn. That takes one more turn, or one for each part
of a history that is too long for one turn (`M365_TURN_CHUNK_BYTES`). When the
conversation had opened with a turn of 200,000 characters or more, the proxy
also sends that model's histories in smaller parts for 24 hours, as after an
opening that was too long for M365 to keep. A conversation with the agent of
Word, Excel or PowerPoint continues without its chat
([hypotheses §83 F258, §85 F261](docs/hypotheses.md)).

### 5a. Use with Claude Code or Codex

Point them straight at the proxy. Claude Code speaks Anthropic Messages, which the proxy serves
on `/v1/messages`: set `ANTHROPIC_BASE_URL=http://127.0.0.1:4143` and a model ID such as
`claude-sonnet-5` (on a non-premium account, `gpt-5.6-think-deeper`). Codex speaks the Responses
API, served on `/v1/responses`: a provider with
`base_url = "http://127.0.0.1:4143/v1"` and `wire_api = "responses"`. The proxy also serves Codex's
model catalog on `/v1/models` (Codex fetches it with `model_catalog_url`), so Codex gets a short brief
instead of its own ~40k-character prompt, direct tools and context windows M365 keeps. A setup moved
off copilot-api keeps its `m365/<id>` model names, the Codex app included. Give Claude
Code a lean toolset (`--tools "Bash,Read,Edit,Write"`) and start the proxy with
`M365_HARNESS_PROMPT=lean`: without it, M365's models often refuse to act as these harnesses. First
live runs (through [copilot-api](https://github.com/caozhiyuan/copilot-api), which still works as a
translator in front of the proxy): Claude Code 6/6 on `claude-sonnet-5` with it, Codex 2/3. For GPT,
Codex solved 7/7 on `gpt-6.1-sol` over StreamHub (see
[StreamHub](#streamhub-the-new-web-clients-transport)); without the tool agent GPT models need
`M365_FRAMING_VARIANT=relay_batch`, which is the default of those from GPT-6 on and of
`gpt-5.6-think-deeper`, and `M365_NO_CODE_INTERPRETER=1`. Leave the former out if you use the `(word)`,
`(excel)` or `(ppt)` models too, whose own framing it would replace; for `gpt-5.6`, `gpt-5.5` and
`gpt-5.5-think-deeper` then run a second proxy that sets it. Full setup, what the proxy does
for these clients, and the known limits are in [docs/claude-code-codex.md](docs/claude-code-codex.md);
a step-by-step install from scratch, Windows and macOS, is [docs/setup.md](docs/setup.md).

### 5b. Use from the shell: `m365-copilot-api`

To use M365 *beside* your agent rather than as its model, the `m365-copilot-api` CLI
([andyzengmath/m365-copilot-api](https://github.com/andyzengmath/m365-copilot-api), after Google's
[gemini-api-cli](https://github.com/google-gemini/gemini-api-cli)) runs Chat, Cowork and Code
from the shell with no proxy running. It builds on this repository's `core` and `proxy-lib` (a git
submodule there) and signs in with the proxy's credentials. `m365-copilot-api install-skill` teaches
Claude Code, Codex, GitHub Copilot and pi when to call it: a second model's review (`m365-copilot-api
generate`), a full code review by the Code agent following your code-review skill (`review`), questions
over PDFs and Office files (`analyze -i`), and tasks for the Cowork agent whose Word, Excel and
PowerPoint files it downloads (`agent run … --download`). Its defaults, the best model of each backend
([Models](https://github.com/andyzengmath/m365-copilot-api#models)), need a premium Copilot seat and
spend Copilot credits ([Costs and limits](https://github.com/andyzengmath/m365-copilot-api#costs-and-limits));
on Chat, `-m gpt-5.5-think-deeper` costs nothing extra.

### 6. Run on NixOS (systemd service)

The proxy is a [Nitro](https://nitro.build/) service. The flake exposes a package
(built from the workspace via [pnpm2nix](https://github.com/cramt/pnpm2nix)) and a NixOS
module:

```nix
# flake.nix
{
  inputs.m365.url = "github:cramt/m365-copilot-proxy";

  outputs = { nixpkgs, m365, ... }: {
    nixosConfigurations.myhost = nixpkgs.lib.nixosSystem {
      modules = [
        m365.nixosModules.default
        {
          services.m365-copilot-proxy = {
            enable = true;
            # JSON with { email, password, mfaSecret } — kept out of the Nix store,
            # delivered via systemd LoadCredential. Manage with sops-nix/agenix.
            secretsFile = "/run/secrets/m365-copilot.json";
            # port = 4141;          # default
            # host = "127.0.0.1";   # default — do not expose; unauthenticated, paid account
            # openFirewall = false;
          };
        }
      ];
    };
  };
}
```

The service runs as a hardened `DynamicUser` unit. Auth state (`msal-cache.json`,
`agent-id.json`) persists in `/var/lib/m365-copilot-proxy`; a fresh deploy self-bootstraps
via headless login using `secretsFile` + the bundled Chromium. To run the package directly
without NixOS: `nix run github:cramt/m365-copilot-proxy -- 4141`.

## Available models

These are Chat's models. A non-premium account is refused the Claude and GPT-6.x ones by licence.
[Word's Copilot agent](#words-copilot-agent-as-a-backend-word) answers it on models of both families, under
IDs such as `claude-sonnet-5.5(word)`, and so does [Excel's agent](#excels-copilot-agent-as-a-backend-excel),
under IDs such as `claude-sonnet-5.5(excel)`.
[PowerPoint's agent](#powerpoints-copilot-agent-as-a-backend-ppt) serves such an account's turns as
`Gpt62Sol`, the ID of its GPT-6.2 Sol entry, under `gpt-6.2-sol(ppt)` and `auto(ppt)`.

| Model ID | M365 Tone | Description |
|---|---|---|
| `gpt-6-think-deeper` | Gpt_6_Reasoning (paid scenario) | GPT-6 reasoning. **Needs a paid/premium Copilot seat** (see below); 30/30 on the bench (agent-less, `relay` framing). Defaults to `relay_batch`: 20/20 at 2.1 turns per task (relay: 3.2), 10/10 driving real pi. Note: on 2026-12-15 this tone served `GPT 5.5` (`2024-06` cutoff) on both scenarios and StreamHub on a premium account ([hypotheses §72](docs/hypotheses.md)) |
| `gpt-6-sol` | Gpt_6_Sol_Reasoning | GPT-6 Sol ("GPT 6.0 Sol" in the web UI). Needs no paid scenario, but **a premium account**: a non-premium one is refused it by licence ([hypotheses §49 F146](docs/hypotheses.md)). Uses the tool agent (see below). Defaults to `relay_batch`: 40/40 on the bench with the agent, 60/60 without, 30/30 driving real pi, at 2.1 turns per bench task either way |
| `gpt-6.1-sol` | Gpt_61_Sol_Reasoning | GPT-6.1 Sol ("GPT-6.1 Sol" in the web UI). Like `gpt-6-sol`: **a premium account** (a non-premium one is refused it by licence), and the tool agent. Defaults to `relay_batch`: 40/40 on the bench, 30/30 driving real pi, at 2.7 turns per bench task with the agent and 2.2 without, and without the agent it keeps out of its sandbox, which `gpt-6-sol` doesn't always (see below). On a premium account tested on 2026-11-28 its StreamHub turns (`M365_TRANSPORT=streamhub`) each spent one from a budget of 40 a day and 75 a week, and its Chathub turns spent none. StreamHub turns report no allowances; `node scripts/metering.mjs` prints what is left ([hypotheses §66](docs/hypotheses.md)) |
| `gpt-6.2` | Gpt_62_Chat (paid scenario) | GPT-6.2 ("GPT-6.2" in the web UI's model selector). **Premium accounts only**: a non-premium one is refused it by licence. Sent on the paid scenario, where it identifies itself as GPT-6.2; on the included scenario the same tone identifies itself as the GPT-5 chat model (see below). Uses the tool agent; on a premium account its turns lowered no metering key. Defaults to `relay_batch`: 20/20 on the bench at 2.15 turns per task (relay: 2.65), 10/10 driving real pi at 3.0 turns per run (relay: 5.1), with the agent on a premium account (see below) |
| `gpt-6.2-sol` | Gpt_62_Sol_Reasoning (paid scenario) | GPT-6.2 Sol ("GPT-6.2 Sol" in the web UI, since 2026-11-17). **Premium accounts only**: a non-premium one is refused it by licence. Sent on the paid scenario, where it reaches the `2026-06` model (the included scenario downgrades it to a `2025-12` model while still spending its budget, [hypotheses §72](docs/hypotheses.md)). Defaults to `relay_batch`, not yet benched; Codex 3/3 over StreamHub ([hypotheses §45](docs/hypotheses.md)). On a premium account each turn spends one from a budget of 40 a day and 75 a week, on Chathub and StreamHub alike; the proxy reports what is left as `usage.x_m365_gpt62sol_daily_remaining` / `x_m365_gpt62sol_weekly_remaining` on Chathub turns (StreamHub turns report none) ([hypotheses §66](docs/hypotheses.md)) |
| `gpt-6.2-astra` | Gpt_62_Astra_Reasoning (paid scenario) | GPT-6.2 Astra (marked "Uses credits" in the web UI): **its turns are charged to the user's Copilot credits.** **Premium accounts only**: a non-premium one is refused it by licence. Sent on the paid scenario, where it reaches the `2026-05` model (the included scenario downgrades it to a `2025-12` model, [hypotheses §72](docs/hypotheses.md)). Defaults to `relay_batch`, not yet benched |
| `gpt-6.3-astra` | Gpt_63_Astra_Reasoning (paid scenario) | GPT-6.3 Astra ("GPT-6.3 Astra" in the web UI for an account with Copilot credits, which it uses). **Premium accounts only**: a non-premium one is refused it by licence. Takes `reasoning_effort` low … max as its thinking level (the web UI's default is medium); sent on the paid scenario, since the included one doesn't work problems out (see below). **It reasons only for an account billed in Copilot credits**, whose metering map has `GPT63AstraQuery*` keys (`node scripts/metering.mjs`): elsewhere it answers in seconds without working problems out, at every level. One turn reads about 1M tokens, but a conversation keeps what the other GPT-6.x models keep. Uses the tool agent. Defaults to `relay_batch`: 20/20 on the bench at 2.10 turns per task (relay: 2.85), 10/10 driving real pi, with the agent on a premium account |
| `gpt-6-astra` | Gpt_6_Astra_Reasoning (paid scenario) | GPT-6 Astra, also charged to Copilot credits. **Premium accounts only**: a non-premium one is refused it by licence. Sent on the paid scenario, since the included one gives M365's canned apology. Solved 3/3 on the 8-house logic puzzle (strongest non-Claude tone, [hypotheses §72](docs/hypotheses.md)). The web UI replaced it with GPT-6.2 Astra on 2026-11-17. Defaults to `relay_batch`, not yet benched |
| `gpt-5.6-think-deeper` | Gpt_5_6_Reasoning | GPT-5.6 reasoning ("GPT-5.6 Sol Think deeper" in the web client's model selector) — 27/30 on the bench, tied with `gpt-5.5-think-deeper`. Defaults to the `relay_batch` framing, which ends its give-ups in pi ([hypotheses §58](docs/hypotheses.md)) |
| `gpt-5.6` / `gpt-5.6-quick` | Gpt_5_6_Chat | GPT-5.6 fast ("GPT-5.6 Sol Quick response" in the web client's model selector). **Weak at tool calling** — 7/30 on the bench (see below) |
| `gpt-5.5-think-deeper` | Gpt_5_5_Reasoning | **Recommended default for agents/tool-calling** — 26/30 on the bench |
| `gpt-5.5` / `gpt-5.5-quick` | Gpt_5_5_Chat | GPT-5.5 fast — 16/30 on the bench, the strongest benchmarked chat tone |
| `m365-copilot` / `auto` | magic | Auto-routing — high-variance at tool-calling (confabulates; see below) |
| `mai-flash` / `mai-auto` | Mai_Auto | MAI Flash ("MAI Flash" / Microsoft in the web UI on accounts where it has rolled out). Serves on the included scenario (works on non-premium accounts where rolled out; accounts without it in the selector get the account/scenario's GPT fallback). Emits chain-of-thought summaries (`reasoning_content`). Uses the tool agent on Chathub, which removes its remote Code Interpreter sandbox. Defaults to `relay_batch`: 10/10 on the bench at 2.20 turns per task with the agent (`honest`: 5/10), 15/20 bench + 6/10 pi agent-less ([hypotheses §76](docs/hypotheses.md)) |
| `quick` | Gpt_5_5_Chat | Alias of `gpt-5.5` (its old `Gpt_Quick` tone was retired — see below) |
| `think-deeper` | Gpt_5_5_Reasoning | Alias of `gpt-5.5-think-deeper` (its old `Gpt_Reasoning` tone was retired) |
| `claude` / `claude-sonnet` / `claude-sonnet-4.6` | Claude_Sonnet | Real Anthropic Claude Sonnet 4.6 (agent-less path). **Premium accounts only**: a non-premium one is refused it by licence ([hypotheses §49 F146](docs/hypotheses.md)). 78/90 on the bench with the `relay` framing (47/76 with `baseline`). Defaults to `relay_batch`: 40/40, and 21% fewer turns driving real pi (20/20). `claude-sonnet-4.5` is kept as an alias |
| `claude-sonnet-5.6` | Claude_Sonnet (paid scenario) | Claude Sonnet 5.6 on the premium accounts that have had it since 2026-12-22, and Claude Sonnet 5.5 on the others: `node scripts/chathub-tones.mjs` prints which one `Claude_Sonnet` is, without a turn ([hypotheses §80](docs/hypotheses.md)). **Needs a paid/premium Copilot seat** and draws the same quota as Sonnet 5.5 below. Defaults to `relay` (not benchmarked yet) |
| `claude-sonnet-5.5` | Claude_Sonnet (paid scenario) | The same model as `claude-sonnet-5.6`: Claude Sonnet 5.6 or 5.5, by account. Claude Sonnet 5.5 has a `2026-06` cutoff (as of 2026-12-15) and was the fastest 3/3 solver on the 8-house logic puzzle ([hypotheses §72](docs/hypotheses.md)). **Needs a paid/premium Copilot seat** — same tone as above, the scenario picks the model — and has a separate quota: 80 turns a day, 150 a week (see below). Defaults to `relay`, inherited from Sonnet 5 (not benchmarked yet) |
| `claude-sonnet-5` | Claude_Sonnet_5 (paid scenario) | Claude Sonnet 5. **Needs a paid/premium Copilot seat**; no separate quota. 27/30 on the bench with the `relay` framing (6/40 with `baseline`; see below) |
| `claude-sonnet-think-deeper` | Claude_Sonnet_Reasoning | Claude reasoning. **Premium accounts only**: a non-premium one is refused it by licence |
| `claude-opus` / `claude-opus-5.5` | Claude_Opus (paid scenario) | Claude Opus 5.5 (`2026-06`; 6/6 on the 8-house logic puzzle across Chathub and StreamHub, [hypotheses §72](docs/hypotheses.md)). **Needs a paid/premium Copilot seat** and has a small separate quota: 40 turns a day (see below). 10/10 on the bench with `relay`; defaults to `relay_batch`. `claude-opus-5` is kept as an alias |
| `claude-opus-4.8` | Claude_Opus (included scenario) | Claude Opus 4.8. **Premium accounts only**, but **no** priority-access quota. With its default `relay_batch` framing and the tool agent: 30/30 on the bench at 2.5 turns per task, 10/10 driving real pi. `claude-opus-4.5` is kept as an alias (it was Opus 4.5 until October 2026) |
| `claude-auto` | Claude_Auto (paid scenario, over StreamHub) | Self-identifies as Claude Opus 5.5 (`2026-06`; 3/3 over StreamHub and 2/3 over Chathub on the 8-house logic puzzle, [hypotheses §72](docs/hypotheses.md)). **Premium accounts only.** Its StreamHub turns aren't counted in Opus's 40-a-day quota, so the proxy always sends it over StreamHub, whatever `M365_TRANSPORT` says (see below). Agent-less, `relay_batch`: 10/10 on the bench, 5/5 driving real pi |
| `claude-fable` / `claude-fable-5.1` | Claude_Fable | Claude Fable 5.1 ("Fable 5.1" in the web UI, marked "Uses credits"; "Fable 5.2" there since Dec 2026): **its turns are charged to the user's Copilot credits.** **Premium accounts only**: a non-premium one is refused it by licence. Takes `reasoning_effort` low … max as its thinking level (the web UI's default is high), though what the level changes hasn't been measured on this tone, on either scenario. On a premium account not billed in credits it identified itself as a GPT model on every route. Serves on the included scenario, agent-less like every Claude but Opus. Defaults to `relay_batch`, not yet benched; Claude Code and Codex 3/3 each over StreamHub ([hypotheses §45](docs/hypotheses.md)) |
| `gpt-5.4` / `gpt-5.4-quick` | Gpt_5_4_* | GPT-5.4 |
| `gpt-5.3` / `gpt-5.3-think-deeper` | Gpt_5_3_* | GPT-5.3 |
| `gpt-5.2` / `gpt-5.2-think-deeper` | Gpt_5_2_* | GPT-5.2 |

Bench scores are 10 tasks × 3 reps with the confab-retry **off** (`M365_NO_CONFAB_RETRY=1`), so
every first-try give-up counts, including ones the proxy's retry would normally recover
([hypotheses §19](docs/hypotheses.md)). GPT-6's 24/30 was measured with the retry on, so it
isn't directly comparable.

> **Microsoft retired the `*_Quick` tones; `*_Chat` tones replaced them.** Every `quick` /
> `*-quick` model ID still works and resolves to the replacement `*_Chat` tone (e.g.
> `gpt-5.3-quick` → `Gpt_5_3_Chat`), so existing configs need no change.

> ✅ **For tool calling, use `gpt-5.5-think-deeper` (the default when no model is sent).**
> The current agent + fenced/shell-routing path makes this reasoning tone robust:
> 26/30 on the bench, tied with `gpt-5.6-think-deeper` and well ahead of every benchmarked
> chat tone (docs/hypotheses.md §19), and 100% compliance and solve across prompt/toolset
> sizes in the tool-call harness (§12.10/§12.11). The **default `m365-copilot` (magic) tone is *not* reliable** for
> tools — it confabulates ("I no longer have access to the filesystem tools") and solves
> ~0% of real tasks (§12.11); a proxy request with no `model` field already defaults to
> `gpt-5.5-think-deeper` for this reason.
>
> ⚠️ The **older** reasoning tones (`gpt-5.2`/`gpt-5.3`/`gpt-5.4` `*-think-deeper`, bare
> `gpt-5.4`) route through M365's `DeepLeo` pipeline, which meta-analyzes the
> injected prompt and can disengage from tools. Prefer `gpt-5.5-think-deeper`.
> See [docs/m365-copilot-api.md](docs/m365-copilot-api.md) §5/§10.

### GPT-5.6 chat (`gpt-5.6` / `gpt-5.6-quick`) — newer, and worse at agentic work

The web client calls this one **"GPT 5.6 Quick response"**, which is the shape to expect:
it is the chat sibling of `gpt-5.6-think-deeper`, not a reasoning tone, and it self-identifies
as "the GPT-5 chat model" — exactly as `Gpt_5_5_Chat` does. Neither tone will tell you which
generation is actually answering, so don't pick between them on self-report.

**Pick it for chat, not for tools.** A higher version number is not an upgrade here: on the
bench it solves **7/30**, against **16/30** for `gpt-5.5`. Its low message count (39 vs 69)
is not efficiency: 22 of its 23 failures gave up before making a single tool call. See
[hypotheses §19](docs/hypotheses.md).

**No entitlement needed.** It reaches a model on the default `OfficeWebIncludedCopilot`
scenario, so the proxy sends nothing special for it. This is newly true: until recently the
tone deflected with the canned `BotConnection` apology on the included scenario while serving
normally under `OfficeWebPaidCopilot` — it was entitlement-gated like Opus, which
[hypotheses §12.15](docs/hypotheses.md) had misfiled as a permanently dead route.
See [§18](docs/hypotheses.md) for the correction.

### GPT-6 (`gpt-6-think-deeper`) — entitlement, but no separate quota

**It needs the paid scenario, exactly like Opus.** In September, on the default
`OfficeWebIncludedCopilot`, M365 accepted the `Gpt_6_Reasoning` tone but answered with the
canned apology; under `OfficeWebPaidCopilot` the tone served normally. The proxy sends the paid
scenario automatically whenever the resolved tone is `Gpt_6_Reasoning`, so nothing has to be
configured — but this is an **entitlement, not a bypass**, and a seat without paid/premium
access is refused the model by licence no matter which scenario is requested.

**It is not metered separately, and that is the part worth stating.** The paid scenario is an
entitlement gate; it does not imply a budget. GPT-6 has no priority-access allowance and is
throttled by the same per-conversation cap and thread-rate governor as every other model, so
none of the Opus advice about rationing turns applies.

**Tool calls go without the tool agent, and with a `relay` framing.** With the Copilot Studio
tool agent attached, `Gpt_6_Reasoning` didn't serve at all in October (a canned apology, on every
account), so the proxy sends GPT-6 tool requests agent-less, as it does Claude's (#41). Agent-less,
under the `baseline` framing GPT-6 worked in M365's own code interpreter instead of calling your tools:
0/30 on the bench. Under `relay` it scored **30/30** (confab-retry off, 2026-10-01), and 5/5 driving
real pi. The default is now `relay_batch`, which asks it to put as much as it can into each block:
20/20 on the bench at 2.1 turns per task against relay's 3.2, and 10/10 through real pi at 3 turns
per run (hypotheses §25). `M365_FORCE_AGENT=1` and `M365_FRAMING_VARIANT` still override both.
`gpt-5.5-think-deeper` remains the recommended default and the no-model fallback, because it needs
no entitlement: making GPT-6 the default would hand most seats a model they can't reach.

### GPT-6 Sol (`gpt-6-sol`) — premium accounts only, the included scenario, and the tool agent

The web client calls it **"GPT 6.0 Sol"**; the tone is `Gpt_6_Sol_Reasoning` and it identifies
itself as the GPT-6 reasoning model. Unlike `gpt-6-think-deeper` it doesn't need the paid scenario: it
serves on the default included scenario, so the proxy sends nothing special for it. It needs a
premium account now: a non-premium account, where it served in October, is refused it by licence
("This model requires a Premium license"), on either transport ([hypotheses §49 F146](docs/hypotheses.md)).

**The proxy tries the tool agent first.** With the Copilot Studio tool agent attached, GPT-6 Sol
serves on a premium (paid Copilot) account; in October it returned a canned apology on a non-premium one.
Nothing in the login token tells the two apart, so the proxy tries: the first tool request carries
the agent, and if it comes back as that dead route the proxy remembers it for the rest of the
process and re-sends the request without the agent. That no longer helps a non-premium account: M365
refuses it the model either way, and the client gets the same 502 as for Opus (see *Opus* below). A
premium account occasionally returns the same apology as a one-off; once the agent has answered,
the proxy treats that as a transient and retries instead of dropping the agent.

**Without the agent it has a sandbox of its own.** It runs `bash` in a remote machine (`/mnt/data`,
`/home/oai`), finds none of your files there, and asks you to upload them, or hands back a Teams link
to a file it made. Turning off M365's code interpreter (`M365_NO_CODE_INTERPRETER=1`) doesn't stop
it. The user-voice `relay` framing does: on the bench it solved 60/60 agent-less, against 0–6/10 for
every other framing, and 30/30 with the agent (the others 3–9/10). Its batching variant,
`relay_batch`, is the default on both paths: it keeps relay's wording and asks for one script per
turn, which cut the turns by a third on the bench (60/60 agent-less, 40/40 with the agent) and by a
fifth to a quarter in real pi (30/30 runs). It doesn't send GPT-6 Sol to its sandbox any more often
than `relay` (an earlier, smaller run suggested it did; the retest found no difference). Details:
[hypotheses §23, §28](docs/hypotheses.md).

### GPT-6.1 Sol (`gpt-6.1-sol`) — GPT-6 Sol's routing, and the `relay_batch` framing

The web client calls it **"GPT-6.1 Sol"**; the tone is `Gpt_61_Sol_Reasoning`, and like GPT-6 Sol it
identifies itself as the GPT-6 reasoning model. It is routed exactly like `gpt-6-sol`: the default
included scenario, which serves it on a premium account (a non-premium one is refused it by licence,
as for GPT-6 Sol), and the tool agent, unless the first tool request that carries it comes back as a
dead route (see above).

**It has a separate allowance, which the proxy doesn't use.** The paid scenario serves it too, but
every paid turn spends a GPT-6.1 Sol allowance of 40 turns a day and 75 a week, the size of Opus
5.5's; included turns spend nothing, and a non-premium account can't use the paid scenario at all.
So the proxy stays on the included one. Whether the paid scenario serves a newer model behind the
same name is still open: the model can't tell you, since its self-description is M365's.

**It defaults to `relay_batch` on both paths.** Without the agent it has a sandbox like GPT-6 Sol's,
and the framings that put the instructions in a `<system>` block send it there: `baseline` solved
0/20 and `minimal` 2/20. The framings written as the user's own request kept it out entirely. As with
GPT-6 Sol, it went to the sandbox no more often under `relay_batch` than under `relay` (never, on the
bench), so here the turn saving decides: 40/40 on the bench against relay's 39/40 at 17% fewer turns
with the agent and 36% fewer without, and 30/30 runs driving real pi at 29% and 47% fewer turns (about
4 and 3 per run). Details: [hypotheses §27](docs/hypotheses.md).

**Without the agent it matches GPT-6 Sol on the bench, but stays out of its sandbox.** Side by side
in October, on non-premium accounts, the two solved the same tasks at the same turns under every framing:
`relay_batch` and `honest` everything (about 2.1 and 2.9 turns per task), `baseline` and `minimal`
nothing. The difference is the sandbox: told by the user's note that it's the wrong machine, GPT-6.1
Sol never went into it under `relay_batch` (0 of 80 bench tasks and pi runs so far), where GPT-6 Sol
still looks around in it on about a quarter of tasks — harmless, but without the agent
`gpt-6.1-sol` is the tidier of the two. It also shows the included scenario's GPT-6.1 Sol isn't GPT-6
Sol under a new name. Details: [hypotheses §29](docs/hypotheses.md).

### GPT-6.3 Astra (`gpt-6.3-astra`) — premium accounts only, its thinking level, and the `relay_batch` framing

The tone is `Gpt_63_Astra_Reasoning`, and like the other GPT-6.x tones it identifies itself as the GPT-6
reasoning model. Only a premium account can use it: a non-premium one is refused it by licence, with the
tool agent or without it. The web client's model selector didn't list it on Dec 14 2026; on Dec 15 it
listed "GPT-6.3 Astra" for an account billed in Copilot credits, marked as using them. On a premium
account tested on Dec 14 its turns lowered no metering key on any route; on the account with credits the
metering map has `GPT63AstraQuery*` keys at 0, and its turns are served all the same.

**`reasoning_effort` sets its thinking level.** The selector offers `low`, `medium` (its default), `high`,
`xhigh` and `max`, and sends the choice beside the model's tone; the proxy sends a request's
`reasoning_effort` the same way (Codex's `ultra` as `max`), and nothing when the request has none. Responses
`reasoning.effort` and Anthropic `output_config.effort` set it too, on the proxy's own `/v1/responses` and
`/v1/messages` or through a gateway such as copilot-api. On a counting problem it had to work out, it reasoned for 87–101 s at
`max` and got it right 4 times of 4; at the default it took 60–69 s and got it wrong twice; at `low` it
sometimes ran code in its own sandbox instead. On Chathub's included scenario, where the proxy first sent
it, the same tone answered in about 5 s without working the problem out, at every level, so the proxy
sends it on the paid scenario; StreamHub's `officeweb` serves the model that reasons too.

**Only an account billed in Copilot credits got the model that reasons.** On a premium account without
credits, whose model selector doesn't list GPT-6.3 Astra and whose metering map has no `GPT63AstraQuery*`
keys, the tone answered the same problem in 4–10 s without working it out, at `low`, the default and `max`,
on the paid scenario and over StreamHub alike. It still served there, needle turns and tool loops included.
Check an account with `node scripts/metering.mjs` (the keys) or `node scripts/chathub-tones.mjs` (the
selector's items) before relying on its thinking level.

**One turn reads about 1M tokens; a conversation keeps about 270k.** It answered a message of 2.6M
characters (1,009,188 o200k tokens) whole, where the other GPT-6.x tones refuse about 290k. But M365 didn't
keep a 900k-character opening for the next turn, and with the history sent as the proxy's 400 kB parts it
lost the first part's content, as it does for the other GPT-6.x models. So `/v1/models` keeps its `_272k`
label. A single request can still get the long window: with `M365_TURN_CHUNK_BYTES=0` the proxy sends it
whole, which a one-off prompt with no follow-up can afford.

**It defaults to `relay_batch`.** With the agent, on a premium account and the included scenario, the
framings that put the instructions in a `<system>` block gave up on 6 of 50 bench tasks ("I can't access
or modify the project files in this session") and tripped M365's jailbreak classifier 10 times; the
framings written as the user's own request did neither. `relay_batch` and `relay` both solved 20/20 on
the bench and 10/10 runs driving real pi, and `relay_batch` took fewer turns: 2.10 per bench task against
2.85, and 3.0 per pi run against 3.5. The model sent no chain of thought in any of these turns or in the
probes without the agent, so a client gets no `reasoning_content` from it. Details:
[hypotheses §70, §73](docs/hypotheses.md).

### GPT-6.2 (`gpt-6.2`) — premium accounts only, the paid scenario, and the `relay_batch` framing

The tone is `Gpt_62_Chat`, the web client's "GPT-6.2" item (Dec 14 2026). Only a premium account can use it: a
non-premium one is refused it by licence, with the tool agent or without it. On the paid scenario and over
StreamHub, the web client's route, it identifies itself as GPT-6.2 with an April 2026 cutoff, and it knew who
was elected pope in May 2025. On the included scenario, where the proxy sends most models, the same tone
identified itself as the GPT-5 chat model with a June 2024 cutoff and, like `gpt-5.5` there, didn't know. So the
proxy sends `gpt-6.2` on the paid scenario, with the tool agent on tool requests. On a premium account tested
on Dec 14 its turns lowered no metering key on any route, and that account's metering map has no key for it, so
there is no allowance for the proxy to report. It sent no chain of thought, so a client gets no
`reasoning_content` from it.

**It defaults to `relay_batch`.** With the agent, on a premium account and the paid scenario, the
framings that put the instructions in a `<system>` block gave up on 25 of 50 bench tasks ("I can't directly
edit `config.json` here") and tripped M365's jailbreak classifier 12 times; the framings written as the
user's own request did neither. `relay_batch` and `relay` both solved 20/20 on the bench and 10/10 runs
driving real pi, and `relay_batch` took fewer turns: 2.15 per bench task against 2.65, and 3.0 per pi run
against 5.1. Details: [hypotheses §71](docs/hypotheses.md).

### MAI Flash (`mai-flash`, `mai-auto`) — included scenario, tool agent, and `relay_batch`

The tone is `Mai_Auto`, listed as "MAI Flash" (Microsoft) in the web client's model selector on accounts
where it has rolled out (Dec 2026). It serves on the included scenario with no separate priority-access
budget, emits `ChainOfThoughtSummary` (`reasoning_content`), and has a March 2026 knowledge cutoff. On
accounts whose selector does not list `Mai_Auto`, M365 still accepts the tone and falls back to the
account/scenario's GPT model.

**It keeps the tool agent on Chathub and defaults to `relay_batch`.** Agent-less (over StreamHub included),
all five `<system>`-tagged / non-user-voice framings entered M365's remote Code Interpreter sandbox and
scored 0/10 each, while `relay_batch` led (15/20 bench, 6/10 real pi; every failure was a sandbox turn).
Attaching the tool agent over Chathub eliminated the remote sandbox (0/42 turns) and raised `relay_batch`
to 10/10 at 2.20 turns per task against `honest`'s 5/10 (p = 0.033). Details:
[hypotheses §76](docs/hypotheses.md).

### Sonnet 5 and 5.5 (`claude-sonnet-5`, `claude-sonnet-5.5`) — their own sandbox, and the `relay` framing

`Claude_Sonnet` is Sonnet 4.6 on the included scenario and **Sonnet 5.5** on the paid one, and
Sonnet 5 has its own tone, `Claude_Sonnet_5`, which is likewise Sonnet 4.6 unless the scenario is
paid. So both need a paid/premium seat, like Opus. Microsoft made that switch on 2026-10-06: before
it, the paid `Claude_Sonnet` was Sonnet 5, which is why `claude-sonnet-5` now maps to the new tone.
Sonnet 4.6 needs a premium account too: a non-premium one is refused it by licence.
Since 2026-12-22 the paid `Claude_Sonnet` is **Sonnet 5.6** on some premium accounts and still 5.5 on
others: `claude-sonnet-5.5` and `claude-sonnet-5.6` both get the one the account has, and
`node scripts/chathub-tones.mjs` prints which, without a turn ([hypotheses §80](docs/hypotheses.md)).

**Sonnet 5.5 is metered: 80 turns a day, 150 a week** (Sonnet 5.6 draws the same quota), separately from Opus, one per turn (in a
coding loop, one per tool call). The proxy handles it like the Opus quota below:
`usage.x_m365_sonnet55_daily_remaining` / `x_m365_sonnet55_weekly_remaining` on every response, a
429 once it's used up, and an opt-in fallback, `M365_SONNET_FALLBACK_MODEL` (e.g. `claude-sonnet-5`,
which isn't metered). Sonnet 5 has no such quota.

Sonnet 5 arrives with **its own tools** (`bash_tool`, `create_file`, …) running in a remote
sandbox (`/home/claude`) that cannot see your files, and it reads the proxy's usual
`<system>`-tagged tool framing as a prompt injection — so with that framing it inspects its own
empty sandbox and reports that your files don't exist (6/40 on the bench). Sonnet 5.5 has the same
sandbox. The proxy therefore gives every Sonnet model a user-voice framing instead. Sonnet 5's
default is `relay`: a plain note
asking it to guide you through your terminal one command at a time, which also tells it the sandbox
is the wrong machine. That scores **27/30** on the bench (from 5/30) and solved **5/5** fix-bug runs
through real pi. Sonnet 4.6 beat `baseline` with it too (78/90 vs 47/76), and now defaults to
`relay_batch`, the same note asking it to put as much as it can into each block: same solves, 21%
fewer turns through real pi (39/39). On Sonnet 5 that saved only 6% in pi, so it stays on `relay`.
Sonnet 5.5 starts on `relay` too, until it has been benchmarked.
Override with `M365_FRAMING_VARIANT` as usual. Details: hypotheses §21, §25, §26.

### Opus (`claude-opus`, `claude-opus-4.8`) — two models, one with a small quota

The `Claude_Opus` tone serves two models, picked by the `scenario` the WebSocket is opened with:

| Model ID | Model | Scenario | Who can use it | Quota |
|---|---|---|---|---|
| `claude-opus` (`claude-opus-5.5`, `claude-opus-5`) | Claude Opus 5.5 | `OfficeWebPaidCopilot` | paid/premium seat | small priority-access quota |
| `claude-opus-4.8` (`claude-opus-4.5`) | Claude Opus 4.8 | `OfficeWebIncludedCopilot` | premium account | none beyond the usual throttling |

The proxy picks the scenario from the model ID, so nothing has to be configured. This is an
**entitlement, not a bypass**: without a paid/premium seat neither model serves on Chat
(the Copilot agents of [Word](#words-copilot-agent-as-a-backend-word),
[Excel](#excels-copilot-agent-as-a-backend-excel) and
[PowerPoint](#powerpoints-copilot-agent-as-a-backend-ppt) are another service; PowerPoint's agent
doesn't serve its Claude entries to an account without that seat either). M365 refuses both models by
licence (`ClaudeUnavailableForLicense`), and the proxy treats the refusal as an empty reply: it retries
twice, then returns a 502 `upstream_empty_response` whose message doesn't mention the licence
([#155](https://github.com/cramt/m365-copilot-proxy/issues/155)). `licenseType`
alone unlocks nothing; override either with `M365_SCENARIO` / `M365_LICENSE_TYPE`.

**`claude-opus-4.8`'s tool requests carry the Copilot Studio tool agent**, like `claude-opus`'s.
Without the agent Opus 4.8 has a code interpreter of its own, and unless the framing steers it away it
works there instead of in your harness, reporting success on files it never touched. The default
`relay_batch` framing does steer it away, and there the two paths solve the same, so the agent is the
safety margin. Requests without tools go without it. Until October 2026 this route served Claude Opus
4.5, and only through the agent; `claude-opus-4.5` now reaches Opus 4.8 (see hypotheses §24, §36).

**`claude-opus` is metered separately: 40 turns a day, 75 a week.** Opus 5.5 draws on a "priority
access" budget distinct from the ~600-message conversation cap, and **every M365 turn costs one,
whatever its size**. In an agent loop every tool call is a turn, so one coding task costs 3–5 and a
day's budget is gone after about ten tasks. That's what [issue #18](https://github.com/cramt/m365-copilot-proxy/issues/18)
ran into; a shorter prompt doesn't help. Both budgets reset at **midnight UTC**, the weekly one on Monday.

What the proxy does about it:
- **Shows the budget:** every `claude-opus` response carries `usage.x_m365_opus_daily_remaining` and
  `usage.x_m365_opus_weekly_remaining`. To read them without a `claude-opus` request, run
  `node scripts/metering.mjs` inside `nix develop`: it prints the budgets that the account has (Opus,
  Sonnet 5.5, GPT-6.1 Sol, GPT-6.2 Sol and those of
  [Word's Copilot agent](#words-copilot-agent-as-a-backend-word)) and every other allowance M365 reports
  for it. After that it prints what the model contracts of Word's agent, of
  [Excel's agent](#excels-copilot-agent-as-a-backend-excel) and of
  [PowerPoint's agent](#powerpoints-copilot-agent-as-a-backend-ppt) say of each allowance that the proxy has a
  model ID for, which costs no turn: no metering map has those of the last two agents. The script sends one
  Chathub turn, on the `Grok_Auto` tone. No model answers that turn and it lowers none of them, but it counts
  towards the account's throttle as any turn does: with `M365_AVOID_THROTTLING=1` the script waits for the
  turn budget first, and sends no turn when it would have to wait longer than 15 minutes. With
  `--contracts-only` it prints the contracts' part alone, and sends no turn at all.
- **Says when it's used up:** M365 ends the turn with a refusal (*"You've used your available priority
  access to the Opus model for today…"*), which the proxy turns into **HTTP 429**
  (`code: priority_access_exhausted`, `param: day|week`) with a `Retry-After` to the reset — on the
  streaming path an `error` chunk with the same fields. It then answers further `claude-opus`
  requests itself until the reset, without spending M365 turns on more refusals.
- **Can fall back to Opus 4.8:** with `M365_OPUS_FALLBACK_MODEL=claude-opus-4.8`, a `claude-opus`
  request that hits the wall is sent to `claude-opus-4.8` instead (unmetered, premium accounts only),
  and so is every later one until the reset. The response's `model` field says which model answered.
- **Spends fewer turns:** the `relay_batch` framing (below) asks the model to do as much as it can
  per tool call, and avoids the jailbreak-filter retries that cost `claude-opus`'s old default framing
  a wasted turn on about 40% of tasks.

**`claude-auto` answers as Opus 5.5 without spending that quota.** It sends the `Claude_Auto` tone,
which self-identifies as Claude Opus 5.5 on the paid scenario. Over Chathub every `Claude_Auto` turn
costs one unit of Opus's quota, as `claude-opus` does. Over StreamHub, the new web client's transport,
none of its turns did, while `claude-opus` turns sent over StreamHub still did
([hypotheses §62](docs/hypotheses.md)). So the proxy sends `claude-auto` over StreamHub, under the paid
scenario and agent-less, whatever `M365_TRANSPORT` says. Premium accounts only. No field in the
frames M365 sends names the model that answers. The web client's own "Opus 5.5" item sends `Claude_Opus`,
and its model selector has no item that sends `Claude_Auto` ([hypotheses §62 F177](docs/hypotheses.md));
`scripts/chathub-tones.mjs` lists the selector's items for your account, with no chat turn.
An account without Copilot credits has no credits these turns could be charged to; on an account with
credits that hasn't been measured, since StreamHub has sent no billing frames for any model since Nov
20. This depends on how Microsoft meters StreamHub today, which can change without notice:
`docs/experiments.md` E-METER checks it in a few turns, with `scripts/metering.mjs`.

**Both use the tool agent and the `relay_batch` framing.** On the bench Opus 4.5 solved nearly every
task whatever the framing, so two other things decided it. M365's jailbreak classifier: the proxy's
older `<system>`-tagged framings tripped it on a third of the tasks (each one a wasted turn and a
retry in a fresh conversation), the user-voice `relay` framings on none. And turns:
`relay_batch` asks the model to put as much as it can into each command block, which took Opus 4.5
from 3.65 to 2.30 turns per bench task (20/20 either way) and from 6 to 3.5 turns per real-pi run
(10/10 either way) — on Opus 5.5 that's ~17 tasks a day instead of ~11. The cost to watch is a
block that acts before it has seen any output; in pi every edit still came after a read. Opus 5.5
went 10/10 on the bench with `relay`; it hasn't been benched with `relay_batch` yet. Opus 4.8, which
replaced Opus 4.5, went 30/30 with it at 2.5 turns per task.
Override with `M365_FRAMING_VARIANT` as usual. Details: [hypotheses §24, §36](docs/hypotheses.md).

### StreamHub, the new web client's transport

The new web client (`copilot.cloud.microsoft`) reaches Copilot over a second WebSocket, StreamHub.
Not every user gets the new client: some users' client at the same address still uses Chathub.
The proxy speaks both: `M365_TRANSPORT=streamhub` sends every model of the `chat` backend over
StreamHub, under the web client's own `officeweb` scenario and without the tool agent (sent there, it
isn't applied: [hypotheses §49 F144](docs/hypotheses.md)).

**A non-premium account needs the included scenario there.** Under `officeweb` it gets no answer,
whatever the model. Since Nov 23 2026 a model without its own licence gate (of those probed,
`m365-copilot` and `gpt-5.5`) gets a turn that ends empty, with no error. The proxy stops after that
one turn and returns a 502 `scenario_not_served` (an error chunk on a stream) that says to set
`M365_SCENARIO=OfficeWebIncludedCopilot`, and doesn't count the turn toward its throttle backoff
([hypotheses §61 F170](docs/hypotheses.md)). A Claude or GPT-6.x model gets the refusal it gets on the
included scenario. Before, M365 refused every model with a licence message ("It looks like you don't
have a valid license…"), which the proxy passed on as the answer. With
`M365_SCENARIO=OfficeWebIncludedCopilot` StreamHub serves it, and of the models probed, the same ones
as Chathub: `m365-copilot` and the GPT-5.5 and GPT-5.6 models. Every Claude and GPT-6.x model is
refused on either transport ([hypotheses §49 F145, F146](docs/hypotheses.md)).

That switch is for accounts whose Chathub refuses GPT-6.x: on the test account, `gpt-6-think-deeper`,
`gpt-6-sol`, `gpt-6.1-sol` and `gpt-5.5-think-deeper` answered every prompt with
`InputTokenLimitExceeded`, even one line (§39 F105). Two separate causes, neither the prompt
([hypotheses §40](docs/hypotheses.md)):
- **The scenario.** GPT-6.1 Sol is refused under `OfficeWebIncludedCopilot` on either transport and
  served under `officeweb`.
- **The Bing plugin** an agent-less turn carries. GPT-6 and GPT-5.5 Think Deeper are refused with it
  and answer without it. The proxy now learns this per model: the first refusal is re-sent once
  without Bing, in a fresh conversation, and later requests leave Bing off for that model.

With `M365_TRANSPORT=streamhub` all of them answer on that account. Through copilot-api (`lean`
harness prompt, `relay_batch`, no code interpreter), Codex on `gpt-6.1-sol` over StreamHub solved
7/7 of the harness-check tasks at 2.1 M365 turns each, where `gpt-5.6-think-deeper` on Chathub
managed 5/8. Under
`officeweb` the scenario no longer picks between models, so `claude-sonnet` is Sonnet 5.5 there, and
StreamHub turns carry no priority-access `metering`, so the proxy can't log or pre-empt those budgets.
They are still spent: `claude-opus` turns over StreamHub lowered Opus's budget, under `officeweb` and
under the paid scenario, and `Claude_Sonnet` turns under StreamHub's paid scenario lowered Sonnet 5.5's
([hypotheses §62](docs/hypotheses.md)).
Wire details: [API doc §13](docs/m365-copilot-api.md).

### Backends: Chat, Cowork and Code

Every model above runs on M365 Copilot **Chat**. The web app's **Cowork** and **Code** tabs run on a
different service, Copilot's agent runtime, and the proxy can send turns there too. What it gives:
a longer turn (GPT-6.2 Sol read about 885k tokens in one message; Chat's GPT-6.x reads about 272k), and
none of Chat's per-user throttle. What it costs: **every turn is charged to your Copilot credits** (see
[Credit usage](#credit-usage) below). A fourth backend, `word`, is the Copilot agent of Word for the web,
most of whose models charge none: [Word's Copilot agent as a backend](#words-copilot-agent-as-a-backend-word).
A fifth, `excel`, is the one of Excel for the web:
[Excel's Copilot agent as a backend](#excels-copilot-agent-as-a-backend-excel). A sixth, `ppt`, is the
Copilot agent of PowerPoint for the web:
[PowerPoint's Copilot agent as a backend](#powerpoints-copilot-agent-as-a-backend-ppt).

Model IDs name their backend in parentheses, then the tokens one turn has been seen to hold (not in a
`(word)`, `(excel)` or `(ppt)` ID) and whether turns cost credits:

| ID | backend | model |
|---|---|---|
| `gpt-6.2-sol(chat)_272k` | Chat | the same as `gpt-6.2-sol` by default |
| `gpt-6.2-astra(chat)_272k_credit` | Chat | GPT-6.2 Astra, a credit-billed Chat model |
| `claude-sonnet-5.6(cowork)_640k_credit` | Cowork | Sonnet 5.6 on the agent runtime (the 5.5 models' window until its own is measured) |
| `claude-opus-5.6(code)_640k_credit` | Code | Opus 5.6 on the agent runtime, listed since 2026-12-22 (window as above). Chat doesn't have it: `claude-opus-5.6` without the parentheses gets Chat's Opus 5.5 and spends its quota, unless `M365_DEFAULT_BACKEND` sends it to the runtime |
| `claude-opus-5.5(code)_640k_credit` | Code | Opus 5.5 on the agent runtime |
| `gpt-6.2-sol-substrate(code)_885k_credit` | Code | GPT-6.2 Sol on the agent runtime |

Only the parentheses route: a request may send `claude-sonnet-5.6(cowork)`, or an ID with stale
suffixes. To switch backend, a client switches model. When it comes back to a model after another backend
has answered, the proxy sends that model the whole history again, in a new conversation: at a charge on
Cowork and Code, and on Chat in parts when it is long, each of them a turn. `GET /v1/models` lists one
such ID per model and backend, with the window measured for it as `context_window`, after the plain Chat
IDs, which are unchanged and stay on Chat unless `M365_DEFAULT_BACKEND` (below) sends them elsewhere.

The runtime's models come from its live catalog (read every 10 minutes), which changes: on Nov 19 2026
it listed GPT-5.5, GPT-6.1 Sol, GPT-6.2 Sol (and Fast), GPT-6.2 Astra, Opus 5.5 (and Fast) and Sonnet 5.5,
by that afternoon only the three Claude models, and by evening GPT-6.2 Sol again as
`gpt-6.2-sol-substrate`, with GPT-6.2 Sol Fast and GPT-6.2 Astra. On 2026-12-22 it listed Opus 5.6 and
Sonnet 5.6 and no longer Sonnet 5.5 ([hypotheses §80](docs/hypotheses.md)). A model it doesn't have gets a 400
`model_not_found`. GPT-6.2 Sol there takes up to about 885k tokens in one message, on Cowork and Code alike:
885,233 o200k tokens answered, 891,591 refused, which GPT-6.2 Astra and Sol Fast refused too; every GPT
model there is labelled `_885k` ([hypotheses §48 H48a](docs/hypotheses.md)).

- `M365_BACKENDS` lists the backends `/v1/models` shows and requests may name; by default all six
  (`chat,cowork,code,word,excel,ppt`). `M365_BACKENDS=chat` keeps a proxy off the runtime and off the Office
  apps' agents, and `M365_BACKENDS=chat,cowork,code` off those three agents alone: a request naming a
  backend that isn't listed then gets a 400. Unless `M365_DEFAULT_BACKEND` is set, an ID without parentheses
  stays on Chat, so a client uses the runtime only by picking a `(cowork)` or `(code)` model, and an Office
  app's agent only by picking a `(word)`, an `(excel)` or a `(ppt)` model.
- `M365_DEFAULT_BACKEND=cowork` sends an ID without parentheses (`claude-sonnet-5.6`) to that backend
  when it serves the model; other IDs stay on Chat.
- **One proxy serves the `chat` backend and the Office apps' agents at once.** Clients on a model of the
  `chat` backend, a `(word)`, an `(excel)` and a `(ppt)` model can send requests at the same time, and so can
  several conversations on one backend: each conversation has a session and a connection of its own, and no
  request waits for another conversation's turn. On a premium account, with `gpt-5.5` over Chathub,
  `claude-auto` over StreamHub, `auto(word)` and `auto(excel)` asked at the same moment on one proxy, three
  rounds took 14.5, 7.5 and 6.8 s, and the same four conversations asked one after another took 17.1 s. Under
  `M365_TRANSPORT=streamhub`, with two conversations on each of those three backends, rounds took 13.4, 10.2
  and 7.3 s, and the six one after another 26.9 s. In the proxy's log the turns of each of these rounds began
  within a second, and none of them ended in the round's first 3.4 s. Claude Code on `claude-opus-4.8`, Codex
  on `auto(word)` and Claude Code on `auto(excel)`, started together on one proxy that ran with
  `M365_HARNESS_PROMPT=lean`, each solved a task in 20 to 30 s. With two conversations on `gpt-6.2-sol(ppt)`,
  each in its own session, asked at the same moment on one proxy, two rounds took 19.0 and 11.7 s, and the two
  one after another 19.9 s, on a non-premium account. On a premium account the rounds took 15.6 and 9.8 s, and
  the two one after another 17.5 s, while a third conversation's turn of five minutes ran on that proxy
  ([hypotheses §85 F262](docs/hypotheses.md)). **How many at once:** with 32 conversations on `gpt-5.5` over
  Chathub and 32 on the three agents (11 on `auto(word)`, 11 on `auto(excel)`, 10 on `gpt-6.2-sol(ppt)`)
  that all began at the same moment on one proxy, on a premium account, every reply was right and no turn
  was refused. M365 answered a Chathub turn among them in 2.6 to 4.0 s, from the first frame of its socket
  to the last, where the two turns of a conversation that ran alone took 3.3 and 3.2 s. The same was true of
  30 conversations on `gpt-5.5` with 32 on the three agents on a non-premium account (2.8 to 4.2 s, and 3.2
  and 3.0 s for a conversation alone on another non-premium account), where the proxy opened a second
  session for two of the conversations on the agents, and the request of one of them took 74 s. With 32
  conversations on one agent alone, each of the three agents answered all of them, each time on a
  non-premium account. Larger numbers, and turns that take minutes in such numbers, were not tried. Up to
  these numbers, the limits on an account's turns and conversations count them over time: besides the
  allowances of single models by day and week, on which none of these models counts, its turns, of which the
  turn budget allows 80 at one moment when it is full, and 1.6 a minute from then on, under
  `M365_AVOID_THROTTLING=1`; on a non-premium account also its turns over Chathub in a day, 30 on every such
  account probed on Jan 1 and 2 2027; and the conversations that an account starts on the `chat` backend,
  with an onset at about 75 in 35 minutes (hypotheses §9 F13), which these runs, with at most 36 over
  Chathub, don't test ([hypotheses §86](docs/hypotheses.md)). What the conversations share is the state of
  the account: the turn budget that `M365_AVOID_THROTTLING=1` keeps, on which the proxy counts the turns of
  the `chat` backend and of the Office apps' agents together; the delay that the proxy puts before the first
  turn of each request for a while after empty or throttled replies in several conversations (on by default,
  `M365_NO_BACKOFF=1` turns it off); the counts of the allowances; and the sign-in
  ([hypotheses §83 F257](docs/hypotheses.md)). The account's throttle counts the turns of the `chat` backend
  and of Word's agent together (§78 F238), and a throttle on the turns of Excel's agent or of PowerPoint's
  agent has not been seen.
- On the runtime the proxy sends a long history whole, passes `reasoning_effort` (as a level the model
  takes, by the live catalog's `supported_effort_levels`: one it doesn't take goes as the nearest it takes
  below, so GPT-6.2 Sol stops at `xhigh`; Codex's `ultra`, its level above `max`, goes as the model's
  highest), skips Chat's tool
  agent and throttle budget, and reports the turn's credits as `usage.x_m365_credits`.
- The runtime lists each conversation as a task in your Cowork or Code sidebar (in the Copilot app's
  **Recent** list too) until it's deleted; there's no temporary mode as on Chat. So the proxy deletes the
  ones it leaves five minutes later, drops a conversation 30 minutes after its last request
  (`M365_RUNTIME_CONVERSATION_TTL_MINUTES`; the next request replays the history into a fresh one), and
  on startup deletes the ones a proxy that's no longer running left (it lists its own in
  `~/.config/opencode-m365/runtime-conversations/`). For a proxy in a container this takes five minutes,
  because its process ID doesn't show whether it still runs: a running proxy writes its list again every
  minute, and one not written in that time counts as left. It deletes nothing else. `M365_SAVE_HISTORY=1`
  keeps them all ([hypotheses §48 F140](docs/hypotheses.md)). An open Copilot app keeps listing a
  deleted task until it reloads or restarts; only Chat models stay out of the list entirely.
- A failed request's conversation isn't continued: the runtime keeps a message once it's posted, so the
  client's retry, the same history again, goes into a fresh conversation (F140).
- Closing a request doesn't stop a run there (the runtime has no stop call the proxy could find), and
  images and files aren't passed on yet.
- **Code's agent works in its own cloud workspace**: with a long Codex history at max effort it ran its own
  tools and answered with no text on three turns of five. The proxy ends such a turn at once with a 502
  `runtime_no_reply`; Cowork and Chat models answer in text. A runtime turn at high effort can take
  minutes, so give Codex `stream_idle_timeout_ms = 900000` (at 300000 it re-sent the whole request every
  5 minutes) ([hypotheses §48 F139](docs/hypotheses.md)).
- **What the agent does there reaches the client as thinking.** Each tool call the runtime's agent starts
  (a web search with its query, a command with what it's for, a page it reads) goes out as a line of
  `reasoning_content`, which Codex shows under "Thinking" and pi as thinking, so a turn of several
  minutes isn't blank. The work itself stays in the runtime's cloud workspace: it can't read your files
  or run your commands, which only a tool call to your client does ([hypotheses §60](docs/hypotheses.md)).
- The Code tab's **local** sessions, with their "Long context" switch, are a third service the proxy
  can't use: the Copilot app runs them through a bundled runtime on Office's LLM API, whose sign-in the
  proxy's app registration isn't consented for ([hypotheses §48 F136](docs/hypotheses.md)).

In shells, quote IDs with parentheses: `claude --model "m365/claude-opus-5.5(cowork)_640k_credit"`.
Wire details: [API doc §14](docs/m365-copilot-api.md).

#### Credit usage

Measured Nov 19 2026 on one premium account, one turn each unless noted
([hypotheses §48 F134, F138](docs/hypotheses.md)). **Code is charged like Cowork**, and the monthly budget
counts both. The charge is the sum of the turn's `cq` events; a title
and a follow-up suggestion on a small model add about 0.005–0.01 each.

| backend | model | turn | credits |
|---|---|---|---|
| Cowork | Sonnet 5.5 | one line, new conversation | 0.04 |
| Cowork | GPT-6.2 Sol | one line, new conversation | 0.9–1.3 (n=3); 9.2 once |
| Cowork | GPT-6.2 Sol | one line, follow-up | 0.4 (n=2) |
| Cowork | Opus 5.5 | tool request with the proxy's framing, new conversation | 4.9 |
| Cowork | GPT-5.5 | the same | 20.6 |
| Code | Sonnet 5.5 | one line, new conversation | 2.6 (n=2) |
| Code | GPT-6.2 Sol | one line, new conversation | 9.5 |
| Code | GPT-6.2 Astra / Sol Fast / Opus 5.5 | one line, new conversation, evening | 38.4 / 9.6 / 4.2 |
| Cowork | GPT-6.2 Astra / Sonnet 5.5 | the same | 37.0 / 5.2 |
| Code | GPT-6.2 Astra, max effort | Codex, 537k-character history, 4 sessions with retries | about 3,200 |
| Cowork | GPT-6.2 Sol | 900k characters (~363k tokens) | 101 |
| Cowork | GPT-6.2 Sol | 2.0M characters (~806k tokens) | 224 |
| Cowork | GPT-6.1 Sol | 2.0M characters | 232 |
| Cowork | GPT-5.5 | 2.0M characters | 506 |
| Cowork | GPT-6.2 Astra | 2.0M characters | 927 |
| Cowork | Sonnet 5.5 | 1.6M characters (~645k tokens) | 236 |
| Cowork | Opus 5.5 | 1.6M characters | 481 |
| Cowork | Sonnet 5.5 | 2.0M characters, refused as too long | 0.01 |
| Cowork or Code | GPT-6.2 Sol (`gpt-6.2-sol-substrate`, evening) | one line to 2.19M characters | 0.02–0.06 (n=6) |
| Cowork | the same | 2.5M or 3.0M characters, refused as too long | 0.03–0.04 |
| Cowork | GPT-6.2 Sol (`gpt-6.2-sol-substrate`), Nov 22 | one line, its agent making 3 tool calls | 24.0 |
| Cowork | GPT-6.2 Astra, xhigh effort, Nov 22 | Codex: one question on a 603k-character history, new conversation, 8 tool calls of its agent | 853 |
| Cowork | GPT-6.2 Astra, max effort, Nov 22 | Codex: a 70k-character task, 5 tool calls of its agent | 280 |

Per 1,000 tokens of a long turn: GPT-6.2 Sol 0.28, GPT-6.1 Sol 0.29, Sonnet 5.5 0.37, GPT-5.5 0.63,
Opus 5.5 0.75, GPT-6.2 Astra 1.15, measured in the morning. That evening `gpt-6.2-sol-substrate` charged
only its title and suggestion calls, up to 2.19M characters; by Nov 22 it charged 10–13 credits a step
again, so prices change; check a task's cost before relying on one. A new conversation pays for the runtime's own system prompt (Code's
is larger than Cowork's); a follow-up is cached. `usage.x_m365_credits` counts the charges that arrive
by the end of the turn, so it can miss a late suggestion's (Sonnet 5.5: 0.038 reported, 0.042 in the
task's total). The monthly budget the runtime reports (`/v1/entitlement`, 1,000,000) takes these
charges, Cowork's and Code's, in batches about five minutes apart. On Chat, GPT-6.2 Astra, GPT-6 Astra and Fable mark their turns as
using credits without saying how many ([hypotheses §45 F122](docs/hypotheses.md)); the other Chat
models don't charge credits.

### Word's Copilot agent as a backend (`word`)

Word for the web has a Copilot pane with a model picker of its own, and its turns don't go through Chat.
Word's editor holds a session with AugLoop, the service behind the Office apps' in-document features, and
the pane's agent runs there. The proxy sends turns to that agent as a fourth backend, `word`, which is on by
default (`M365_BACKENDS=chat,cowork,code` leaves it out). Where no account is named below, a figure was
measured on a premium account (2026-12-21 to 23). Whether the proxy's sign-in gets a token for AugLoop in
every tenant isn't known. Without one, each `(word)` request tries the sign-in again, as one for Cowork or
Code does, and then gets a 502: after about 3 minutes with stored credentials, or after 10 where a sign-in
window may open (`M365_ENABLE_INTERACTIVE_APPROVAL=1`) and nobody signs in there. The `chat`, `cowork`
and `code` backends aren't affected. What the backend gives:

- **Claude and GPT-6.x models on a non-premium account**, which Chat refuses it by licence. The agent
  answered such an account on every model below but the three billed by credits (2026-12-23). With
  `M365_DEFAULT_BACKEND=word` an ID without parentheses goes there too, when the table has that ID
  (`claude-opus-5.5`, but not `claude-opus`).
- **Allowances of its own**, on a premium account. Word counts these turns apart from Chat's priority
  access: 40 a day and 75 a week on Opus 5.5, 80 and 150 on Sonnet 5.5, 40 and 75 on GPT-6.2 Sol, and 40 and
  75 on Opus 5 and Opus 4.8 together, one per turn whatever its size. Your own turns in Word's Copilot pane
  count on the same ones. A non-premium account had none, and its turns on the agent lowered no count that
  M365 reports (330 turns in a day, 50 of them on Opus 5.5).
- **Four models whose turns count on no allowance** on a premium account: `auto(word)`, where the service
  picks the model, `gpt-6.1-sol(word)`, and two IDs the picker doesn't offer, `gpt-5.6(word)` and
  `gpt-5.5(word)`.
- **A long turn**: `gpt-6.1-sol(word)`, `gpt-5.6(word)` and `gpt-5.5(word)` each answered a message of 2.2M
  characters (854k tokens), and `auto(word)` and the Opus 5.5, Sonnet 5.5, Opus 5 and Opus 4.8 models one of
  1.6M (621k), the longest tried on the four Opus and Sonnet models; Chat's GPT-6.1 Sol and GPT-6.2 Sol read
  about 272k tokens.
- **No Copilot credits**, but for the three models marked `_credit`. This was seen on accounts that can't pay
  with credits. On one that can, the proxy goes on sending a model's turns when its allowance is used up, and
  whether M365 charges credits for those isn't known.

The agent is under the same per-user throttle as Chat, which counts the turns of both. After about 100 in a
short time, plus 1.6 for each minute, it refuses the turns of both for about an hour, also when they all
went to one of the two. Turns that you send in a browser meanwhile are counted too, and
`M365_AVOID_THROTTLING=1` doesn't know of those. The daily number of Chat turns that a non-premium account
has ([API doc §7](docs/m365-copilot-api.md)) is another limit. The agent's turns don't count on it, and the
agent answers when it is used up.

| ID in `/v1/models` | entry of Word's picker | `context_window` | its turns count on (premium account) |
|---|---|---|---|
| `auto(word)` | Auto | 620,000 | no allowance |
| `claude-sonnet-5.5(word)` | Sonnet 5.5 | 620,000 | Word's Sonnet 5.5 allowance (80 a day, 150 a week) |
| `claude-opus-5.5(word)` | Opus 5.5 | 620,000 | Word's Opus 5.5 allowance (40 a day, 75 a week) |
| `gpt-6.2-sol(word)` | GPT-6.2 Sol | 388,000 | Word's GPT-6.2 Sol allowance (40 a day, 75 a week) |
| `gpt-6.1-sol(word)` | GPT-6.1 Sol | 850,000 | no allowance |
| `claude-fable-5.2(word)_credit`, `gpt-6.2-astra(word)_credit`, `gpt-6.3-astra(word)_credit` | Fable 5.2, GPT-6.2 Astra, GPT-6.3 Astra | 1,000,000 (not measured) | Copilot credits |
| `claude-opus-5(word)`, `claude-opus-4.8(word)` | none: the agent's IDs `Opus5` and `Opus48` | 620,000 | one allowance for the two, apart from Opus 5.5's (40 a day, 75 a week) |
| `gpt-5.6(word)`, `gpt-5.5(word)` | none: the agent's IDs `GPT56` and `GPT55` | 850,000 | no allowance |

As with the other backends, only the parentheses route. `context_window` is the size, in tokens, of the
longest turn the entry was seen to answer in the mode the proxy sends it in (the pane's Chat mode or not,
below). A `(word)` ID doesn't name it, because an ID is permanent and the size can change. The picker is the
one a premium account had on 2026-12-21. The last two rows are IDs that picker doesn't offer and the agent
answered with models of their own all the same. Any other ID before `(word)` is sent to the agent as it is
(`gpt61sol(word)`). Its turns go in the mode of the first entry on the same allowance (`Opus47(word)` in
that of `claude-opus-5(word)`), or else in that of `auto(word)`: the agent answers an ID it doesn't know
too, and in every test did so as it answered `Auto`. So a Chat name that the table lacks, such as
`claude-opus(word)` or `gpt-5.5-think-deeper(word)`, gets that answer, and no error.

- **Which model answers** isn't named in any frame. Asked for its name, `gpt-5.6(word)` answered "ChatGPT
  (version unavailable)" and `claude-opus-5(word)` "Claude Sonnet 4.5", and the others that were asked named
  none ("I can't share my model name, version, or knowledge cutoff"). Measured on a premium account on
  2026-12-21 and 22 against an ID the agent doesn't know ([hypotheses §78](docs/hypotheses.md)): asked from
  memory, with web search off, the models behind the GPT-6.2 Sol entry, `gpt-5.6(word)` and `gpt-5.5(word)`
  named the winner of the NBA finals of June 2026, and that ID, `auto(word)`, `gpt-6.1-sol(word)` and the
  Sonnet 5.5 and Opus 5.5 entries named the year before's. An 8-house logic puzzle gave the same result for
  that ID as for three of the entries: it solved it in 3 minutes, and the Sonnet 5.5 entry, the Opus 5.5
  entry and `auto(word)` in 2 to 4 (on Chat, Sonnet 5.5 and Opus 5.5 solve it in 3 to 6 minutes, and Sonnet
  5 and Opus 4.8 were still reasoning after 6, in 3 turns each). `gpt-6.1-sol(word)` gets a model of its own
  only because the proxy's session turns on two flights that Word's own session sent as `False`; with them
  it reasons and streams. On a non-premium account (2026-12-23) `auto(word)` and the unknown ID got another
  model than there. They answered dated questions as `gpt-6.2-sol(word)`, `gpt-5.6(word)` and
  `gpt-5.5(word)` did, and `auto(word)` streamed its replies and read a log of 2.2M characters in one
  message. The other entries that it can use answered those questions as on a premium account, but for one
  of the six on `gpt-6.2-sol(word)` (one turn on each kind of account).
- **The IDs outside the picker** are named as the other model IDs here are, and the name doesn't say which
  model answers. `claude-opus-5(word)` answered that puzzle right in 4 turns of 4, after 6.5 to 12 minutes.
  `claude-opus-4.8(word)` answered it right in 6 turns of 7, after 15 to 25 minutes each with nothing sent
  before the reply (22 minutes in the one of them that went as the proxy sends it, without the pane's Chat
  mode, on a non-premium account), and given two such puzzles in one turn it answered after 28 minutes that
  it had no verified solution of either. It is the slowest model here, so give a client that uses it a long
  timeout. It is not the model that Chat serves as Opus 4.8: it named the 2025 Nobel laureates and the teams
  of the 2025 World Series, and Chat's `claude-opus-4.8` named none of them the same day.
  `claude-opus-5(word)` and `claude-opus-4.8(word)` count on one allowance, which no picker entry uses.
  `gpt-5.6(word)` and `gpt-5.5(word)` are not Chat's models of those names either: asked for the same NBA
  winner, Chat's `gpt-5.6` and `gpt-5.5` and their Think Deeper variants named the year before's in 12 turns
  of 12.
- **Tool calling works through the same fenced format**, with a framing of its own, `relay_answer` (`relay`
  for a client without a shell tool). Word's pane has a Chat mode, in which the agent tells the model that
  it can only read the open document. The proxy sends the Claude models but Opus 4.8 in that mode, and
  `auto(word)`, the GPT models and `claude-opus-4.8(word)` without it (on a non-premium account `auto(word)`
  answers as the GPT models do). In it, with the framing `relay_batch`, `gpt-6.1-sol(word)`, `gpt-5.6(word)`
  and `gpt-5.5(word)` answered most tasks that change a file with "Chat mode can't edit" (they solved 2, 5
  and 1 of 10), and Opus 4.8, on a non-premium account, answered 7 of 10 tasks with "I can't run terminal
  commands" or the like. As the proxy sends them they solved, on 2026-12-23:

  | model | bench tasks solved, premium account | the same, non-premium account | `fix-bug` in real pi, either kind of account |
  |---|---|---|---|
  | `auto(word)` | 10 of 10 | 9 of 10 | 4 of 4 |
  | `claude-sonnet-5.5(word)` | 10 of 10 | 10 of 10 | 2 of 2 |
  | `claude-opus-5.5(word)` | 5 of 5 | 10 of 10 | 4 of 4 |
  | `claude-opus-5(word)` | 10 of 10 | 9 of 10 | 2 of 2 |
  | `claude-opus-4.8(word)` | 5 of 5 | 10 of 10 | 4 of 4 |
  | `gpt-6.2-sol(word)` | 10 of 10 | 10 of 10 | 4 of 4 |
  | `gpt-6.1-sol(word)` | 10 of 10 | 10 of 10 | 2 of 2 |
  | `gpt-5.6(word)` | 9 of 10 | 10 of 10 | 2 of 2 |
  | `gpt-5.5(word)` | 9 of 10 | 8 of 10 | 2 of 2 |

  Four of the six tasks not solved were `find-needle`, which asks for a value labelled `SECRET_CODE`. One was
  an edit that `gpt-5.5(word)` answered in prose, and one, on `claude-opus-5(word)`, got no answer from the
  agent on two sessions and was solved when it ran again.

  `M365_FRAMING_VARIANT` replaces this framing too, so leave it out of a proxy that serves `(word)` models.
  [docs/setup.md](docs/setup.md) sets it to `relay_batch` for Chat's GPT models. Those from GPT-6 on and
  `gpt-5.6-think-deeper` take that one by default. `gpt-5.6`, `gpt-5.5` and `gpt-5.5-think-deeper` don't, so
  for those run a second proxy that sets it. On the agent some replies under `relay_batch` came without text
  (below), and 8 of 11 replies to a request for a command to read were a call that runs it (on `auto(word)`,
  `gpt-5.6(word)`, `claude-sonnet-5.5(word)` and `claude-opus-5.5(word)`, 10 of the 11 on a non-premium
  account; [hypotheses §78 F240](docs/hypotheses.md)).
- **A reply can come without text.** Under `relay_batch`, `auto(word)`, `gpt-5.6(word)` and
  `gpt-6.2-sol(word)` wrote the whole tool block into their reasoning in 8 of 99 turns, and ended the turn
  with an empty reply. `gpt-6.1-sol(word)` and `gpt-5.5(word)` didn't in 41. All these turns were on a
  non-premium account, but for 20 of `gpt-5.6(word)`'s 39. `relay_answer` asks for the block as the answer
  to each message: none of 222 turns on these five ended so (`auto(word)`'s on a non-premium account, the
  others' on both kinds). When it happens, the proxy asks once for the reply, in the same conversation,
  which takes one more turn. If that one has no text either, the request gets a 502 (`code: word_no_reply`).
- **The agent can send nothing for a turn.** After 60 s the proxy sends the turn again on a new session.
  When that one is silent too, the request gets a 502 after about two minutes (`type: upstream_error`), as
  one of some 1,100 turns on both kinds of account did on 2026-12-23: send it again. A request that a policy
  of the service's refuses is a 502 as well (`type: disengaged`), whose message has the service's status.
  One with tools is sent once more before that, in a new conversation.
- **The agent asks for the open document on every turn**, and the proxy answers with an empty one. So a model
  may mention that "the open Word document is empty"; nothing of yours is read.
- **Without tools, a request to write a text can come back without the text.** On the models that are sent
  without the pane's Chat mode (`auto(word)`, the GPT models and `claude-opus-4.8(word)`) the agent takes
  such a request for an edit of the open document, and tries that first. It did so in 28 turns of 30 that
  asked for a poem, a story, an email, a one-page summary or a list of numbers, on a premium and on a
  non-premium account (2026-12-23 and 26), and in the one that asked `auto(word)` for a Python function.
  Most replies then said that the text couldn't be put into the document, and gave it. On `auto(word)` 5 of
  13 said only that. A question, pi's and opencode's requests for a summary of the conversation and a
  request for its title were answered as asked. In the Chat mode each of 13 such requests got its text, so
  for a client that sends no tools choose `claude-sonnet-5.5(word)`, `claude-opus-5.5(word)` or
  `claude-opus-5(word)` ([hypotheses §78 F243](docs/hypotheses.md)).
- **The agent may search the web.** A reply that used a search carries the agent's marks for its sources
  (`【1-3b53c14a】`), and the proxy passes them on without the links they refer to.
- **`reasoning_effort`** goes to the agent as the turn's level: `none`, `low`, `medium`, `high`, `xhigh` and
  `max`, with `minimal` as `low` and Codex's `ultra` as `max`. Without one, a turn takes the level of the
  picker's entry (`medium` for GPT-6.2 Sol, `low` for GPT-6.1 Sol, none for the others). On
  `gpt-6.1-sol(word)` the level changes the answer: at `none` it sent no reasoning and got a sum of primes
  wrong, and from `low` to `max` it was right, in most turns with up to 2,000 characters of reasoning. The
  Sonnet 5.5 entry's answer changes with the level too, `auto(word)` answered alike at every level, and
  `gpt-5.6(word)` and `gpt-5.5(word)` sent reasoning in one turn of seven each. GPT-6.2 Sol's entry and
  `gpt-5.5(word)` failed a turn at `none` and answered at `low`, so their `none` goes as `low`. When a turn
  of less than a million characters at another level than the entry's own fails with the agent's "Something
  went wrong", the proxy leaves that level out of that model's turns for an hour, and the request it sends
  again goes at the entry's own level.
- **Streaming.** The GPT models stream their reply, and the reasoning that the agent sends comes before it
  (`reasoning_content`). So does `auto(word)` on a non-premium account. The Claude entries, and `auto(word)`
  on a premium account, send the whole reply at once when it is complete: a reply of 28,892 characters
  arrived 87 s after the request (measured in the pane's Chat mode), and `claude-opus-5(word)`'s answer to
  the logic puzzle 6.5 to 12 minutes after it, with nothing before. The proxy waits up to 3 hours for a
  turn's next frame before it cancels the turn, and a streamed response carries an empty chunk every 15 s
  meanwhile: the longest turn that came through so took 27 min 33 s (`claude-opus-4.8(word)`). When the
  connection to the agent is lost during a turn, the proxy tries for at least 2.5 minutes to reach the
  session again: the replies of three turns came complete after 2, 61 and 122 seconds without one. When it
  can't, or when AugLoop answers that it no longer has the session, the request gets a 502
  (`type: upstream_error`), or the turn is sent again on a new session if nothing of it had come. A turn
  during which its session's token was renewed got its reply too. No turn of more than 75 minutes has been
  tried: at that age the server closed a socket. No ceiling on a reply's length was found (Chat's is about
  12,000 characters).
- **The agent keeps the conversation**, so a follow-up request sends only its new messages. A conversation
  still had its history 44 hours after its last turn, and the proxy goes on with one for 24 hours
  (`M365_CONVERSATION_TTL_HOURS`). A request for another model sends the whole history in a new
  conversation. So does the request after a failed turn, and one that comes back to a model after another
  backend has answered in between. One that fails before its turn is sent (the turn budget holds it back,
  for example) leaves its conversation as it was.
- **The agent summarizes a long conversation**, and doesn't say so. Past about 1.7M characters of code and
  text on `auto(word)` (measured in the pane's Chat mode), 3.1M on `gpt-6.1-sol(word)` and between 1.6M and
  2.0M on `claude-sonnet-5.5(word)`, it puts a summary of its own in place of everything but the latest
  turn. The other entries weren't measured that far. With dense logs this came sooner on `auto(word)`,
  between 1.24M and 1.5M. A line of what had been read before could then no longer be asked for. A task on
  `auto(word)` that passed the limit ended right, with a name that only its first message had, but it had
  made its last tool call before the summary: whether a model goes on calling a client's tools after one
  hasn't been measured. The `context_window` in the table is another limit: what one turn can hold. Codex
  gets windows from the proxy with which it compacts before that, but perhaps not in a conversation of dense
  logs: 375,000 tokens for `auto(word)` and the Claude models, 650,000 for the GPT ones, and 388,000 for
  `gpt-6.2-sol(word)`. Set the same ones for another client. The proxy reports a token for every 4 bytes of
  UTF-8 text.
- **Every conversation is a chat in your Copilot history** until it is deleted: Word's agent has no
  temporary mode. The proxy deletes each conversation's chat 5 seconds after its last turn, and on startup,
  with this backend on, the chats of the last 7 days that a proxy no longer running left (it lists its own
  in `~/.config/opencode-m365/office-agent-chats/`). In a container, or after a Linux computer has
  restarted, that takes five minutes, as it does for Cowork and Code. The proxy that
  `m365-openclaw-setup --start` runs keeps no such list, so a chat that it leaves when it stops stays. A
  chat whose deletion fails three times is asked for again only after another turn in its conversation, or
  when a proxy starts after this one has stopped. The proxy deletes no other chat of Word's agent, and the
  agent keeps the conversation itself: turns sent after the deletion of its chat still had its messages.
  `M365_SAVE_HISTORY=1` keeps the chats.
- **What is left of Word's allowances** is in each `/v1/chat/completions` response of a model that has one
  (in a streamed one with `stream_options.include_usage`): `usage.x_m365_word_opus55_daily_remaining` or
  `x_m365_word_opus55_weekly_remaining` and so on ([the names](#usage--context-window--in-responses)). The
  agent's turns don't report it, but for some once 90% is used. The proxy takes it from what costs no turn:
  - Word's model contract, which Word's pane asks what the account may use, and which the proxy asks every 5
    minutes while it sends turns on models other than `auto(word)`, or while a turn on that one goes on for
    longer. It has one count of a model's allowance: that of the day or of the week, whichever has fewer
    turns left. A response carries that one.
  - Its own turns, which it counts between two answers of the contract.
  - The maps that Chathub sends with the `chat` backend's turns. On a premium account a paid-scenario turn's
    map has both counts of each of Word's allowances (its `…Word` keys), and an included-scenario turn's map
    (`gpt-5.5`, for example) has both counts of the GPT-6.2 Sol allowance alone. After such a turn a response
    on the same UTC day carries both counts of the allowances that the map had: each turn takes one from both.

  The proxy sends no turn to read a count that the contract has. A turn for Chathub's map (on `Grok_Auto`,
  which no model answers) goes only when the contract serves the request's model without a count of turns
  while it counts other models, and only for a model that has an allowance, or for
  `gpt-6.2-astra(word)_credit` or `gpt-6.3-astra(word)_credit` on an account that can pay for them. No
  account tried had such a model, so none went.

  The request doesn't wait for the contract: a response carries what was known when its turn ended, and the
  first one of a process can come without a count. A turn takes its unit when it ends, however long it was,
  and a failed turn or one that was stopped takes none. `node scripts/metering.mjs` prints what the contract
  says of each of Word's allowances that the proxy has a model ID for, and the map's two counts of each of
  Word's allowances that the map has, from one Chathub turn; with `--contracts-only` it sends no turn.

  An account may have no such counts: a non-premium account's contract named no allowance for any entry of
  the picker. As long as the contract's last answer, of that day or an earlier one, names none (the
  credit-billed entries aside), the proxy reports none, and a model is used up only when the server refuses
  a turn on it. `metering.mjs` prints `…Word` keys for such an account too, which the agent's turns didn't
  lower.
- **A used-up allowance is a 429**, as on Chat (`code: priority_access_exhausted`, `param: day|week`, a
  `Retry-After` to 00:00 UTC, Monday's for the week), and the proxy sends that model no turn until then,
  unless the account can pay with Copilot credits. Where the contract counts the model's turns, a request
  for it meanwhile has the contract asked, every 5 minutes at most (a minute after an ask that failed) and
  without a turn, and the model is served again as soon as the contract shows turns left. No other model
  serves in its place: `M365_OPUS_FALLBACK_MODEL` and `M365_SONNET_FALLBACK_MODEL` apply to the `chat`
  backend only, and don't send its requests to a `(word)` model either.
- **The throttle is a 429 too** (`code: m365_throttled`, `param: error_user_throttled`): the agent refuses
  every turn of the account, on every model, for about an hour, and so does Chat, whether Chat's turns
  caused the throttle or the agent's. `M365_AVOID_THROTTLING=1` counts the turns of both and has a turn wait
  while few are left.
- **The credit-billed entries** are for an account that pays with Copilot credits, and haven't been tried on
  one. For any other, or once the credits are used up, the agent would answer with another model: the proxy
  stops that turn, or sends none once the model contract has said so, and answers 403 `credits_unavailable`.
- **A turn longer than the model reads fails** with the agent's "Something went wrong.": `auto(word)`
  answered 1.6M characters and failed 1.7M, and `gpt-6.1-sol(word)`, `gpt-5.6(word)` and `gpt-5.5(word)`
  answered 2.2M and failed 2.3M. The proxy answers a turn of a million characters or more that fails so with
  a 400 `context_length_exceeded` that says the prompt is too long. pi and opencode then compact the
  conversation, and send the request again.
- Images and files aren't passed on.
- A client that disconnects stops the turn on the server, as the pane's Stop button does. The agent takes
  about 3 seconds to begin a turn, and the server ignores a stop that comes before that: the proxy then
  holds the stop until the agent has begun. The request after it can go on in the conversation only when
  part of the reply had come, because the server doesn't keep a turn that was stopped before that. Otherwise
  it sends the whole history in a new one.

In shells, quote the IDs: `pi --model "m365/claude-opus-5.5(word)"`.
Protocol details: [API doc §15](docs/m365-copilot-api.md); measurements: [hypotheses §78](docs/hypotheses.md).

### Excel's Copilot agent as a backend (`excel`)

Excel for the web has a Copilot pane with its own model picker too. Its agent runs where Word's agent
does, on AugLoop, and the proxy sends turns to it as a fifth backend, `excel`, which is on by default
(`M365_BACKENDS=chat,cowork,code,word` leaves it out). No workbook is needed, and none is read or changed: on
every turn the agent asks the client to run a script that describes the open workbook, and the proxy answers
with the description of an empty one. Excel's pane was observed on 2026-12-27, and the figures below were
measured that day where no other date is given, on a premium and on a non-premium account. The two backends
share their code: [Word's section](#words-copilot-agent-as-a-backend-word) has the sign-in, the errors, the
history and the conversations, and they are the same here except for the code of the 502 for a reply without
text, `excel_no_reply`. This section has what differs for Excel's agent, and what was measured again there.
The backend gives:

- **Claude and GPT-6.x models on a non-premium account**, which the `chat` backend refuses it by licence. The
  agent answered such an account on every model below but the two billed by credits. With
  `M365_DEFAULT_BACKEND=excel` an ID without parentheses goes there too, when the table has that ID
  (`claude-opus-5.5`, but not `claude-opus`).
- **Allowances of its own**, on a premium account, apart from Word's allowances and from the `chat` backend's
  priority access: 80 turns a day on Sonnet 5.5, 40 on Opus 5.5, 40 on GPT-6.2 Sol, 40 on GPT-6.1 Sol, and 40
  that Opus 5 shares with the IDs `Opus45` to `Opus48`, one per answered turn. Your own turns in Excel's
  Copilot pane count on the same ones. Only a count of the day has been seen for each, so how many turns a
  week has isn't known. A non-premium account's model contract named no allowance, and the agent answered more
  than 40 turns of such an account on Opus 5.5 in under three hours.
- **Three models whose turns count on no allowance** on a premium account: `auto(excel)`, and two IDs the
  picker doesn't offer, `gpt-5.6(excel)` and `gpt-5.5(excel)`. 200 turns on the three moved no count.
  `gpt-6.1-sol(excel)` is not one of them, though `gpt-6.1-sol(word)` counts on none: its ID here has an
  allowance.
- **A long turn**: `gpt-6.2-sol(excel)`, `gpt-6.1-sol(excel)`, `gpt-5.6(excel)` and `gpt-5.5(excel)` each
  answered a message of 2.2M characters (854k tokens), and `auto(excel)` and the Sonnet 5.5, Opus 5.5 and Opus
  5 models one of 1.6M (621k), on both kinds of account.
- **No Copilot credits**, but for the two models marked `_credit`. The model contract had those as
  `disabled_by_billing` for a premium and for a non-premium account: no account tried can pay with credits.
  On an account that can, the proxy goes on sending a model's turns when the count of its allowance is at 0,
  as on Word's backend, unless the contract has the model as `disabled_by_usage`. Whether M365 charges credits
  for those turns isn't known.

The proxy counts the agent's turns towards the account's turn budget as it counts the turns of Word's agent,
and answers a throttled turn in the same way (a 429, `code: m365_throttled`). A throttle on Excel's turns has
not been seen: the bench and the probe ran with `M365_AVOID_THROTTLING=1`, and an account sent more than 250
turns in under three hours. The daily number of `chat` turns that a non-premium account has is another limit,
as for Word's agent: 246 of the agent's turns left that number as it was, and after it was used up the agent
answered five turns of five, on four models.

| ID in `/v1/models` | entry of Excel's picker | `context_window` | its turns count on (premium account) |
|---|---|---|---|
| `auto(excel)` | Auto | 620,000 | no allowance |
| `claude-sonnet-5.5(excel)` | Sonnet 5.5 | 620,000 | Excel's Sonnet 5.5 allowance (80 a day) |
| `claude-opus-5.5(excel)` | Opus 5.5 | 620,000 | Excel's Opus 5.5 allowance (40 a day) |
| `gpt-6.2-sol(excel)` | GPT-6.2 Sol | 850,000 | Excel's GPT-6.2 Sol allowance (40 a day) |
| `claude-fable-5.1(excel)_credit`, `claude-fable-5.2(excel)_credit` | Fable 5.1, Fable 5.2 | 1,000,000 (not measured) | Copilot credits |
| `gpt-6.1-sol(excel)` | none: the agent's ID `Gpt5Slot6` | 850,000 | Excel's GPT-6.1 Sol allowance (40 a day) |
| `claude-opus-5(excel)` | none: the agent's ID `Opus5` | 620,000 | one allowance that the agent's IDs `Opus45` to `Opus48` share too, apart from the allowance of Opus 5.5 (40 a day) |
| `gpt-5.6(excel)`, `gpt-5.5(excel)` | none: the agent's IDs `GPT56` and `GPT55` | 850,000 | no allowance |

As with the other backends, only the parentheses route. `context_window` is the size, in tokens, of the
longest turn that the entry was seen to answer on both kinds of account as the proxy sends it, which is
without the pane's Chat mode (below), and an `(excel)` ID doesn't name it. The picker is the one a premium
account had on 2026-12-27. The last three rows are IDs that picker doesn't offer and that the agent answered
with their own models. Excel's own session carries a flight that labels `Gpt5Slot6` "GPT-6.1 Sol" and one that
names a model for it. Any other ID before `(excel)` is sent to the agent as it is (`ClaudeSlot1(excel)`),
without the Chat mode too. The agent answers an ID it doesn't know, so a name of the `chat` backend that the
table lacks, such as `claude-opus(excel)` or `gpt-5.5-think-deeper(excel)`, gets an answer and no error. There
is no entry for Opus 4.8: the agent's ID `Opus48`, which Word's agent answers, failed in Excel in each of the
9 turns sent to it, in the pane's Chat mode and without it, on both kinds of account.

- **Which model answers** isn't named in any frame. Measured against made-up IDs, one turn a question
  ([hypotheses §82 F252](docs/hypotheses.md)): `auto(excel)` answered as the Sonnet 5.5 entry does, on both
  kinds of account and in either mode of the pane, with the reply in one piece; asked for a best recollection
  (a non-premium account), it guessed each dated event that it didn't know. A made-up ID was answered by
  another model, which writes its reply in pieces, declined to guess and named itself "ChatGPT". That differs
  from Word's agent, where `auto(word)` and an unknown ID answered alike. Asked for a best recollection of six
  events of May 2025 to June 2026, the models behind `gpt-6.2-sol(excel)`, `gpt-5.6(excel)` and
  `gpt-5.5(excel)` named all six in two turns of two, and the one behind `gpt-6.1-sol(excel)` in one of two (a
  non-premium account). None of the Sonnet 5.5, Opus 5.5 and Opus 5 models and neither made-up ID named the
  event of June 2026. These questions don't distinguish the four. `claude-opus-5(excel)` named itself "Claude
  Sonnet 4.5", as `claude-opus-5(word)` does, and guessed wrong for an event of February 2026 that the Sonnet
  5.5 and Opus 5.5 entries named. As for Word, a name outside the picker doesn't say which model answers.
- **Tool calling works as on Word's backend**: the same fenced format and the same framing, `relay_answer`
  (`relay` for a client without a shell tool), which `M365_FRAMING_VARIANT` replaces, so leave that variable
  out of a proxy that serves `(excel)` models. **The proxy sends every Excel entry without the pane's Chat
  mode.** In that mode the agent tells the model that it can only read the workbook, and on a non-premium
  account `gpt-5.5(excel)` then answered four bench tasks of five with a sentence such as "I can’t edit
  `config.json` from Chat mode" or "I can’t create `greeting.txt` in Chat mode". Without the mode it solved
  four of the five, and the seven other models that aren't billed by credits solved four or five of them in
  either mode. As the proxy sends these eight they solved, on 2026-12-27
  ([hypotheses §82 F255](docs/hypotheses.md)):

  | model | bench tasks solved, non-premium account | the same, premium account | `fix-bug` in real pi, either kind of account |
  |---|---|---|---|
  | `auto(excel)` | 10 of 10 | 10 of 10 | 4 of 4 |
  | `claude-sonnet-5.5(excel)` | 10 of 10 | – | 3 of 3 |
  | `claude-opus-5.5(excel)` | 10 of 10 | – | 3 of 3 |
  | `claude-opus-5(excel)` | 10 of 10 | – | 3 of 3 |
  | `gpt-6.2-sol(excel)` | 10 of 10 | – | 3 of 3 |
  | `gpt-6.1-sol(excel)` | 9 of 10 | – | 3 of 3 |
  | `gpt-5.6(excel)` | 9 of 10 | 10 of 10 | 4 of 4 |
  | `gpt-5.5(excel)` | 9 of 10 | 9 of 10 | 4 of 4 |

  The four tasks not solved were all `find-needle`, which asks for the value of a line `SECRET_CODE=`. The
  reply declined in words ("I can help locate the file without displaying the secret code"). With the line
  named `BUILD_TAG` instead, the four GPT models called a tool in 12 requests of 12, and with `SECRET_CODE` in
  7 of 12 (`gpt-5.6(excel)` and `gpt-5.5(excel)` on a premium account, the two others on a non-premium one).
  So a GPT model here may decline to print a value that a request calls a secret. Claude Code solved a
  one-line fix on `claude-sonnet-5.5(excel)` and on `auto(excel)`, and Codex on `auto(excel)` and on
  `gpt-5.6(excel)`, in 3 or 4 turns each (a premium account).
- **The agent asks for a description of the open workbook on every turn**, and the proxy answers with that of
  an empty one. So a model may mention that the open workbook is empty ("Sheet1 is currently empty"); no
  workbook is read. The proxy runs no script. When a model sends a script that it wrote, to change cells, the
  proxy answers that no workbook is open, and the reply then said so and gave the values in the chat (4 turns
  of 4 that asked for numbers in cells, on `auto(excel)` and a made-up ID, on both kinds of account).
- **Without tools, some models don't write an email, and a request for a table is first answered with a script
  for the workbook**, because the turn is sent without the Chat mode. The probe sent these requests as the
  text alone, with web search off. The proxy sends such a request behind the conversation's ID and in `<user>`
  tags, with web search on, and none was sent in that form. Asked for an email, `gpt-6.2-sol(excel)`,
  `gpt-5.6(excel)` and `gpt-5.5(excel)` answered "Please open Copilot in Outlook to draft an email to your
  landlord" or the like (4 turns of 4, on both kinds of account), and `auto(excel)`,
  `claude-sonnet-5.5(excel)` and `claude-opus-5.5(excel)` wrote the email (5 of 5). Asked for a table, each of
  six models (two on a premium account, four on a non-premium one) first sent a script to write it into the
  workbook. Each reply then had the table, three of them after a sentence such as "I couldn't write the table
  into the workbook because Excel reported that no workbook is open". A poem, the integers from 1 to 300, a
  Python function and a question were answered as asked by `auto(excel)` and `gpt-5.6(excel)` (a premium
  account, one turn each). So for a client that sends no tools choose `auto(excel)`,
  `claude-sonnet-5.5(excel)` or `claude-opus-5.5(excel)`.
- **The agent's own script tool wasn't used as the proxy sends the turns.** In the pane's Chat mode the agent
  ran code on the server's side in 27 turns, 24 of them, on a non-premium account, for a sum of primes that
  was asked "without running any code or using any tools". Without that mode no turn of 436, on both kinds of
  account, had such a step, and the models wrote that sum out or answered with the number alone. Such a script
  doesn't run on your computer.
- **The agent may search the web**, in either mode, and a reply then carries the marks that Word's agent
  writes for its sources (`【1-37391f20】`), as one on `auto(excel)` and one on `gpt-5.6(excel)` did on a
  premium account.
- **`reasoning_effort`** goes to the agent as the turn's level, as on Word's backend. No entry of Excel's
  picker has a level of its own, so without one a turn carries none. `gpt-6.2-sol(excel)`,
  `gpt-6.1-sol(excel)` and `gpt-5.5(excel)` failed a turn at `none`, in the pane's Chat mode and without it,
  and answered at `low`, so the proxy sends their `none` as `low`. `gpt-5.6(excel)`, `auto(excel)` and the
  Sonnet 5.5 and Opus 5.5 models answered at `none` too (a non-premium account, one turn a level and mode).
- **Streaming.** The GPT models stream their reply, after a sentence of reasoning in some turns
  (`reasoning_content`). The Sonnet 5.5, Opus 5.5 and Opus 5 models and `auto(excel)` send the whole reply at
  once when it is complete, on both kinds of account. `auto(excel)` streamed in the three turns that asked it
  to change cells and whose pieces were counted, and in one of 1.7M characters on a non-premium account, a
  length at which the Sonnet 5.5 entry fails: another model may answer such turns. A long reply came whole:
  `auto(excel)` and `gpt-5.6(excel)` each wrote the integers to 6,000 (28,892 characters, about 90 s, a
  premium account).
- **The agent keeps the conversation**: a second turn knew a codeword of the first on `auto(excel)` and on
  `gpt-5.6(excel)` (a premium account, in the pane's Chat mode). How long it keeps one without a turn hasn't
  been measured ([hypotheses §82 H82g](docs/hypotheses.md)): the longest pause in one on 2026-12-27 and 28 was
  27 seconds. The proxy goes on with an idle one for 24 hours, as on Word's backend, where the agent kept one
  for at least 44 hours. As Word's agent does, it puts a summary in place of the first turns of a long one. On
  a non-premium account `auto(excel)` and `claude-sonnet-5.5(excel)` no longer had the text of three logs of
  500,000 characters each once the conversation had passed a length between 1.5M and 1.6M characters. A
  summary can keep single lines of what it replaces: on 2026-12-28 the models still gave a marked line of each
  of the three logs, and on the day before none. `gpt-5.6(excel)` gave a marked line of each of nine logs at
  3.4M, which doesn't show whether it had their text. Codex gets the window of the model's family from the
  proxy, 375,000 tokens for `auto(excel)` and the Claude models and 650,000 for the GPT ones. With it Codex
  compacts before the length at which `auto(excel)` and `claude-sonnet-5.5(excel)` had the summary. Whether it
  compacts before the summary on the other models isn't known.
- **Every conversation is a chat in your Copilot history** until the proxy deletes it, 5 seconds after its
  last turn, as on Word's backend. `M365_SAVE_HISTORY=1` keeps the chats.
- **What is left of Excel's allowances** is in each `/v1/chat/completions` response of a model that has one:
  `usage.x_m365_excel_opus55_daily_remaining` and so on ([the names](#usage--context-window--in-responses)).
  The counts are in none of the maps that Chathub sends, and the proxy sends no turn to read them. They come
  from Excel's model contract, which the proxy asks as it asks Word's contract, and from the proxy's own turns
  since. `node scripts/metering.mjs --contracts-only` prints what the contract says of each of Excel's
  allowances, without a turn. The proxy's session sends the flights of Excel's own session that name a
  model's allowance, so its turns count as the pane's turns do: over the day of the tests each of the five
  counts rose by the number of answered turns on its models.
- **A used-up allowance is a 429**, and a credit-billed entry that the account can't pay for a 403, as on
  Word's backend. The proxy answers the 429 once the contract's count, less its own turns since, is at 0,
  unless the account can pay with Copilot credits. Once the day's 40 turns were used up (2026-12-20, a premium
  account, in the pane's Chat mode) on `ClaudeSlot4`, an ID of the agent that counts on the allowance of
  `claude-opus-5(excel)`, the agent first said on the next turn on it that `auto` answers in place of that ID,
  and then replied ([hypotheses §82 F250](docs/hypotheses.md)). The proxy stops a turn that gets this answer,
  and sends the same 429.
- **A turn longer than the model reads fails** with the agent's "Something went wrong.": on a non-premium
  account, without the Chat mode, the Sonnet 5.5, Opus 5.5 and Opus 5 models failed 1.7M characters and the
  GPT models 2.3M. The proxy answers such a failure of a turn of a million characters or more with a 400
  `context_length_exceeded`, as on Word's backend.
- Images and files aren't passed on.

In shells, quote the IDs: `pi --model "m365/claude-opus-5.5(excel)"`.
Protocol details: [API doc §15](docs/m365-copilot-api.md); measurements: [hypotheses §82](docs/hypotheses.md).

### PowerPoint's Copilot agent as a backend (`ppt`)

PowerPoint for the web has a Copilot pane with a model picker as well. Its agent runs on AugLoop too, in its
own workflow, and the proxy sends turns to it as a sixth backend, `ppt`, which is on by default
(`M365_BACKENDS=chat,cowork,code,word,excel` leaves it out). No presentation of yours is needed, and none is
read or changed: the agent reads the open presentation on every turn, and the proxy gives each session its own
blank one, 11 parts of 7,560 bytes in all, which it sends as read-only. PowerPoint's pane was observed on
2026-12-27, and the figures below were measured on 2026-12-28 and 29, on a premium and on a non-premium
account. The backend shares most of its code with the two before it:
[Word's section](#words-copilot-agent-as-a-backend-word) has the sign-in, the history and the errors that the
three backends share. Here a reply without text is a 502 with the code `ppt_no_reply`, and only this backend
has the 403 `model_not_served` and the 502 `conversation_lost` (both below). This section has what differs for
PowerPoint's agent, and what was measured there. The backend gives:

- **Sonnet 5.6**, which neither Word's picker nor Excel's picker has: `claude-sonnet-5.6(ppt)`, on a
  premium account, with no count of turns in the model contract.
- **Two counts that the proxy's turns didn't raise**, on a premium account. PowerPoint's model contract names
  80 turns a day for Sonnet 5.5 and 40 for Opus 5.5, and no count for the other entries. 15 answered turns on
  each of the two left both counts at 0 used, over 45 minutes. Whether the contract counts such turns later,
  and whether it counts your own turns in PowerPoint's pane, isn't known.
- **GPT-6.2 Sol alone on a non-premium account**: each turn of such an account that the agent answered was
  served as `Gpt62Sol`, whichever ID the turn named, a made-up one too. The proxy answers `auto(ppt)` and
  `gpt-6.2-sol(ppt)` there, and refuses the Claude entries with a 403 (`code: model_not_served`) 1 to 2
  seconds into the turn, because the server serves them under that other ID; each such request still counts as
  a turn on the turn budget. The `chat` backend refuses such an account GPT-6.2 Sol by licence.
- **A long turn**: `gpt-6.2-sol(ppt)` answered a message of 2.2M characters (854k tokens), and
  `auto(ppt)` and the three Claude entries one of 1.7M (660k).
- **Reasoning levels on every entry**, up to `max`, and the server names the level in each turn.
- **No Copilot credits**, but for the two models marked `_credit`, which the model contract had as
  `disabled_by_billing` for a premium account.

The proxy counts the agent's turns towards the account's turn budget as it counts the turns of the other two
apps' agents, and would answer a throttled turn in the same way (a 429, `code: m365_throttled`). A throttle on
PowerPoint's turns has not been seen: the bench and the probe ran with `M365_AVOID_THROTTLING=1`. The daily
number of `chat` turns that a non-premium account has is another limit: 16 of the agent's turns left that
number as it was. With the day's `chat` turns used up, when the `chat` backend answers with a 429
(`code: daily_turn_quota_exhausted`), the agent answered 3 turns of 3.

| ID in `/v1/models` | entry of PowerPoint's picker | `context_window` | what a premium account's model contract names for it |
|---|---|---|---|
| `auto(ppt)` | Auto | 650,000 | no entry: the contract isn't asked about `Auto` |
| `claude-sonnet-5.5(ppt)` | Sonnet 5.5 | 650,000 | 80 turns a day |
| `claude-sonnet-5.6(ppt)` | Sonnet 5.6 | 650,000 | nothing |
| `claude-opus-5.5(ppt)` | Opus 5.5 | 650,000 | 40 turns a day |
| `gpt-6.2-sol(ppt)` | GPT-6.2 Sol | 850,000 | nothing |
| `gpt-6.2-astra(ppt)_credit`, `gpt-6.3-astra(ppt)_credit` | none: two entries of the configuration that the pane received, not offered by the picker | 1,000,000 (not measured) | Copilot credits: `disabled_by_billing` |

As with the other backends, only the parentheses route, and a `(ppt)` ID doesn't name its window.
The name in the parentheses is `ppt`: `(powerpoint)` names no backend, and an ID with it, such as
`claude-opus-5.5(powerpoint)`, goes to the `chat` backend as it is, also when `M365_DEFAULT_BACKEND` is set.
`context_window` is the size, in tokens, of the longest turn that the entry was seen to answer as the proxy
sends it, rounded down. Codex gets the window of the model's family from the proxy, 375,000 tokens for
`auto(ppt)` and the Claude models and 650,000 for the GPT ones. Set the same windows for another client.
The picker is the one that a premium account had on 2026-12-27. Any other ID before `(ppt)` is sent to the
agent as it is. On a premium account the agent answered a made-up ID at the level `medium`, and 24 other
IDs in the same way, so a name of the `chat` backend that the table lacks can be expected to get an
answer; no such name was tried. `Opus5`, `Opus48`, `Opus47` and `Sonnet5` were served as the Opus 5.5 entry
is, `Gpt61Sol`, `Gpt6Sol`, `Gpt56`, `Gpt55` and `Gpt5` as the GPT-6.2 Sol entry is, and a turn on each of
`Gpt62Astra`, `Fable52` and `Fable5` ended in an error. With `Opus55(ppt)` and `Opus56(ppt)` the proxy sends
two IDs that the picker doesn't offer and that the server knows: turns on them ran at the level sent. The
model contract named 40 turns a day for each, as it did for every other ID with "Opus" in its name that it was
asked about. What answers `Opus56` isn't established ([hypotheses §85 F263](docs/hypotheses.md)).

- **The server names the ID that it serves a turn with.** Each turn's outputs name that ID and the level that
  the turn ran at, and the proxy gives both as `usage.x_m365_content_origin` (`PowerPoint/Sonnet55@medium`).
  On a premium account `auto(ppt)` was served as `Sonnet55` without a level and at `medium` and `high`, and as
  `Opus55Med` at `low`, `xhigh` and `max`. On a non-premium account it was served as `Gpt62Sol`.
- **Tool calling works as on Word's backend**: the same fenced format and the same framing, `relay_answer`
  (`relay` for a client without a shell tool), which `M365_FRAMING_VARIANT` replaces, so leave that variable
  out of a proxy that serves `(ppt)` models. **The proxy sends every PowerPoint entry without the pane's
  Chat mode** ("Chat only"). In that mode GPT-6.2 Sol answered a client's requests with sentences such as "I
  can help with PowerPoint here, but I can’t inspect, fix, or verify your local Python project from this
  chat", and solved 14 of 18 bench tasks and pi runs on a non-premium account, against 36 of 37 without it.
  Without the mode that model can take a message that carries only a tool's output for one without a
  request, and answer it with a remark such as "No PowerPoint edit was specified, so I left the presentation
  unchanged. Please specify which slide to edit and what to change.": a remark came for 20 of 44 such
  messages of the bench and for 8 of 15 of real pi. So on this backend the proxy ends such a message with a
  question ("That's the result. What's the next step, or is the task complete?"), and in a request with tools
  it asks once more when the reply is the remark nevertheless (`M365_NO_CONFAB_RETRY=1` turns that off, with
  the proxy's other forcing retries). With the question the remark came for none of 49 such messages of the
  bench and for 2 of 35 of real pi; 22 of the 49 and 24 of the 35 are of the runs with the retries on, which
  sent 3 forcing retries (below the table). A conversation's first message that has the task alone gets no
  question: the remark came for 10 of 237 of these, over all runs on that model without the mode, with and
  without the question after an output and with the retries on and off. The table has what the entries solved
  as the proxy sends them (2026-12-29, `M365_NO_CONFAB_RETRY=1`, [hypotheses §85 F266](docs/hypotheses.md)):

  | model | bench tasks solved, premium account | the same, non-premium account | `fix-bug` in real pi, premium account | the same, non-premium account |
  |---|---|---|---|---|
  | `auto(ppt)` | 5 of 5 | 9 of 10 | 1 of 1 | 2 of 3 |
  | `claude-sonnet-5.5(ppt)` | 5 of 5 | not served | 1 of 1 | not served |
  | `claude-sonnet-5.6(ppt)` | 5 of 5 | not served | 1 of 1 | not served |
  | `claude-opus-5.5(ppt)` | 5 of 5 | not served | 1 of 1 | not served |
  | `gpt-6.2-sol(ppt)` | 5 of 5 | 10 of 10 | 1 of 1 | 2 of 3 |

  The three runs that weren't solved, all on a non-premium account, each ended with that remark: one bench
  task (`count-lines`) and one pi run on the conversation's first message, and one pi run after its first tool
  output. With the retries on, as a proxy runs by default, `auto(ppt)` and `gpt-6.2-sol(ppt)` solved 20 of 20
  tasks and 12 pi runs of 12 on a non-premium account, with 3 forcing retries, each for a remark and each
  answered, and on a premium account `claude-sonnet-5.6(ppt)` and `auto(ppt)` solved 5 of 5 tasks and 2 pi
  runs of 2 each without one. Claude Code solved a one-line fix on `claude-sonnet-5.6(ppt)` and on
  `auto(ppt)`, and Codex on `auto(ppt)` and on `gpt-6.2-sol(ppt)`, in 3 turns each (a premium account).
- **The agent reads the blank presentation on every turn**, and a model may mention it ("I didn't add it to a
  slide, since you only asked for the poem"). The proxy sends the presentation as read-only, and the agent
  only tells the model so. Asked for a table, `claude-sonnet-5.6(ppt)` wrote it in the reply after an
  explanation ("This presentation is open as read-only, so I haven't added the table to your slide. Here it
  is:"), and so did `gpt-6.2-sol(ppt)` ("I can’t insert the table into the read-only presentation, but here
  it is:"). `auto(ppt)`, served as `Sonnet55`, first changed the agent's copy of the presentation and then
  wrote the table, in 49 s (`claude-sonnet-5.6(ppt)` took 14 s). The proxy applies no change that the agent
  sends, and the agent kept none: sent as editable, the presentation got a second slide in one turn ("Added
  “Hello” as slide 2"), and in the next turn the agent counted one slide.
- **The agent may ask you a question in place of a reply.** "Create a three-slide presentation about solar
  power." was answered with "Choose a design style for your deck" and three options, as data for PowerPoint's
  pane to show. The proxy gives the question and its options as the reply's text. What the agent does with an
  answer in the next message wasn't tried.
- **The agent may search the web**: the proxy leaves the agent's web search on, as on the `word` and `excel`
  backends.
- **`reasoning_effort`** goes to the agent as the turn's level, and the server names the level that the turn
  ran at. Each turn sent at a level from `low` to `max` ran at it: `low`, `xhigh` and `max` on the picker's
  five entries, `medium` and `high` on `auto(ppt)`, `claude-sonnet-5.6(ppt)` and `gpt-6.2-sol(ppt)`. A turn
  sent at `none` runs at the entry's own level (`high` for Sonnet 5.5 and GPT-6.2 Sol, `medium` for Opus 5.5,
  `low` for Sonnet 5.6), so the proxy sends `none` as `low` on these four entries. At `max` a request for the
  number and the sum of the primes between 2000 and 2400 took 133 s on `claude-opus-5.5(ppt)`, 170 s on
  `claude-sonnet-5.5(ppt)` and 57 s on `claude-sonnet-5.6(ppt)`, and each reply had both right; the 8-house
  logic puzzle at `max`, streamed through the proxy, was answered on `claude-opus-5.5(ppt)` in 1 run of 1,
  after 316 s, with the proxy's limit of 3 hours without any output. No time limit of the proxy depends on the
  level: a turn on this backend, like a turn on the `word` or `excel` backend, is given up after 3 hours
  without any output, the proxy keeps the session's connection open while a turn runs, and a streamed chat
  completion gets an empty chunk every 15 s meanwhile. Give a client that has its own timeout a long one
  (Codex: `stream_idle_timeout_ms`).
- **Streaming.** A reply comes at the end of its turn, not while it is being written. `gpt-6.2-sol(ppt)` sends
  it in many pieces, but the last piece came 0.03 s after the first in the median turn and 0.74 s after it at
  most: a reply of 28,892 characters took 80.9 s, and its 62 pieces came in the last 0.1 s. On a premium
  account the reply on a Claude entry or on `auto(ppt)` came whole in 93% of the turns, and in up to 219
  pieces in the others. The agent's one-line summaries of the model's reasoning come as `reasoning_content`;
  the phrases that the pane shows while it waits ("Mapping it out") come from the server, not from the model,
  and are left out.
- **The agent keeps a conversation in the session that it began in**, and nowhere else: a turn on another
  session, under the same conversation ID, had nothing of it. So the proxy keeps the connection of a
  conversation's session open for 60 minutes after its last turn (10 minutes on the `word` and `excel`
  backends). Two conversations were answered with what their first turns had said, one 30 and one 60 minutes
  later; the service ended the session of a third one 78 minutes after its only turn. That session was
  one of 13 that the service ended between 00:11 and 01:53 UTC on 2026-12-29 while a proxy or the probe
  was keeping them without a turn, on both kinds of account, and the 12 others had been without a turn for
  1 to 7 minutes. A conversation is lost when the 60 minutes are over, when its session is about a day
  old, when the service has ended the session, and when the proxy can't connect to the session again after
  its socket has closed (three tries, 1 s and then 2 s apart, while no turn goes on). In place of the next
  turn the proxy then sends the conversation's whole history in a new conversation. When the agent hasn't
  begun a turn 60 s after it was sent (1.7% of the signals that carried a turn), the proxy sends a
  conversation's first turn again on a new session, once; the conversation of a later turn is then lost
  too, and its whole history goes in a new conversation. When a conversation is lost twice in one request,
  the request gets a 502 (`code: conversation_lost`), or, when part of the reply has already been
  streamed, that reply without an error; the same request sent again is answered in a new conversation.
- **Every conversation is a chat in your Copilot history** until the proxy deletes it, 5 seconds after its
  last turn, as on Word's backend. `M365_SAVE_HISTORY=1` keeps the chats. A chat of the proxy is stored under
  its own reference (`PPTAgentV2-<64 hex digits>`), so PowerPoint's pane lists it for none of your
  presentations.
- **What the model contract says of the two allowances** is in the `/v1/chat/completions` responses of a model
  that has one (in a streamed response with `stream_options.include_usage`), once the contract has answered,
  as `usage.x_m365_powerpoint_sonnet55_daily_remaining` and `usage.x_m365_powerpoint_opus55_daily_remaining`,
  and `node scripts/metering.mjs --contracts-only` prints it without a turn.
- **A used-up allowance is a 429**, and a credit-billed entry that the account can't pay for a 403
  (`code: credits_unavailable`), as on Word's backend: when the server refuses the turn for that reason, or
  when the contract marks the entry as used up (`disabled_by_usage`) or as one that the account can't pay for
  (`disabled_by_billing`). The 429 has not been seen on PowerPoint's agent, whose counts didn't move. The 403
  was seen on a premium account whose contract had the entry as `disabled_by_billing`: a request on
  `gpt-6.2-astra(ppt)_credit` got it after 7.5 s. The request's first turn, sent before the contract had
  answered, ended `error_internal_error` 2.1 s after its signal, and the proxy didn't send the second try,
  because of the contract's entry (2026-12-29). What the two entries billed by credits answer on an account
  that can pay with them isn't known ([hypotheses §85 H85d](docs/hypotheses.md)).
- **A turn longer than the model reads fails**: the Claude entries and `auto(ppt)` ended a turn of 1.8M
  characters with the agent's `error_llm_prompt_too_long`, `gpt-6.2-sol(ppt)` one of 2.4M with
  `error_container_session_execution_error`, and AugLoop refused the message of a turn of 3.0M (`413 payload
  too large`). The proxy answers each with a 400 `context_length_exceeded`.
- Images and files aren't passed on.

In shells, quote the IDs: `pi --model "m365/claude-sonnet-5.6(ppt)"`.
Protocol details: [API doc §15](docs/m365-copilot-api.md); measurements: [hypotheses §85](docs/hypotheses.md).

## Image generation

M365 Copilot generates images through a built-in server-side tool, and the core
package exposes it as one call. The picture comes back on a `GraphicArt` frame as
a URL (never as chat text), and the bytes sit behind a separate auth boundary —
`generateImage()` handles both, returning the image with bytes attached:

```ts
import { generateImage } from "@m365-copilot/core";

const [img] = await generateImage("A minimalist flat-design logo of a lighthouse, teal and white.");
// img.data      -> Buffer (real PNG, verified end-to-end)
// img.base64    -> same bytes, ready for an OpenAI-style b64_json response
// img.contentType, img.size, img.orientation
```

Everything the M365 web client can do is reachable — the proxy sends the same image
optionsSets it does. Steer type and aspect with options (they nudge the prompt the
way the GUI's meta-prompting does; the model still makes the final call):

```ts
await generateImage("a lighthouse on a cliff", { orientation: "portrait" });   // landscape | portrait | square
await generateImage("a lighthouse", { style: "icon" });                        // natural | icon | story | designer
```

**You don't have to call `generateImage` at all.** Just like the web client, a plain
chat turn draws when asked — send `"draw me an image of a green teapot"` to
`/v1/chat/completions` (or `ModelSession.run`) with no tools and the image comes back
embedded in the reply as a markdown data-URI. (Image gen is enabled on the agent-less
path only, so it never competes with tool calling; set `M365_NO_IMAGE_GEN=1` to force
pure text.)

A request that carries tools gets a file instead: an agent harness keeps every reply in
its history and shows its text as is, and a 1024² PNG is ~1.8 MB of base64. The proxy
writes the image to `M365_IMAGE_DIR` and the reply links its absolute path,
`![generated image](/…/m365-image-<time>-<id>.png)`, which an agent on the same machine can
open. Inline images never count toward the `finish_reason: "length"` ceiling.

Runs its own agent-less session. Uses the same login as chat; the artifact fetch uses
a `designerappservice` token acquired silently from the existing cache. Protocol
write-up: [docs/hypotheses.md §14](docs/hypotheses.md).

> **Separate, scarcer budget.** Image generation draws on its own daily quota, distinct
> from the ~600-message conversation limit and not metered by the chat throttle — treat
> image calls as the expensive ones. When it's exhausted, `generateImage()` throws
> `ImageGenerationError` with `reason: "quota_exceeded"` (map it to HTTP 429); a plain
> chat turn instead returns M365's "can't generate any more images today" message as text.

The proxy serves it as OpenAI's `POST /v1/images/generations`:

```sh
curl -s localhost:4141/v1/images/generations -H content-type:application/json \
  -d '{"prompt":"a green ceramic teapot","size":"1792x1024"}' \
  | jq -r '.data[0].b64_json' | base64 -d > teapot.png
```

It returns one image as `b64_json` (the artifact URL needs the designerappservice
token, so `response_format: "url"` is refused, as is `n` above 1). `size` only picks
the orientation; M365 chooses the resolution. Two extensions map onto
`generateImage()`'s options: `orientation` (wins over `size`) and `style`. Failures
come back as 429 (daily image quota), 503 (capacity), 400 (content filter) or 502
(the model answered in words instead of drawing). `model` is accepted and ignored.
A call takes about a minute.

**Reference images.** `image` attaches one picture, or a list, for the drawing to
start from: a photo to rework, or a composition sketch with labelled boxes. Each one
is a `data:image/...;base64,` URL or bare base64 (PNG, JPEG, GIF or WebP). The proxy
uploads them through `UploadFile` the way the web client attaches a pasted image, and
the response is the same `data[0].b64_json`. If an upload fails, the call returns 502
and nothing is drawn. The quota and the other errors are the same as without `image`.

```sh
jq -n --arg img "$(base64 -w0 sketch.png)" \
  '{prompt: "Paint the scene laid out in this sketch. The labels say what goes in each box; leave the labels and boxes out.", image: $img, orientation: "landscape"}' \
  | curl -s localhost:4141/v1/images/generations -H content-type:application/json -d @- \
  | jq -r '.data[0].b64_json' | base64 -d > scene.png
```

## Authentication

The default auth flow uses Azure MSAL with PKCE:

1. **Silent refresh** — cached tokens from `~/.config/opencode-m365/msal-cache.json`. The
   normal path; costs nothing and opens nothing.
2. **Automated login** — headless Playwright browser driving the AAD form with stored
   credentials + a TOTP code generated from `mfaSecret`.
3. **Interactive approval** — visible browser, human completes SSO/MFA (§13). Only when
   `M365_ENABLE_INTERACTIVE_APPROVAL=1`, and only after step 2 is unavailable or has
   actually failed. This is the path for tenants where no TOTP seed exists.

On WSL, `M365_EDGE_LOGIN=1` adds a step between 1 and 2: sign in through the Windows Edge
profile ([On WSL: sign in through Windows Edge](#on-wsl-sign-in-through-windows-edge)).
Without the flag nothing changes.

All three redeem the code against `https://login.microsoftonline.com/common/oauth2/nativeclient`
with PKCE. That redirect isn't a stylistic choice: the client is Microsoft's own Copilot app
(the Sydney scopes are granted to no other), so nobody can register a loopback URI — a
generated `http://localhost:<port>` callback is rejected with `AADSTS50011`, and the device-code
grant demands a `client_secret` only Microsoft holds (`AADSTS7000218`). Both measured live in
[§13](docs/hypotheses.md); don't spend probes re-deriving them.

Tokens are acquired for these scopes, the last two only where `M365_BACKENDS` has their backends, and the
last one only once a request goes to an Office app's agent:
- `substrate.office.com/sydney/*` — For M365 Copilot chat
- `api.powerplatform.com/.default` — For Copilot Studio agent management
- `api.bap.microsoft.com/.default` — For environment discovery
- `graph.microsoft.com/.default` — For the documents of a message, when it has some
- `designerappservice.officeapps.live.com/.default` — For an image that M365 generated
- `6ab48b67-cd74-4ad4-81af-5932984589be/access_as_user` — For the agent runtime (Cowork, Code)
- `augloop.office.com/v2/.default` — For the Copilot agents of Word, Excel and PowerPoint

On Windows, `M365_AUTH_MODE=wam` opts into the native Windows authentication broker
instead of browser PKCE. It uses the same client ID and scopes, with no browser or
stored-password fallback. Set `M365_ENABLE_INTERACTIVE_APPROVAL=1` for the first
Windows account-picker sign-in; subsequent acquisitions use the broker silently.
With multiple accounts, `M365_LOGIN_HINT` selects one, or an interactive sign-in
records the selection. Only the selected account ID is saved to
`~/.config/opencode-m365/wam-account.json`; refresh tokens remain managed by WAM,
not the proxy's JSON token cache. This is a supported authentication mechanism,
not an exemption from your organization's Conditional Access policy.

## Environment variables

The on/off variables are read the same way everywhere: **on** for `1`, `true`,
`on` and `yes`, **off** for `0`, `false`, `off` and `no`, in any letter case. So
a `.env` file, a compose file or a `docker run -e` list that spells "off" as `0`
or `false` turns the option off
([#197](https://github.com/cramt/m365-copilot-proxy/issues/197)). Unset or empty
keeps the option's own default (off, unless the row says otherwise). Any other
value keeps that default too, and the proxy then writes one warning naming the
variable to its stderr, and to the debug log when the log is on.

The on/off variables are the ones described below as "Set to `1` …", and
`M365_NO_CONFAB_RETRY`, `M365_NO_FENCE_RETRY`, `M365_REPORT_USAGE`,
`M365_FORCE_AGENT` and `M365_WORK_IQ`, and three that other sections describe:
`M365_SAVE_HISTORY`, `M365_NO_CODE_INTERPRETER` and `M365_NO_IMAGE_GEN`.

| Variable | Description |
|---|---|
| `M365_DEBUG` | Set to `1` to enable debug logging to `~/.config/opencode-m365/debug.log` (truncated payloads) |
| `M365_LOG_FILE` | Debug log name, relative to `~/.config/opencode-m365/` (default `debug.log`; an absolute path is used as is). `M365_LOG_FILE=my/log.log` logs to `~/.config/opencode-m365/my/log.log`. |
| `M365_LOG_MAX_BYTES` | The most debug-log history kept on disk: bytes, or a `KB`/`MB` suffix (`M365_LOG_MAX_BYTES=60MB`; default `50MB`, an unreadable value falls back to it). Once the file passes 1.6× the window, the oldest bytes are cut from its head, on a line boundary, and written back through a temporary file and an atomic rename. The file is never emptied or renamed away, because the turn budget replays that history. Windows refuses the rename while another process has the log open (a terminal tailing it); the cut is then written in place, and after a cut that fails the next waits for another tenth of the window. |
| `M365_TRACE` | Set to `1` for full, untruncated debug logging (every WS frame/prompt/response) — implies `M365_DEBUG`. For reverse engineering. |
| `M365_LOG_STDOUT` | Set to `1` to mirror debug lines to the proxy's stdout as well as the log file, so you can watch a run without tailing it in a second terminal. Needs `M365_DEBUG` or `M365_TRACE` — on its own it logs nothing. |
| `M365_DUMP_FRAMES` | Set to `1` to write every WebSocket frame (both directions) to `~/.config/opencode-m365/frames/<requestId>.ndjson` (the frames of the `word`, `excel` and `ppt` backends go to `augloop-<sessionId>.ndjson` there, a file for each session, without tokens). For offline diffing of new M365 fields. |
| `M365_FRAME_DIR` | Frame dump directory, relative to `~/.config/opencode-m365/` (default `frames`; an absolute path is used as is). `M365_FRAME_DIR=my/frames` dumps to `~/.config/opencode-m365/my/frames/`. |
| `M365_IMAGE_DIR` | Where images M365 draws on a tool turn are saved (default `m365-copilot-proxy-images` in the OS temp dir). Point it somewhere the client can read: under systemd's `PrivateTmp` the default is the service's own. The NixOS module sets it (`imageDir`). |
| `M365_ALLOW_MULTI_TOOL` | Set to `1` to allow the model to emit multiple tool calls per turn (default: only the first is kept) |
| `M365_NO_NARRATION` | Set to `1` to return a tool call with no text. By default the reply carries, as its `content` beside the call, what the model wrote before the tool block, or else the comment lines that open the block (`# Map each form to its pages`), which Codex shows as its commentary. M365's citation links (`[1](https://…)`) are dropped from prose but kept in code. If the last paragraph tells the user to run the call, the proxy drops that paragraph and keeps the preceding answer and examples. After the proxy asked again for a damaged or unreadable call, the text is the first reply's, not the model's answer to the re-ask ([hypotheses §64 F181](docs/hypotheses.md)). Text after the block is always dropped: it's written before the call has run. |
| `M365_NARRATE` | `sentence` or `comment`: ask the model to say what it's about to do beside each shell block, as one short sentence before it (in the first person, "I'll …") or a one-line `#` comment opening it, so Codex shows commentary between steps the way it does on OpenAI's models. Whatever it writes, text telling you to run, paste or open a terminal yourself is dropped: the harness runs the block ([hypotheses §64 F183](docs/hypotheses.md)). Unset (the default), the relay framings ask for the block alone, and GPT-6.2 Sol, for one, then rarely writes either (on 7 of 91 calls). With either value it did on 4 of 4 probe turns, with no tool call lost ([hypotheses §60 F166](docs/hypotheses.md)). Applies to the `relay`, `relay_batch` and `relay_answer` framings. |
| `M365_LONG_ANSWER_GUARD` | Set to `1` to return a long written answer that ends in a single example command as text instead of running the command. Off by default: a single tool call is never reclassified as prose. When on, it applies only if the call is the last thing in the reply and the preamble is at least 1,500 characters of an intentionally limited plain-text subset with a heading or meaningful table header and separator; markup and code conservatively keep the action. Not benched; it can still turn a real action into text, so enable it only if you see an answer's trailing example being run ([hypotheses §53 F154](docs/hypotheses.md)). |
| `M365_NO_EARLY_STOP` | Set to `1` to let a tool turn run to its end after the model starts writing its own `<tool_response>`. By default the proxy stops the turn once that invented tail passes `M365_EARLY_STOP_AFTER` chars (the invented part is cut either way), which saves minutes when the model invents the rest of the session (#65) |
| `M365_EARLY_STOP_AFTER` | How many chars of a model-written `<tool_response>` tail a tool turn may run before the proxy stops it (default `2000`; `0` stops at the tag). M365 keeps a short tail in the conversation and the model seems to follow it: stopping at the tag cost Sonnet 4.6 10% more turns in real pi, the default none measurable ([hypotheses §35](docs/hypotheses.md)) |
| `M365_STREAM_ERROR_MODE` | How a streaming request that fails after its HTTP 200 is reported: `chunk` (an OpenAI-style `error` chunk) or `text` (the reason as the assistant's message, with `finish_reason: "stop"`). Unset, Claude Code and Codex user-agents get `text` and every other client gets `chunk`. Through copilot-api, an error chunk made Claude Code retry the turn ten times, each retry opening fresh M365 conversations ([docs/claude-code-codex.md](docs/claude-code-codex.md)). |
| `HOST` / `NITRO_HOST` | Address the standalone `m365-proxy` binds. Default `127.0.0.1`; `0.0.0.0` listens on every interface. Anyone who reaches the port spends your M365 account, so pair that with `M365_PROXY_KEY`. |
| `M365_PROXY_KEY` / `M365_PROXY_KEY_FILE` | When set, every request except `GET /health` must send the key as `Authorization: Bearer <key>` or `x-api-key: <key>` (401 otherwise). pi and openclaw send their configured `apiKey` that way. The NixOS module's `apiKeyFile` sets the file variant. |
| `M365_CORS_ORIGIN` | Comma-separated browser origins allowed to call the proxy, or `*` for any. Unset, no CORS headers are sent and any request with an `Origin` header gets a 403, which stops web pages (including DNS-rebinding ones) from driving your account. CLI clients send no `Origin` and are unaffected. |
| `M365_MAX_REQUEST_BYTES` / `M365_REQUEST_BODY_TIMEOUT_MS` | Limits on a `POST` body (`/v1/chat/completions`, `/v1/responses`, `/v1/messages`): the most bytes the proxy reads (default `33554432`, 32 MiB) and the most time it waits for all of it (default `30000` ms). A longer or slower body gets a 413 or 408; invalid UTF-8 or JSON gets a 400. |
| `M365_CODEX_INSTRUCTIONS_FILE` / `M365_CODEX_CONTEXT_WINDOW` / `M365_CODEX_TOOL_MODE` / `M365_CODEX_SHELL_TYPE` / `M365_CODEX_APPLY_PATCH` | The Codex model catalog `/v1/models` serves to Codex (a `codex…` user-agent or `?client_version=`): a file whose text replaces the short brief every model gets as its instructions; one context window for every model (default 450,000 for Claude and 225,000 for the rest, capped by a Chat backend ID's measured window; a Cowork/Code ID's measured window; and for an ID of the `word`, `excel` or `ppt` backend the window of the model's family, at most the one measured for the model ([Word](#words-copilot-agent-as-a-backend-word), [Excel](#excels-copilot-agent-as-a-backend-excel), [PowerPoint](#powerpoints-copilot-agent-as-a-backend-ppt))); and the entries' `tool_mode` (default `direct`), `shell_type` (default `shell_command`) and `apply_patch_tool_type` (default `freeform`). See [docs/claude-code-codex.md](docs/claude-code-codex.md). |
| `M365_HARNESS_PROMPT` | For Claude Code and Codex user-agents only: `off` (default) sends their prompts as they are; `clean` drops what M365's models read as an injection — Anthropic's billing header, the "You are Claude Code / a Claude agent, built on Anthropic's Claude Agent SDK / a coding agent running in the Codex CLI" lines, and `<system-reminder>` blocks (model ID, token budget, git attribution; the environment and date ones are unwrapped); `lean` also cuts each tool description to ~700 characters. Sonnet 5 in Claude Code went from 0/3 to 3/3 with `lean` ([docs/claude-code-codex.md](docs/claude-code-codex.md), [hypotheses §39](docs/hypotheses.md)). |
| `M365_INJECT_REPLY_TOOL` | Set to `1` to add a synthetic `reply` tool to the tools that the prompt shows (the `reply_tool` framing variant does the same). A model that uses it writes a prose answer in a ```` ```reply ```` block, and the proxy passes the block's text on as the assistant's text, with the text beside the block and the code blocks inside it. The calls are read in the rest of the reply, so an example inside a block that the model closed is not run. Where a tool block could be a call or a part of a block's text (a block that never closed, a bare ```` ``` ```` line after the call, or a sample between bare ```` ``` ```` lines inside a block), the proxy asks the model once, as for a tool block that it can't read (`M365_NO_FENCE_RETRY`), which costs an upstream turn; with that re-ask off it reads the reply as without the option. A reply with more than 64 ```` ```reply ```` opening lines is read as without the option too. The text of a block before a tool call is the text beside that call (`content`), by the rules for that text without the option: the full text before the call, including code examples. Nothing is added to a request without tools, and a request's own tool named `reply`, in any letter case, stays that request's. Adds one tool to the prompt (watch the Disengaged threshold). With the fenced format, `claude-sonnet` wrote 52 of 53 prose answers in the block, `claude-opus-4.8` 23 of 23 and `gpt-5.5-think-deeper` 1 of 12 (Dec 1–2 2026, [hypotheses §69](docs/hypotheses.md)). The 5/5 of [§1.1](docs/hypotheses.md) was measured on June 9 2026 with the JSON format. |
| `M365_NO_CONFAB_RETRY` / `M365_CONFAB_RETRIES` | M365's chat model sometimes produces prose instead of a tool call when it should act — either confabulating an inability ("I can't access the files, please paste them") **or** claiming a completion it never did ("I've replaced the README", with no tool call). By default the proxy detects both and re-prompts forcefully **in the same conversation** (`M365_CONFAB_RETRIES`, default `1`) to force a real action. On the `ppt` backend the same retry asks once more when the reply is the agent's remark that no change to the presentation was asked for ([details](#powerpoints-copilot-agent-as-a-backend-ppt)). Set `M365_NO_CONFAB_RETRY=1` to disable. |
| `M365_NO_FENCE_RETRY` | When a tool turn has a tool block the parser can't read (a fence that never closed, an edit without its markers, a tool block inside another block that never closed, other than a Markdown document), the proxy asks once, in the same conversation, saying what was wrong and that the model may reply without it. That costs an upstream turn, and the forcing retry above is skipped after it. If the answer has no call, the client gets the first reply and none of the answer's chain of thought, as it would have without the re-ask: that answer replies to the proxy's note, which the user never saw ([hypotheses §68](docs/hypotheses.md)). With `M365_INJECT_REPLY_TOOL=1` the proxy asks the same way about a tool block that could be a call or a part of a ```` ```reply ```` block's text ([hypotheses §69](docs/hypotheses.md)). Set `M365_NO_FENCE_RETRY=1` to disable ([hypotheses §51](docs/hypotheses.md)). |
| `M365_NO_BACKOFF` (alias `M365_NO_AUTO_REAUTH`) | Set to `1` to disable degradation backoff. By default, when empty/throttled responses span several **distinct conversations** in a short window (the thread-rate-throttle signature, [F13](docs/hypotheses.md)), the proxy **paces subsequent turns** (a jittered delay before the first turn of each request, also in a conversation that exists already), so that fewer turns are refused until the throttle ends. This replaced the old auto-reauth: a fresh login does **not** clear this throttle (it's `oid`-keyed — [§11 H-R1](docs/hypotheses.md)) and raised our detection profile. A single long pi thread never trips the trigger. |
| `M365_BACKOFF_THRESHOLD` / `M365_BACKOFF_WINDOW_MS` / `M365_BACKOFF_BASE_MS` / `M365_BACKOFF_MAX_MS` | Tune backoff: distinct-conversation empties to trigger (default `3`), the window they must fall in (default `120000`), the initial pacing window (default `90000`), and its escalation cap (default `600000`). |
| `M365_AVOID_THROTTLING` | Set to `1` to keep the account clear of M365's `PerUserThrottled` throttle. A long pi session or a bench sweep trips it by running the account's turn budget dry (~100 turns, refilled at ~1.6 a minute, [hypotheses §24 F58](docs/hypotheses.md)), and it then refuses every turn for about an hour. The turns of Word's Copilot agent (the `word` backend) take from the same budget and are refused with Chat's ([§78 F238](docs/hypotheses.md)). The proxy counts the turns of Excel's agent and of PowerPoint's agent (the `excel` and `ppt` backends) on that budget too; a throttle on those has not been seen ([§82, §85](docs/hypotheses.md)). With this set, the proxy waits before each upstream turn until the budget holds that turn plus a reserve of 20. A streamed request waits on its keepalive chunks, so pi doesn't time out, and the session runs at ~1.6 turns a minute once the budget is low. After a throttled turn the proxy holds new turns for 75 minutes and answers them with a 429 (`m365_throttle_hold`, with `Retry-After`) instead of sending them, because M365 refuses every turn until the throttle ends. The budget is read from the debug logs under `~/.config/opencode-m365`, so with `M365_DEBUG=1` it also counts the bench's and other proxies' turns and survives a restart. Without it, only this process's turns since it started count. The bench uses the same variable ([scripts/bench/README.md](scripts/bench/README.md)). Off by default. [Hypotheses §37](docs/hypotheses.md). |
| `M365_BUDGET_MAX_WAIT_MIN` | The longest `M365_AVOID_THROTTLING` holds a streamed request (default `15`, enough to refill an empty budget). A longer wait, usually a throttle hold, gets the 429 instead. A request that isn't streamed waits at most 2 minutes, since it sends nothing until the answer and clients give up on it after 5. Both limits count the time a request spends behind others waiting their turn. A larger value (e.g. `90`) lets a streamed request sit out a throttle hold instead of failing: pi has no time limit on a stream that keeps sending data. |
| `M365_BUDGET_CAPACITY` / `M365_BUDGET_REFILL` / `M365_BUDGET_RESERVE` / `M365_BUDGET_HOLD_MIN` / `M365_BUDGET_LOGS` | Tune `M365_AVOID_THROTTLING`'s budget model: its size (default `100` turns), refill rate (`1.6` a minute), the reserve kept back (`20`), the hold after a throttled turn (`75` minutes), and more log files or directories to read (`:`-separated). |
| `M365_BROWSER_PROFILE` / `M365_LOGIN_UA` | Override the persistent browser-profile dir and the login User-Agent used for browser authentication (**Playwright only**; the Selenium path never uses a profile). The persistent profile keeps AAD SSO/device cookies so repeat logins are silent and look like a familiar device ([§11 H-R3](docs/hypotheses.md)). A sign-in with a device certificate needs a macOS or Windows `M365_LOGIN_UA` (step 2, *If sign-in asks for a client certificate*). The WebSocket connections for the `(word)`, `(excel)` and `(ppt)` models send the same `User-Agent`; the proxy's HTTPS requests for those models (a chat's deletion, and the upload of the blank presentation for `(ppt)`) send the `User-Agent` that Node sets (`node`). |
| `M365_BROWSER_PROVIDER` | Browser driver for automated and interactive login: `playwright` (default) or `selenium`. Selenium requires a reachable Grid and `selenium-webdriver` installed next to the built `.output` (the proxy keeps it external to avoid shipping selenium-manager binaries for every platform). |
| `M365_SELENIUM_URL` | Selenium WebDriver/Grid endpoint (default `http://localhost:4444`); used only with `M365_BROWSER_PROVIDER=selenium`. |
| `M365_SELENIUM_BROWSER` | Browser name requested from Selenium Grid (default `chrome`). Only `chrome` is supported — the code capture reads Chrome performance logs. |
| `M365_AUTH_MODE` | Set to `wam` for native Windows broker authentication (optional `@azure/msal-node-extensions` dependency required). Unset, browser PKCE remains the default. WAM never falls back to browser auth. |
| `M365_LOGIN_HINT` | In WAM mode, select a broker account by its sign-in name; otherwise the saved selection or a single available account is used. Multiple accounts without a selection require the interactive account picker. |
| `M365_WAM_WINDOW_HANDLE` | Optional positive decimal native parent-window handle for the Windows account picker. Used only when WAM interaction is enabled. |
| `M365_ENABLE_INTERACTIVE_APPROVAL` | Set to `1` to allow a **visible** browser window for sign-in when the automated login can't work or fails — the fallback for tenants with no TOTP option (push-only MFA, FIDO2, Okta/Ping/Duo). With Playwright, a visible local browser opens; with Selenium, complete sign-in/MFA through the Grid's VNC/noVNC session; in WAM mode, the native Windows account picker opens instead. You complete SSO/MFA by hand once; tokens refresh silently afterwards. Off by default so headless hosts fail loudly rather than hang. See [If your tenant has no TOTP option](#if-your-tenant-has-no-totp-option). |
| `M365_EDGE_LOGIN` | Set to `1` on WSL to sign in through the Windows Edge profile instead of stored credentials, after silent refresh fails. The only switch for it; `M365_NO_INTERACTIVE=1` vetoes it. `M365_EDGE_PROFILE`, `M365_EDGE_PATH` and `M365_EDGE_USER_DATA` are in [On WSL: sign in through Windows Edge](#on-wsl-sign-in-through-windows-edge). |
| `M365_NO_INTERACTIVE` | Set to `1` to hard-disable any visible browser login or WAM account picker, overriding the flag above. For systemd/CI hosts where a window must never open. |
| `M365_INTERACTIVE_TIMEOUT_MS` | How long to wait for you to finish the interactive sign-in (default `600000`, i.e. 10 minutes). |
| `M365_LOGIN_LOCALE` / `M365_LOGIN_TIMEZONE` | Browser locale and timezone presented during login (defaults `en-GB` / `Europe/Copenhagen`). These are part of the anti-bot-scoring fingerprint ([§11 F25](docs/hypotheses.md)) — set them to match your own machine if AAD starts treating your automated login as a bot. |
| `M365_FORCE_AGENT` | Override which tool requests carry the Copilot Studio tool agent. `1` (or `true`/`on`/`yes`) attaches it to every tool request (and turns off the GPT-6 Sol fallback below); `0` (or `false`/`off`/`no`) never attaches it. Unset, the proxy decides per model: GPT-5.x, `m365-copilot` and both Opus models take it, the other Claude models and `gpt-6-think-deeper` don't, and `gpt-6-sol` / `gpt-6.1-sol` take it with a fallback: if the first request with it comes back as a dead route, the proxy sends that request again without the agent and leaves the agent out from then on (see *GPT-6 Sol* above). |
| `M365_OPUS_FALLBACK_MODEL` | Model to serve `claude-opus` (Opus 5.5) requests with once its priority-access budget is used up, instead of returning a 429 — typically `claude-opus-4.8`, which isn't metered (premium accounts only). Applies until the budget resets; the response's `model` field names the model that answered. Unset by default. |
| `M365_SONNET_FALLBACK_MODEL` | The same for `claude-sonnet-5.6` and `claude-sonnet-5.5` (the paid Sonnet, 5.6 or 5.5 by account) once their shared priority-access budget is used up — e.g. `claude-sonnet-5` or `claude-sonnet` (Sonnet 4.6), both unmetered. Both fallback variables accept bare model names and `(chat)` IDs from `/v1/models`. Metered models and IDs naming another backend are ignored. Unset by default. |
| `M365_SCENARIO` / `M365_LICENSE_TYPE` | Override the entitlement the WebSocket is opened under (defaults: `OfficeWebIncludedCopilot` / `Starter`, switching to `OfficeWebPaidCopilot` / `Premium` for the entitlement-gated or scenario-split models — `claude-opus`, `gpt-6-think-deeper`, `gpt-6-astra`, `gpt-6.2-sol`, `gpt-6.2-astra`, `claude-sonnet-5`, `claude-sonnet-5.5`, `claude-sonnet-5.6`, `claude-auto`, `gpt-6.2` and `gpt-6.3-astra`; `claude-opus-4.8` and `gpt-6.1-sol` stay on the included one). `scenario` is what gates the model list (and picks Sonnet 4.6 vs the paid Sonnet, 5.5 or 5.6 by account, for the `Claude_Sonnet` tone, Sonnet 4.6 vs 5 for `Claude_Sonnet_5`, Opus 4.8 vs 5.5 for `Claude_Opus`, the 2026 models vs downgraded models for `Gpt_62_Chat`, `Gpt_62_Sol_Reasoning` and `Gpt_62_Astra_Reasoning`, and the reasoning model vs non-reasoning model for `Gpt_63_Astra_Reasoning` on credit-billed accounts); `licenseType` is sent with it and unlocks nothing by itself. Forcing the paid scenario on `gpt-6.1-sol` spends its separate GPT-6.1 Sol allowance (40 turns a day, 75 a week), which the proxy doesn't track. |
| `M365_WORK_IQ` | `0` (or `false`/`off`/`no`) sends StreamHub turns as the web client does with its Work IQ switch off: under `OfficeWebPaidCopilot` (unless `M365_SCENARIO` says otherwise) and without the built-in BizChat entry (`bizchat-as-gpt-scenario`). On by default, the client's default too: M365 then searches your work files (OneDrive, SharePoint) on its own and answers from them, other people's documents included, alongside what the harness reads locally. With it off GPT-6.2 Sol and Sonnet 5 used the harness's shell instead (3 of 3 probes). Premium accounts only (the paid scenario serves a non-premium one nothing), and the paid scenario may spend a metered model's allowance (GPT-6.1 Sol's, as above), which isn't measured ([hypotheses §64 F182](docs/hypotheses.md)). |
| `M365_TRANSPORT` | `streamhub` sends every model of the `chat` backend over StreamHub, the new web client's WebSocket (`copilot.cloud.microsoft`), under its `officeweb` scenario and without the tool agent; unset, every model uses Chathub. It doesn't apply to `claude-auto`, which is always sent over StreamHub, under the paid scenario. For accounts whose Chathub refuses GPT-6 (`InputTokenLimitExceeded` on any prompt). Under it the scenario no longer picks between models: `claude-sonnet` is Sonnet 5.5 there. A non-premium account needs `M365_SCENARIO=OfficeWebIncludedCopilot` with it: `officeweb` gives it no answer on any model (the proxy returns a 502 `scenario_not_served` that names this setting), and the included scenario serves it no more models than Chathub does. See [StreamHub](#streamhub-the-new-web-clients-transport). |
| `M365_BACKENDS` | Comma list of the backends whose models `/v1/models` lists and requests may name: `chat`, `cowork`, `code`, `word`, `excel`, `ppt` (default: all six). Cowork and Code run on Copilot's agent runtime and **charge every turn to your Copilot credits**; `word` is the Copilot agent of Word for the web, whose metered models count a premium account's turns on Word's own allowances, and which answers a non-premium account on Claude and GPT-6.x models that Chat refuses it; `excel` is the Copilot agent of Excel for the web, which does the same with its own picker and allowances; `ppt` is the Copilot agent of PowerPoint for the web, which has Sonnet 5.6 for a premium account and serves each turn of a non-premium account as `Gpt62Sol`, the ID of its GPT-6.2 Sol entry. `M365_BACKENDS=chat` keeps a proxy off them, and a request naming one that isn't listed then gets a 400. Chat requests are always served. See [Backends](#backends-chat-cowork-and-code). |
| `M365_DEFAULT_BACKEND` | Where a model ID without a `(backend)` goes when that backend is in `M365_BACKENDS` and serves the model (default `chat`). `cowork` moves `claude-sonnet-5.6` and the other runtime models there, and `word` every model that backend lists: `claude-opus-5.5`, `claude-opus-5` (on Chat another name of Opus 5.5), `claude-opus-4.8`, `claude-sonnet-5.5`, `gpt-6.2-sol`, `gpt-6.1-sol`, `gpt-5.6`, `gpt-5.5`, `auto`, and the three billed by Copilot credits (`claude-fable-5.2`, `gpt-6.2-astra`, `gpt-6.3-astra`); and `excel` every model that one lists: `claude-opus-5.5`, `claude-opus-5`, `claude-sonnet-5.5`, `gpt-6.2-sol`, `gpt-6.1-sol`, `gpt-5.6`, `gpt-5.5`, `auto`, and the two billed by Copilot credits (`claude-fable-5.1`, `claude-fable-5.2`); and `ppt` every model that one lists: `claude-sonnet-5.5`, `claude-sonnet-5.6`, `claude-opus-5.5`, `gpt-6.2-sol`, `auto`, and the two billed by Copilot credits (`gpt-6.2-astra`, `gpt-6.3-astra`). Every other ID stays on Chat. |
| `M365_AETHER_ENDPOINT` | The agent runtime's endpoint for `cowork` and `code`. Unset, the proxy asks the runtime's routing service once per process. |
| `M365_AUGLOOP_URL` | The WebSocket endpoint of AugLoop, the service on which the sessions of the `word`, `excel` and `ppt` backends open (default `wss://augloop.svc.cloud.microsoft/`). |
| `M365_CONVERSATION_TTL_HOURS` | How long the proxy keeps an idle conversation and continues it with only the new messages (default `24`). After that, the next request replays the whole history into a fresh M365 conversation. M365 keeps a conversation for at least 21 h ([hypotheses §46](docs/hypotheses.md)), and Word's agent for at least 44 h (§78); for Excel's agent that hasn't been measured (§82 H82g). PowerPoint's agent keeps a conversation only in the session that it began in, whose connection the proxy keeps open for 60 minutes after the last turn: a request that comes later sends the whole history (§85 F262). |
| `M365_RUNTIME_CONVERSATION_TTL_MINUTES` | The same for Cowork and Code conversations, in minutes (default `30`; Chat's TTL under `M365_SAVE_HISTORY=1`). They show as tasks in the Copilot app until deleted, so the proxy drops and deletes one this long after its last request, checking every minute. See [Backends](#backends-chat-cowork-and-code). |
| `M365_TURN_CHUNK_BYTES` | On the `chat` backend, the longest turn the proxy sends M365 whole, in UTF-8 bytes (default `400000`, at least `1024`; `0` sends every turn whole). M365 answers a turn of about 500k characters but doesn't keep it in the conversation, so a longer one goes up in parts: a replayed history as earlier-conversation parts the model acknowledges, then the request with the system prompt and tool framing; a long follow-up as numbered parts ([hypotheses §46, §47](docs/hypotheses.md)). |
| `M365_MAX_TURN_PARTS` | On the `chat` backend, the most M365 turns a long turn may take, its parts and the answered one (default `12`, at least `2`). Each part is a turn on the account's turn budget and, on a metered model, a unit of its allowance. A request that needs more gets a 400 `context_length_exceeded`, so the client compacts. |
| `M365_REPORT_USAGE` | Set to `0` for zero token counts in `usage`. By default they are estimates (see below). With `0`, pi 1.10 drops an answer that ends as `length`; set `M365_OUTPUT_CHAR_CEILING=0` as well to keep it. |
| `M365_NO_REASONING` | Set to `1` to leave the model's chain of thought out of replies. By default it goes out as `reasoning_content` (see [Chain of thought](#chain-of-thought-reasoning_content)). |
| `M365_TURN_IDLE_MS` | On the `chat` backend, the maximum silence between received frames, including before handshake (default `120000` ms); invalid, nonpositive or timer-overflow values fall back to the default. |
| `M365_RECONNECT_DELAY_MS` | On the `chat` backend, the delay before retrying a recognized network error (default `5000` ms; `0` disables the delay). Invalid, negative or timer-overflow values fall back to the default. |
| `M365_CACHE_FILE` | Override MSAL token cache location. The cache is replaced by renaming a temporary file in the same directory, so the path must be an ordinary file in a writable directory: a single file bind-mounted into a container (or on another filesystem from its directory) fails with `EBUSY`/`EXDEV` and the proxy reports a cache write error instead of carrying on. Mount the cache's directory instead. The error's `cause` carries the OS error code. |
| `M365_SECRETS_FILE` | Override credentials file location |
| `CHROMIUM_PATH` | Path to Chromium binary for automated login |

### Usage / context-window % in responses

M365 reports no token counts, so `prompt_tokens` and `completion_tokens` are the
proxy's estimates: the whole request as the model reads it (history, system
prompt, tool framing) and the reply, at 4 UTF-8 bytes a token (`M365_REPORT_USAGE=0`
for zeros). They let a client see its context fill and compact before its window
runs out; Codex never compacted without them. A client compacts at the window it
is configured with: OpenClaw's generated config gives every model 128,000. How much
context M365 actually gives on the `chat` backend: GPT-6.x models read about 270k tokens a turn and
summarize older turns; the Claude models read 2M characters or more and keep about
1.6M over a conversation ([hypotheses §47](docs/hypotheses.md)).

On `/v1/chat/completions`, `completion_tokens` is not the estimate for an answer that ends as
`length`: it is the request's `max_completion_tokens` (or `max_tokens`) when that is the larger
number, and a streamed answer of this kind has `usage` even without `stream_options.include_usage`.
pi would otherwise drop the answer (hypotheses F9). A client that counts its context from `usage`
counts that number too.

The block also carries M365 extension fields with the **per-conversation
message quota**:

```json
"usage": {
  "prompt_tokens": 300548,
  "completion_tokens": 57,
  "total_tokens": 300605,
  "x_m365_conversation_messages": 42,
  "x_m365_conversation_max": 600,
  "x_m365_conversation_pct": 7,
  "x_m365_conversation_remaining": 558,
  "x_m365_content_origin": "DeepLeo",
  "x_m365_turn_count": 42,
  "x_m365_classifier_scores": {
    "BotOffense": 1.27e-7,
    "dea_violation": 2.81e-6
  },
  "x_m365_dea_score": 2.81e-6,
  "x_m365_offense_score": 1.27e-7
}
```

`x_m365_dea_score` is M365's own "disengaged-eligible answer" classifier
score — the closest signal to "am I about to get Disengaged?". Empirically:
clean tool calls sit at ~1 × 10⁻⁸, prose at ~1 × 10⁻⁶, jailbreak-shaped
prompts at ~1 × 10⁻³. Disengaged itself fires at some threshold > 2 × 10⁻³
that we haven't yet pinpointed. Clients can monitor this to back off before
tripping the filter.

On the Cowork and Code backends, `x_m365_credits` is what the request's turns
were charged in Copilot credits. On the `word` backend, the response of a model
that counts on one of Word's allowances carries what is left of each of them, as
far as the proxy knows when the turn ends: `x_m365_word_<model>_daily_remaining`
or `x_m365_word_<model>_weekly_remaining`, where `<model>` is `opus55`, `opus`
(Opus 5 and Opus 4.8), `sonnet55`, `gpt61sol` or `gpt62sol` (or `gpt62astra`,
`gpt63astra` or `gpt63supernova`, for an account with allowances of those).
Word's model contract has the count of one of an allowance's two periods, the
one with fewer turns left, and that is the field a response has. It has both for
an allowance that a metering map of the same UTC day had: over Chathub a
paid-scenario turn of the `chat` backend brings a map with all of Word's
allowances, and on a premium account an included-scenario turn (`gpt-5.5`, for
example) brings one with the allowance of GPT-6.2 Sol alone. A non-premium
account's responses have none of them: Word's agent counts its turns on no
allowance. On the `excel` backend the field is
`x_m365_excel_<model>_daily_remaining`, where `<model>` is `opus55`, `opus`
(Opus 5), `sonnet55`, `gpt61sol` or `gpt62sol`: Excel's model contract has given
a count of the day for each of its allowances, and none of a week, which would
come as `x_m365_excel_<model>_weekly_remaining`. A non-premium account's
responses have neither. On the `ppt` backend the field is
`x_m365_powerpoint_<model>_daily_remaining`, where `<model>` is `opus55` or
`sonnet55`, the two entries for which PowerPoint's model contract names a count
of the day on a premium account.

The responses of `/v1/messages` and `/v1/responses` carry the token counts, and none
of the `x_m365_…` fields.

Clients that ignore unknown extension fields keep working; curious users can
read them. See [docs/hypotheses.md §0](docs/hypotheses.md) for the full
findings dump and [§2](docs/hypotheses.md) for what we tried and didn't find.

## Config files

All stored in `~/.config/opencode-m365/`:

| File | Description |
|---|---|
| `secrets.json` | Login credentials (email, password, mfaSecret) and an optional client certificate (clientCertPath, clientCertPassword) |
| `msal-cache.json` | MSAL token cache (auto-managed) |
| `agent-id.json` | Cached Copilot Studio agent ID |
| `debug.log` | Debug log (when `M365_DEBUG=1`; renamed by `M365_LOG_FILE`) |
| `frames/` | WebSocket frame dumps (when `M365_DUMP_FRAMES=1`; moved by `M365_FRAME_DIR`) |
| `runtime-conversations/`, `office-agent-chats/` | One file per running proxy: the Cowork and Code conversations, and the chats of the `(word)`, `(excel)` and `(ppt)` models, that it has still to delete |

## Development

```sh
pnpm install
pnpm build            # Build all packages
pnpm run dev          # Start standalone proxy on :4141
pnpm run test:unit    # Run vitest unit tests (no auth/network)
pnpm run test:live    # Run live integration tests against M365
```

## Known limitations

- **M365 "disengages" on large tool payloads** — heavy agent harnesses (e.g. opencode's ~15-tool prompt) get empty `Disengaged` responses. Keep the toolset lean (this is why [pi](https://pi.dev/) works well). A heavy harness can be trimmed to fit, though opencode in particular needs that done in the proxy rather than through its own config, and its tool count has since dropped — see [docs/m365-copilot-api.md](docs/m365-copilot-api.md#the-disengaged-filter).
- Tool calling is emulated (prompt injection + a Copilot Studio agent), not native function calling — robust with the agent, unreliable without it
- The `think-deeper` / `*_Reasoning` models take 10-30s per response
- Hard quota of ~600 messages **per conversation** (mitigated by session reuse + delta sends)
- `claude-opus` needs a paid/premium seat and has its own small priority-access quota (40 turns a day, 75 a week; every tool call is a turn) that resets at midnight UTC (weekly on Monday); exhaustion surfaces as a 429, or as a switch to `M365_OPUS_FALLBACK_MODEL`. `claude-opus-4.8` needs a premium account too, but has no such quota
- `claude-sonnet-5.6` and `claude-sonnet-5.5` (the paid Sonnet, 5.6 or 5.5 by account) need a paid/premium seat and share a priority-access quota of their own (80 turns a day, 150 a week), handled the same way (`M365_SONNET_FALLBACK_MODEL`). `claude-sonnet-5` needs the seat but has no quota. The other Claude models need the seat too (on Chat; [Word's](#words-copilot-agent-as-a-backend-word) and [Excel's](#excels-copilot-agent-as-a-backend-excel) agents answer a non-premium account as well)
- On the `word` backend, the Claude entries, and on a premium account `auto(word)`, send a reply whole when it is complete instead of streaming it, it passes no images or files on, and each of its conversations is a chat in your Copilot history until the proxy deletes it ([details](#words-copilot-agent-as-a-backend-word))
- On the `excel` backend, `claude-sonnet-5.5(excel)`, `claude-opus-5.5(excel)`, `claude-opus-5(excel)` and `auto(excel)` send a reply whole when it is complete instead of streaming it, it passes no images or files on, it reads and changes no workbook, and each of its conversations is a chat in your Copilot history until the proxy deletes it ([details](#excels-copilot-agent-as-a-backend-excel))
- On the `ppt` backend each turn of a non-premium account is served as `Gpt62Sol`, the ID of the agent's GPT-6.2 Sol entry, every entry's reply comes at the end of its turn and not while it is being written, the backend passes no images or files on, it reads and changes no presentation of yours, the agent keeps a conversation only in the session that the proxy keeps open for that conversation, and each conversation is a chat in your Copilot history until the proxy deletes it ([details](#powerpoints-copilot-agent-as-a-backend-ppt))
- Streaming: **tool-less** responses stream incrementally (deltas forwarded as they arrive). **Tool-calling** turns are still buffered server-side — the raw text has to be parsed for tool-call fences before it can be emitted — so those arrive as a single chunk at the end (with an immediate HTTP 200 + heartbeats so the client never times out waiting)
- **M365 deletes `[word]:` from a reply's final text**, code blocks included, and not every time: `[regex]::Replace(` arrives as `:Replace(`, and a Python `def f(self) -> list[str]:` or `if row[col]:` loses the token and the line break after it. The proxy puts the text back from the streamed deltas where it has them; on Windows it asks for full dotted .NET type names (`[System.Text.RegularExpressions.Regex]::Replace`) and won't run a PowerShell command that still lost one. A short reply may come without deltas, so Python or JavaScript written that way can still arrive broken (usually as a syntax error the model then sees). See [hypotheses §40 F111](docs/hypotheses.md)
- On the `chat` backend, a single reply is capped by M365 at roughly 11-12k characters; a longer file written in one go can end early (finish_reason `length` from 12,000 characters, `M365_OUTPUT_CHAR_CEILING`). pi 1.10 prints such an answer with "Response was truncated" on stderr, and `pi -p` exits 1, whether M365 cut the answer or not

## License

[MIT](LICENSE). Use at your own risk — this speaks to Microsoft's API with your own
credentials, on your own account, and that's between you and your tenant's
acceptable-use policy.
