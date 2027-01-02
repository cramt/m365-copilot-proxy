# The M365 Copilot API — field notes from reverse engineering

Microsoft 365 Copilot (the "BizChat" / "Office web" Copilot, **not** the public
Azure OpenAI API) has no documented developer API. It is a **SignalR-over-WebSocket**
service intended to be driven only by Microsoft's own first-party web/desktop clients.
This document records everything we learned wiring it up as an OpenAI-compatible
backend, so the next person (or agent) doesn't have to rediscover it.

Everything here is observed behaviour as of **June 2026**, against the
`substrate.office.com` Sydney backend. Microsoft can change any of it without notice.

> Source of truth in this repo: `packages/core/src/{auth,copilot,session,agent,schemas}.ts`.

---

## 0. TL;DR — the weird parts

If you read nothing else:

1. It's **SignalR over WebSocket** to `wss://substrate.office.com/m365Copilot/Chathub/{oid}@{tid}`, framed with `0x1E` record separators. **Not** HTTP, not OpenAI.
2. The **access token goes in the WebSocket URL query string** (`access_token=...`), not a header.
3. **Node's native `fetch`/`WebSocket` do not work** — you must use the `ws` npm package and send a real browser `Origin` + `User-Agent`, or the server refuses.
4. A **`Metrics` frame must be sent in the same WS payload** as the chat message, or the turn never starts.
5. The **model is selected by a `tone` string** (`magic`, `Gpt_5_4_Reasoning`, …), not a model ID.
6. Auth uses **MSAL PKCE with the `nativeclient` redirect**, which a real browser bounces to `/common/wrongplace` — you must scrape the auth code from the *navigation request*, not wait for the redirect to land.
7. **Tool calling is not native.** It only works reliably if you create a **Copilot Studio agent** and reference it per request; otherwise M365 ignores tool instructions and answers in prose / hallucinates.
8. M365 has a **"Disengaged" safety filter**: large or jailbreak-looking prompts get a `messageType:"Disengaged"` message with **empty content** — which is easy to mistake for rate limiting.
9. The **new web client (`copilot.cloud.microsoft`) uses StreamHub**, a second endpoint with the same SignalR protocol but item-based framing; `M365_TRANSPORT=streamhub` makes the proxy use it (§13). Not every user gets the new client: some users' client at the same address still uses Chathub.
10. The web app's **Cowork and Code tabs are a different service**: an agent runtime with a REST + SSE API, its own token scope, longer turns (2M characters on GPT) and a charge in Copilot credits on every turn. The proxy's `cowork` and `code` backends use it (§14).
11. The **Copilot pane of an Office app is a third service**: AugLoop, one WebSocket of JSON messages with its own token scope, where the pane's agent takes a turn as a signal and answers in annotations. The panes of Word, Excel and PowerPoint each have their own model picker, with allowances apart from those of Chathub's models. The agents of Word and Excel answer a non-premium account on Claude and GPT-6.x models that the `chat` backend refuses it, and PowerPoint's agent serves such an account's turns with the ID `Gpt62Sol`. The proxy's `word`, `excel` and `ppt` backends use them (§15).

---

## 1. The endpoint

```
wss://substrate.office.com/m365Copilot/Chathub/{oid}@{tid}?{query}
```

- `{oid}` and `{tid}` are the **object id** and **tenant id** from the JWT (`oid`/`tid` claims). Decode the token to get them — see `decodeJwt()` in `copilot.ts`.
- The query string carries session identifiers, feature flags, **and the access token**:

| Param | Value / notes |
|---|---|
| `access_token` | The full Sydney JWT (see §2). Yes, in the URL. |
| `ConversationId` | A UUID you generate; reused across turns to keep server-side context. |
| `chatsessionid` / `clientrequestid` / `X-SessionId` | UUIDs (per-request and per-session). |
| `source` | `"officeweb"` (note: the literal value is double-quoted in the original client). |
| `product` | `Office` |
| `agentHost` | `Bizchat.FullScreen` |
| `licenseType` | `Starter`, or `Premium` alongside the paid scenario. Not a model lever on its own (§5). |
| `scenario` | `OfficeWebIncludedCopilot`, or `OfficeWebPaidCopilot` for Opus — **this is what gates the model list** (§5). |
| `variants` | A long comma-separated list of feature flags (see `VARIANTS` in `copilot.ts`). Most are cargo-culted from a captured session; removing them is untested. |

---

## 2. Authentication

### Client and scopes
- **Client ID:** `c0ab8ce9-e9a0-42e7-b064-33d422df41f1` (a Microsoft first-party app id — *we did not register this*; it's the Office web Copilot client).
- **Work or school accounts only.** The client rejects a personal Microsoft account at the username step ("You can't sign in here with a personal account", #64), and consumer Copilot (M365 Personal/Family, copilot.microsoft.com) is a different service anyway; it does not serve `substrate.office.com/m365Copilot`.
- **Authority:** `https://login.microsoftonline.com/common`
- **Redirect URI:** `https://login.microsoftonline.com/common/oauth2/nativeclient`
- **Chat scopes:**
  - `https://substrate.office.com/sydney/M365Chat.Read`
  - `https://substrate.office.com/sydney/sydney.readwrite`
- The resulting token has **audience `https://substrate.office.com/sydney`** and is ~3500 chars.
- **Agent management needs two more scopes** (separate silent/interactive acquisitions):
  - `https://api.powerplatform.com/.default` (Copilot Studio)
  - `https://api.bap.microsoft.com/.default` (environment discovery)

### Flow: MSAL PKCE
We use `@azure/msal-node` `PublicClientApplication` with PKCE. The token cache is persisted to `~/.config/opencode-m365/msal-cache.json` and refreshed silently when possible.

MSAL and agent-ID cache snapshots are published through exclusive same-directory
0600 temporary files: write the full snapshot, fsync and close it, then rename.
New parent directories are 0700; existing shared parents are not chmodded. Replacing
an old cache also replaces its permissions. Local publication failures throw
`CachePersistenceError` (message without paths or cache bytes, with a recognized OS errno;
its `cause` holds only that code and syscall, e.g. `EBUSY (rename)`),
not an authentication miss: they must not trigger browser login or optional-agent
fallback. A failure before rename leaves the previous complete cache intact;
a directory-fsync failure after rename reports failure but leaves the new complete
snapshot published. Directory fsync is attempted where supported, not on Windows.
Windows refuses to rename over a file that another handle has open (a reader, a
competing writer's rename, a scanner after either), with `EPERM`, `EACCES` or `EBUSY`;
a scanner held the destination up to 1.6 s at a time. There the rename is retried for
up to 5 s, unless a directory is in the way. Elsewhere a refused rename fails at once.
Because the swap is a rename, `M365_CACHE_FILE` on a single
bind-mounted file fails with `EBUSY`/`EXDEV`, where the earlier in-place write worked:
mount the containing directory instead.
This is atomic snapshot publication, **not cross-process MSAL merging or guaranteed
power-loss durability on every OS/filesystem**. Configured ancestor directories must
be trusted: a destination symlink is replaced rather than followed, an immediate
symlink parent is rejected, and hostile ancestor swaps are outside this guarantee.

> **The cache is disposable (tested June 2026, `scripts/token-regen-probe.mjs`).** Delete `msal-cache.json` and the next `getToken()` self-heals: silent fails → automated browser login (stored creds + TOTP) → a fresh, working token in **~12s**, no human in the loop. The regenerated token is **functionally identical** — same `aud`/`appid`/`tid`/`oid`/scopes, only `iat`/`exp`/`uti` change. Point auth at a throwaway cache with `M365_CACHE_FILE` to test this without touching the real one.
>
> **Re-auth does NOT clear account throttling** — the fresh token carries the same `oid`, so it lands in the same account-keyed throttle bucket. Throttling is identity-level, not token-level.
>
> **Observed token scopes** (the Sydney token already carries these): `CopilotPlatform{Content.Process,Files.ReadWrite(All),Mail.Read(.Shared),Presence.Read(.All),Sites.Read.All,Teams.ReadWrite.All,User.Read,License...,ProtectionScopes...,DataLossPrevention...}` + `M365Chat.Read` + `sydney.readwrite`. So the auth we hold already has the entitlements behind Files/Mail/Sites/Teams/Presence — the foundation for any Graph "Work" grounding (hypotheses §8 H8.11).

### The `nativeclient` redirect gotcha (this one cost hours)

**Windows broker alternative:** `M365_AUTH_MODE=wam` uses MSAL Node's
`NativeBrokerPlugin` instead of this browser flow. The native broker selects the
registered `ms-appx-web://Microsoft.AAD.BrokerPlugin/<client-id>` redirect. The
existing Microsoft client ID and Sydney scopes returned a broker token on Windows
ARM64 where browser PKCE was blocked by token protection (`530084`); a subsequent
silent acquisition also succeeded (hypotheses §44). This does not establish that
every account or policy supports the path. Only account-selection metadata is
persisted by the proxy; WAM owns refresh tokens. The separate `wam-account.json`
metadata write is not covered by the MSAL/agent atomic-publication guarantee: it
writes in place, and an existing file's permissions are not tightened. A failed or
partial write can affect later account selection. `M365_ENABLE_INTERACTIVE_APPROVAL`
and `M365_NO_INTERACTIVE` govern native prompts too, with no browser fallback.

The `nativeclient` redirect URI is designed to be **intercepted by an embedded native host** (WebView2 etc.) *before the page loads*. A real browser instead follows the redirect one hop further and lands on **`https://login.microsoftonline.com/common/wrongplace`** ("This is not the right page"). So:

- `page.waitForURL("**/oauth2/nativeclient**")` **misses** the auth code — the `?code=` URL exists only transiently before the bounce.
- **Fix:** attach a `page.on("request")` listener and pull `code` out of the *navigation request* to `…/oauth2/nativeclient?code=…`. See `runBrowserLogin()` in `auth.ts`.

### WSL Edge login (opt-in)
The optional WSL Edge path bypasses Playwright and stored credentials after silent MSAL
acquisition fails. Only `M365_EDGE_LOGIN=1` enables it: `M365_ENABLE_INTERACTIVE_APPROVAL=1`,
WSL detection and an existing `secrets.json` do not, so every other login path is unchanged.
`M365_NO_INTERACTIVE=1` vetoes it. The proxy copies the selected profile's History database
and optional WAL into a private temporary directory, accepts only the exact `nativeclient`
redirect origin/path with the generated OAuth state, and exchanges its code with PKCE.
History lookup and Edge's `--user-data-dir` share one resolved user-data root;
`M365_EDGE_USER_DATA` takes a Linux/WSL path (not Windows syntax or a profile
subdirectory), converted with `wslpath -w` for the Windows browser launch.
Copies are removed after each read; a crash may leave one behind, and the redirect may remain
in Edge history. Node.js 22.13+ with `node:sqlite` is required for this path. See the README's
WSL sign-in section for profile/path overrides and privacy considerations. Offline synthetic
history tests do not establish compatibility with every live Edge profile or tenant policy.

### Automated login quirks (Playwright)
- The converged AAD login page keeps **hidden duplicate `<input type=password>` nodes**; a naive `fill()` can target a stale hidden one and submit an empty password. Fill the **visible** `name=`-selected field and verify the value landed (`fillVerified()`).
- Field selectors: email `input[name="loginfmt"]`, password `input[name="passwd"]`, TOTP `input[name="otc"]`.
- On NixOS, Playwright's bundled `chrome-headless-shell` fails (`libglib-2.0.so.0`); point it at a system Chromium via `CHROMIUM_PATH` (`resolveChromiumPath()`).
- TOTP codes are single-use per 30s window — space retries past the window.
- **Client certificates.** With `clientCertPath` (and `clientCertPassword`) in `secrets.json`, both
  Playwright logins pass the PKCS#12 bundle as Playwright's `clientCertificates` for
  `https://certauth.login.microsoftonline.com`, `https://certauth.login.microsoftonline.us` and
  `https://device.login.microsoftonline.com` (`CLIENT_CERT_ORIGINS`, `client-cert.ts`). Which of them asks
  for it depends on the tenant. Playwright implements the option with a local SOCKS proxy: all of the
  login browser's traffic goes through it, Node makes each TLS connection and presents the certificate to
  an origin that asks for one, and Chromium is told to accept the proxy's own certificate. So the servers
  see Node's TLS handshake, not Chromium's. `DEBUG=pw:client-certificates` logs each connection the proxy
  makes.
- **A device certificate needs a macOS or Windows user agent.** For a Linux user agent Entra's sign-in page
  config says `sDevicePlatformForUi: "Linux"` and `sDeviceState: "Unregistered"`, and Entra doesn't ask for
  the certificate, so a policy that requires a registered device refuses the sign-in. Set `M365_LOGIN_UA` to
  a macOS or Windows Chrome user agent. Playwright derives the client hints (`Sec-CH-UA-Platform`) from it;
  `navigator.platform` keeps the real value. A token from a sign-in that presented a device certificate
  carries the device's ID in its `deviceid` claim.
- **An OAuth error ends the login at once.** The `nativeclient` redirect can carry `error`, `error_subcode`
  and `error_description` instead of a code (a Conditional Access block, a cancel). The login fails with
  them right away (`nativeclientRedirectCode()`, `login-page.ts`) instead of waiting for its 45 s
  timeout. With `M365_DEBUG=1` the log also lists each page the login browser loads (`Login page:`, origin
  and path only, since the query strings carry the OAuth state, the code and the login hint).
- **Managed Windows PCs (Entra-joined, Intune) can sign in silently with Chrome.** With the Chrome
  policy `CloudAPAuthEnabled=1`, Chrome signs in with the Windows PRT. The interactive path
  (`M365_ENABLE_INTERACTIVE_APPROVAL=1`, `CHROMIUM_PATH` set to chrome.exe, a Windows
  `M365_LOGIN_UA`) got its code in about a second with no prompt. Edge under Playwright fails
  (`Browser window not found`) when the policy `BrowserSignin=2` forces a profile sign-in first.
  `resolveChromiumPath()` probes with `command -v`, which Windows lacks, so set `CHROMIUM_PATH`
  there (hypotheses §39 F104).

---

## 3. Transport: SignalR over WebSocket

### Required headers
The `ws` client must send browser-like headers or the upgrade is rejected:
```
Origin: https://m365.cloud.microsoft
User-Agent: Mozilla/5.0 (… Firefox/148.0)
```
Node's built-in `WebSocket` doesn't let you set these the same way and **does not work** — use the `ws` npm package.

### Framing
SignalR JSON protocol. **Every frame is terminated by a `0x1E` (RS, record separator) byte.** A single WS message can contain multiple `0x1E`-separated frames; split on `0x1E` and parse each non-empty chunk.

### Handshake
On open, send:
```
{"protocol":"json","version":1}\x1E
```
The server replies with `{}` (empty handshake-OK) — sometimes as an empty object, sometimes the first parse just succeeds. After that, send the chat turn.

### Frame types (the `type` field)
| `type` | Meaning |
|---|---|
| `1` | **Invocation / update.** Server→client streaming updates use `target:"update"`. Client→server `Metrics` also uses type 1. |
| `2` | **Stream item** — emitted at the end with the final conversation item; we treat it as "close". |
| `3` | **Completion** — has an optional `error`. |
| `4` | **Invocation (no-result)** — this is what we **send** for the chat turn (`target:"chat"`). |
| `6` | **Ping** — reply with `{"type":6}\x1E` to keep alive. |
| `7` | **Close** — optional `error`. |

See `handleMsg()` in `session.ts` for the dispatch.

---

## 4. Sending a chat turn

You send **two frames in one `ws.send()`**: the chat invocation **and** a `Metrics` frame. Omitting the Metrics frame causes the turn to silently never produce output.

```
<chat invocation JSON>\x1E<metrics JSON>\x1E
```

### The chat invocation (`type: 4`, `target: "chat"`, `invocationId: "0"`)
Key fields inside `arguments[0]` (full shape in `session.ts::sendChat`):

| Field | Notes |
|---|---|
| `message.text` | The actual prompt string. |
| `message.author` | `"user"` |
| `tone` | **Selects the model** — see §5. |
| `thinkingLevel` | Optional: the reasoning effort the web client's model selector offers for some tones (its item's `thinkingLevels`, e.g. `low` … `max`), sent beside `tone`, in StreamHub's `chatStreamRequest` too. Without it a turn gets the item's default. The server takes any string (an unknown one answered as the default did). The proxy sends the request's `reasoning_effort` here for the tones in `TONE_THINKING_LEVELS` (hypotheses §73). |
| `fastModeLevel` | Optional `fast` / `standard`, sent beside `tone` by the web client for items with `fastModeLevels`. The proxy doesn't send it. |
| `source` | `"officeweb"` |
| `streamingMode` | `"ConciseWithPadding"` |
| `isStartOfSession` | `true` on the first turn of a conversation, `false` after. |
| `allowedMessageTypes` | A long allow-list (`Chat`, `Suggestion`, `Progress`, `EndOfRequest`, …). |
| `clientInfo` | `clientPlatform:"mcmcopilot-web"`, `clientAppName:"Office"`, etc. |
| `plugins` | `[{Id:"BingWebSearch",Source:"BuiltIn"}]` **when no agent**. |
| `threadLevelGptId` / `gpts` | Set **instead of** `plugins` when using a Copilot Studio agent (see §10). |
| `locationInfo` / `locale` | The original client sends a real timezone/locale; values seem cosmetic. |

`invocationId` is always `"0"` even across reconnects — each turn is a fresh WebSocket.

### Images in a turn (vision)

The web client uploads a pasted image first, then points the chat message at it:

1. `POST https://substrate.office.com/m365Copilot/UploadFile`, form-encoded, with the chat token:
   `scenario=UploadImage`, `conversationId=<the conversation's id>`, `FileBase64=data:image/png;base64,…`,
   `optionsSets=cwcgptvsan`, `optionsSets=flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch`; headers
   `X-Scenario: OfficeWebIncludedCopilot`, `X-Variants: feature.EnableImageSupportInUploadFile`, the
   `m365.cloud.microsoft` Origin/Referer. The JSON reply carries a `docId`.
2. The chat invocation's `message.messageAnnotations: [{ id: <docId>, messageAnnotationType: "ImageFile",
   messageAnnotationMetadata: { "@type": "File", annotationType: "File", fileType: "png", fileName } }]`.

Nothing else is needed: no GPT-V `optionsSets` on the turn, and it works with the tool agent attached
(hypotheses §33 F86). `core/src/image-input.ts`; the handler sends the OpenAI `image_url` (data URL)
parts of the messages a turn carries.

`GET /v1/models` advertises `input_modalities: ["text", "image"]` for models routed
to Chat, so clients such as Codex allow image attachments. The other backends
stay text-only: their adapters do not forward attachments. Plain aliases
follow `M365_DEFAULT_BACKEND` when determining their advertised capabilities.

### Documents in a turn

A document doesn't go to `UploadFile`. The web client puts it in the user's OneDrive and points the
message at it (hypotheses §42 F117):

1. `POST https://graph.microsoft.com/v1.0/me/drive/special/copilotuploads:/<name>:/createUploadSession`
   with a Graph token (`Prefer: ExtractTextOnCommit`), then `PUT` the bytes to the returned `uploadUrl`.
2. The chat invocation's `message.messageAnnotations: [{ id: "SPO_<base64 siteId,webId,listId>_<itemId>",
   text: <name>, url: <webUrl>, messageAnnotationType: "LocalFile" }]`; the ids come from the item's
   `sharepointIds`.

`core/src/file-upload.ts`; the handler sends the OpenAI `file` parts (`file_data` data URL, `filename`).

### The mandatory Metrics frame (`type: 1`, `target: "Metrics"`)
```json
{
  "arguments": [{ "Timestamps": {
    "ConnectionStart": "<iso>", "UserInputStart": "<iso>",
    "ConnectionEstablished": "<iso>", "UserInputSubmit": "<iso>"
  }}],
  "target": "Metrics",
  "type": 1
}
```
The timestamp values appear cosmetic, but the frame's **presence is required**.

---

## 5. Models are selected by `tone`, not model id

There is no `model` parameter. The `tone` string on the chat message picks the model/mode:

| Our model id | `tone` | Notes |
|---|---|---|
| `m365-copilot` / `auto` | `magic` (auto-routing) | default; routes GPT-5 class |
| `quick` | `Gpt_5_5_Chat` | alias of `gpt-5.5`. Was `Gpt_Quick`, now rejected, and no unversioned chat tone survives (`Gpt_Chat` is rejected too) |
| `think-deeper` | `Gpt_5_5_Reasoning` | alias of `gpt-5.5-think-deeper`. Was `Gpt_Reasoning`, now rejected |
| `claude` / `claude-sonnet` / `claude-sonnet-4.6` | `Claude_Sonnet` | **real Anthropic Claude Sonnet 4.6** (self-identifies; it was 4.5 until Sep 2026 — `claude-sonnet-4.5` is kept as an alias), premium accounts only (see below) |
| `claude-sonnet-5.6` | `Claude_Sonnet` **+ paid scenario** | The paid Sonnet, which depends on the account: **Claude Sonnet 5.6** on a premium account billed in credits since 2026-12-22 (self-ID "Claude Sonnet 5.6", the selector titles the item "Sonnet 5.6"), and still **Claude Sonnet 5.5** on a premium account not billed in credits on 2026-12-23 (3 of 3 turns, the selector titles it "Sonnet 5.5"; hypotheses §80 F246). `scripts/chathub-tones.mjs` prints which one an account has, without a turn. Either way each turn lowers `ClaudeSonnet55QueryDaily`/`Weekly` by 1: Sonnet 5.5's budget (80/day, 150/week, below) under the same keys. Default framing `relay`, inherited, not benched |
| `claude-sonnet-5.5` | `Claude_Sonnet` **+ paid scenario** | The same route as the row above, so the same model: Claude Sonnet 5.6 or 5.5, by account (§80 F246). **Claude Sonnet 5.5** self-IDs "Claude Sonnet 5.5", often wrapped as "Microsoft Copilot (based on Claude Sonnet 5.5)", stated cutoff `2026-06` as of 2026-12-15 and verified through Feb 2026 without Bing, emitting `ChainOfThoughtSummary` on every Chathub paid turn including self-ID — previously seen on worked prompts in §50 F149 and absent on a 400-word story in §62 F174, hypotheses §72; was stated cutoff `2026-01` when introduced on 2026-10-06 — this route was Sonnet 5 before. Same tone as the row above: the scenario picks the model (see below). Fastest 3/3 solver among 17 tested tones on the 8-house logic puzzle (median 169.0 s, §72 F208). **Metered by priority access** (80/day, 150/week, below). Has Sonnet 5's server-side tools (`/home/claude`) — see "Claude Sonnet 5" below. Default framing `relay` (hypotheses §26) |
| `claude-sonnet-5` | `Claude_Sonnet_5` **+ paid scenario** | **Claude Sonnet 5** (self-IDs "Claude Sonnet 5", cutoff 2026-01), on its own tone since 2026-10-06. Not metered. On the included scenario this tone serves Sonnet 4.6, like `Claude_Sonnet`. Has its own server-side tools — see "Claude Sonnet 5" below |
| `claude-sonnet-think-deeper` | `Claude_Sonnet_Reasoning` | Claude Sonnet + reasoning (included scenario, premium accounts only; not re-identified since 4.5) |
| `claude-opus` / `claude-opus-5.5` / `claude-opus-5` | `Claude_Opus` **+ paid scenario** | **real Opus — Claude Opus 5.5** (self-IDs "Claude Opus 5.5", cutoff 2026-06, verified through Mar 2026 without Bing, since at least 2026-10-01; it was Opus 5, cutoff 2026-05, in September — `claude-opus-5` is kept as an alias). Reachable ONLY under `scenario=OfficeWebPaidCopilot` (see below). Solved 6/6 on the 8-house logic puzzle across StreamHub (3/3, median 268.8 s) and Chathub (3/3, median 300.7 s; pooled median 284.8 s, §72 F208). Metered by priority access (below). Tool requests carry the tool agent, with the `relay_batch` framing (hypotheses §24) |
| `claude-opus-4.8` / `claude-opus-4.5` | `Claude_Opus` **+ included scenario** | **Claude Opus 4.8** (self-IDs "Claude Opus 4.8; Anthropic", cutoff 2026-01 or 2025-01, since 2026-10-11 at the latest; it was Claude Opus 4.5 before, and `claude-opus-4.5` is kept as an alias), premium accounts only, and **not** metered by priority access. Same tone as the row above: the scenario picks the model. Serves with the tool agent and without it on a premium account; on a non-premium one it now returns `ClaudeUnavailableForLicense` on both paths (§72 F209; previously the "registered but dead" route, which the proxy reports as a 502 `model_route_unavailable`). Tool requests carry the agent: agent-less it has its own code interpreter and, under a framing that doesn't steer it out (`baseline`), works there instead of in the harness (1/10 vs 8/10 with the agent); under `relay_batch`, its default, the two paths tie (30/30 each, 2.60 vs 2.53 turns per task) (hypotheses §36). Tool-less requests go agent-less. Opus 4.5 served ONLY with the agent; its system prompt called it "Claude Opus 5", and it sometimes ended a tool fence with its native call markup (`</invoke>`, `</parameter>`, `</function_calls>`), which the parser strips (§24 F54, F57) |
| `claude-auto` | `Claude_Auto` **+ paid scenario, over StreamHub** | **Opus 5.5 by self-ID, not counted in Opus's priority-access budget** (2026-11-23, hypotheses §62; re-confirmed 0 of 8 StreamHub turns metered and 3/3 StreamHub logic-puzzle solves at median 181.5 s on 2026-12-15, plus 2/3 solves + 1 single-clue error (54/55 clues) at median 213.0 s with 6/6 Chathub paid turns metered and 0/3 on Chathub included, §72). Self-IDs "Claude Opus 5.5" (cutoff 2026-06) on the paid scenario over either transport and under `officeweb`, and sends chain-of-thought summaries as `Claude_Opus` does. Over Chathub's paid scenario every turn lowers `ClaudeOpusQueryDaily` and `ClaudeOpusQuery75` by 1, as `Claude_Opus` does; over StreamHub none did, while StreamHub's `Claude_Opus` turns did (below, *priority access*). So the proxy sends it over StreamHub whatever `M365_TRANSPORT` says (`STREAMHUB_MODELS`), under the paid scenario, agent-less. A non-premium account gets `ClaudeUnavailableForLicense` on either transport. On the included scenario the tone self-IDs as the GPT-5 chat model (`GPT 5.5; 2024-06` 3/3 on Chathub and StreamHub, §72). Default framing `relay_batch` |
| `claude-fable` / `claude-fable-5.1` | `Claude_Fable` | **Claude Fable 5.1** ("Fable 5.1" in the web client, marked "Uses credits"; "Fable 5.2" there on 2026-12-15), mapped since 2026-11-18 — see the `Claude_Fable` note below. Serves on the included scenario, premium accounts only; agent-less like every Claude tone but Opus. Its StreamHub turns are charged to the user's Copilot credits. Its selector item has `thinkingLevels` low … max (default high), which the proxy sends from `reasoning_effort` (hypotheses §73; not measured on this tone). On a premium account not billed in credits (2026-12-16) it self-IDed as "Microsoft Copilot" on the included scenario, "GPT-5" on the paid one and "GPT-5.6" under `officeweb` (§73 F221). Default framing `relay_batch`, unbenched (hypotheses §45) |
| `gpt-5.5` / `gpt-5.5-quick` | `Gpt_5_5_Chat` | current GPT generation |
| `gpt-5.5-think-deeper` | `Gpt_5_5_Reasoning` | |
| `gpt-5.6-think-deeper` | `Gpt_5_6_Reasoning` | confirmed live 2026-08-06; "GPT-5.6 Sol Think deeper" in the web client's model selector (hypotheses §63 F179) |
| `gpt-5.6` / `gpt-5.6-quick` | `Gpt_5_6_Chat` | "GPT-5.6 Sol Quick response" in the web client's model selector (hypotheses §63 F179). Live on the **included** scenario since 2026-09-24 — it was entitlement-gated before that (§18), which §12.15 misread as dead |
| `gpt-6-think-deeper` | `Gpt_6_Reasoning` **+ paid scenario** | GPT-6 Think deeper. Previously reachable ONLY under `scenario=OfficeWebPaidCopilot` (BotConnection apology on included), dead with the tool agent, and **not** separately metered; no chat variant (`Gpt_6_Chat` is rejected). **2026-12-15 observation (hypotheses §72):** on a premium account it served `DeepLeo` on both scenarios and over StreamHub `officeweb`, with and without the tool agent, self-IDed as `GPT 5.5` with a `2024-06` cutoff (5/6; `2025-08` 1/6), and answered `unknown` to May 2025+ events on both scenarios; a non-premium account is still refused (`PremiumModelUnavailableForLicense`). Kept in `PAID_SCENARIO_TONES` and `AGENTLESS_TOOL_TONES` with `relay_batch` in case upstream restores GPT-6 (§22, #41) |
| `gpt-6-sol` | `Gpt_6_Sol_Reasoning` | "GPT 6.0 Sol" in the web client (not called Think Deeper). Self-IDs as the GPT-6 reasoning model (on 2026-12-15: "Microsoft Copilot (version not disclosed); 2025-12" on both scenarios). On a premium account it isn't gated: the included scenario serves it. A non-premium account is refused it by licence (`PremiumModelUnavailableForLicense`, hypotheses §49 F146), where it served on 2026-10-07 (§29). Takes the tool agent only on a **premium** account (non-premium: a dead route in October, a licence refusal since November); agent-less it has a sandbox of its own. Default framing `relay_batch` on both paths (hypotheses §23, §28, #23). `Gpt_6_Sol_Chat` is accepted and unmapped: on 2026-12-15 it gave `2025-12` on both scenarios on a premium account (previously `2024-06` on included and GPT-6 reasoning on paid / StreamHub `officeweb`, hypotheses §63 F179, F180, §72), and a non-premium account is refused it (`PremiumModelUnavailableForLicense`) |
| `gpt-6.1-sol` | `Gpt_61_Sol_Reasoning` | "GPT-6.1 Sol" in the web client. Self-IDs as the GPT-6 reasoning model (2026-12-15: `2025-12` on both scenarios). Serves on the included scenario on a premium account (a non-premium account is refused it by licence, `PremiumModelUnavailableForLicense`, hypotheses §49 F146); the paid scenario serves it too but spends the `GPT61Sol*` budget (40/day, 75/week; confirmed 6/6 paid vs 0/6 included on 2026-12-15, §72 F209), so the proxy stays on the included one. On a premium account on 2026-11-28 a StreamHub `officeweb` turn spent the budget too and an included-scenario turn still didn't, and the included scenario's reply named the GPT-5 chat model (hypotheses §66 F188). Not in the web client's model selector since 2026-11-25 (§66 F185). Like `gpt-6-sol`, it serves with the tool agent attached only on a **premium** account (non-premium: a dead route in October, a licence refusal since November), and agent-less it has the same kind of sandbox, though unlike `gpt-6-sol` it stays out of it under the user-voice framings (hypotheses §29). Default framing `relay_batch` on both paths (hypotheses §27). Every sibling (`Gpt_61_Sol`, `Gpt_61_Sol_Chat`, `Gpt_61_Reasoning`, `Gpt_61_Chat`, `Gpt_61`) is rejected |
| `gpt-6.2` | `Gpt_62_Chat` **+ paid scenario** | "GPT-6.2" in the web client's model selector (2026-12-11 and 2026-12-14). On a premium account on 2026-12-14 it served on Chathub's included and paid scenarios and over StreamHub's `officeweb`, agent-less on each and with the tool agent attached on both Chathub scenarios. On the paid scenario and under `officeweb` it self-IDed as GPT-6.2 with an April 2026 cutoff and knew events through March 2026; on the included one it self-IDed as the GPT-5 chat model with a June 2024 cutoff and, like `Gpt_5_5_Chat` there, did not know May 2025+ events. So the tone is in `PAID_SCENARIO_TONES`. A non-premium account is refused it on every route, with the agent too (`PremiumModelUnavailableForLicense`). On a premium account no route's turn lowered a metering key, and no map has a key for the tone. It sent no chain of thought (Chathub's paid scenario and StreamHub, agent-less), nor in the 298 turns of the framing sweep, with the agent. 3 of those 298 turns (and 1 of 3 agent-less logic-puzzle turns on 2026-12-15, §72 F208) ended `Success` with EarlyProgress's message, no answer and `turnState: Failed`; with the agent the empty-reply retry got the answer each time, while without the agent the proxy answers that turn with a 502 `scenario_not_served` (hypotheses §71 F205, H71c, #215). Default framing `relay_batch`: with the agent, on a premium account and the paid scenario, 20/20 bench tasks at 2.15 turns per task against `relay`'s 2.65, and 10/10 real-pi runs at 3.0 turns per run against 5.1; the `<system>`-tagged framings gave up on 25 of 50 bench tasks (hypotheses §71) |
| `gpt-6.2-sol` | `Gpt_62_Sol_Reasoning` **+ paid scenario** | "GPT-6.2 Sol" in the web client (since 2026-11-17; picking it sends this tone and no other model field). Routed on the **paid scenario** (`PAID_SCENARIO_TONES`) since 2026-12-15 (hypotheses §72): on `OfficeWebPaidCopilot` and StreamHub `officeweb` it reports cutoff `2026-06` (3/3), knows events through May 2026 without Bing, emits two-message streamed reasoning commentary, and works with the tool agent keeping `2026-06`; on `OfficeWebIncludedCopilot` it downgrades to a `2025-12` one-message model. On a premium account every turn lowers `GPT62SolQueryDaily` and `GPT62SolQueryWeekly` by 1 on both scenarios and StreamHub (§66 F186, §72 F209: 12/12 turns), so the included scenario saved no budget; a non-premium account is refused it on the included scenario with or without the agent (`PremiumModelUnavailableForLicense`), and the paid scenario serves a non-premium account no model (§61 F171). In the web client's model selector (`RefreshNavPane`) since 2026-11-25 (§66 F185). Default framing `relay_batch`, unbenched (hypotheses §45) |
| `gpt-6.2-astra` | `Gpt_62_Astra_Reasoning` **+ paid scenario** | "GPT-6.2 Astra" in the web client, marked "Uses credits": its StreamHub turns reported a `billing_info` charge to the user's Copilot credits (`PremiumModelsInM365Chat`, `creditInUse`) on Nov 17–18, and none on Nov 20 (hypotheses §49 F143). Routed on the **paid scenario** (`PAID_SCENARIO_TONES`) since 2026-12-15 (hypotheses §72): on `OfficeWebPaidCopilot` and StreamHub `officeweb` it reports cutoff `2026-05` (3/3), knows events through March 2026 without Bing, emits two-message streamed reasoning commentary with the deepest manual deductions among non-solving models on the 8-house logic puzzle, and works with the tool agent keeping `2026-05`; on `OfficeWebIncludedCopilot` it downgrades to a `2025-12` one-message model. Lowers no metering key on either scenario on a premium account; a non-premium account is refused it on the included scenario with or without the agent (`PremiumModelUnavailableForLicense`), and the paid scenario serves a non-premium account no model (§61 F171). The near misses `Gpt_61_Astra_Reasoning`, `Gpt_62_Luna_Reasoning` and `Gpt_63_Astra_Reasoning` were rejected on 2026-11-17 (hypotheses §45); `Gpt_63_Astra_Reasoning` served on 2026-12-14 (next row) |
| `gpt-6.3-astra` | `Gpt_63_Astra_Reasoning` **+ paid scenario** | StreamHub's validator rejected the tone on 2026-11-17 (hypotheses §45 F121); on 2026-12-14 it served a premium account on Chathub's included and paid scenarios and over StreamHub's `officeweb`, agent-less on each and with the tool agent attached on both Chathub scenarios, and self-IDed as the GPT-6 reasoning model with a 2025-12 cutoff (confirmed on both scenarios on 2026-12-15, §72). A non-premium account is refused it on both scenarios, with the agent too (`PremiumModelUnavailableForLicense`). On that premium account no route's turn lowered a metering key, and its maps have no `GPT63AstraQuery*` key; a non-premium account's map has both at 0. On 2026-12-15 the web client's model selector listed it as "GPT-6.3 Astra" for an account billed in Copilot credits (`usageBasedBillingEnabled`, "This advanced model uses credits to run"), with `thinkingLevels` low … max (default medium); that account's maps had the keys at 0 and its turns were served. The thinking level works: at `max` it reasoned 87–101 s over StreamHub and 94–98 s on the paid scenario and solved a counting problem, at the default 60–69 s and didn't. On the included scenario it answered the same problem in about 5 s without working it out, at every level, so the tone is in `PAID_SCENARIO_TONES` (hypotheses §73). On a premium account not billed in credits (2026-12-16; no `UsageBasedBilling`, no `GPT63AstraQuery*` keys, no selector item) it answered that problem in 4–10 s without working it out on every route, the paid scenario and `officeweb` included, at `low`, the default and `max`, while serving everything else (§73 F221): the model that reasons came only to the account billed in credits. One turn read 2.6M characters (1,009,188 o200k tokens), but a conversation kept no more than the other GPT-6.x tones do (§73). It sent no chain of thought (Chathub's included scenario with the agent and without it, StreamHub without it). Default framing `relay_batch`: with the agent, on that account and the included scenario, 20/20 bench tasks at 2.10 turns per task against `relay`'s 2.85, and 10/10 real-pi runs (hypotheses §70). Unmapped sibling `Gpt_63_Supernova_Reasoning` has the same licence, agent, and metering profile (`2025-12` on both scenarios and StreamHub on a premium account, §71 H71a, §72 F209) |
| `gpt-6-astra` | `Gpt_6_Astra_Reasoning` **+ paid scenario** | GPT-6 Astra, also billed to Copilot credits. Gated on the paid scenario (`PAID_SCENARIO_TONES`): returns the BotConnection apology on `OfficeWebIncludedCopilot` (3/3 on 2026-12-15) and serves `DeepLeo` on `OfficeWebPaidCopilot` (with or without the tool agent on a premium account; lowers no metering key) and over StreamHub (F121, §72). On 2026-12-15 it ranked #2 among 17 tested tones (strongest non-Claude tone) on the 8-house logic puzzle (3/3 exact solves, median 234.9 s; `2025-12` cutoff verified through Nov 2025, §72 F208). A non-premium account is refused it (`PremiumModelUnavailableForLicense`). The web client's picker replaced it with GPT-6.2 Astra on 2026-11-17; the tone still serves (hypotheses §45, §72) |
| `gpt-5.4` / `gpt-5.4-think-deeper` | `Gpt_5_4_Reasoning` | |
| `gpt-5.4-quick` | `Gpt_5_4_Chat` | was `Gpt_5_4_Quick` (retired) |
| `gpt-5.3` / `gpt-5.3-quick` | `Gpt_5_3_Chat` | was `Gpt_5_3_Quick` (retired) |
| `gpt-5.3-think-deeper` | `Gpt_5_3_Reasoning` | |
| `gpt-5.2` / `gpt-5.2-quick` | `Gpt_5_2_Chat` | was `Gpt_5_2_Quick` (retired) |
| `gpt-5.2-think-deeper` | `Gpt_5_2_Reasoning` | |
| `mai-flash` / `mai-auto` | `Mai_Auto` | "MAI Flash" (`Microsoft`) in the web client's model selector on accounts where it has rolled out (Dec 2026). Serves on the included scenario, with or without the tool agent, emits `ChainOfThoughtSummary` on both transports, and has a March 2026 knowledge cutoff (verified against Feb 2026 events without Bing). On accounts whose selector does not list it, the validator still accepts the tone and serves the account/scenario's GPT fallback (2024-06 included, 2025-12 paid). No metering key exists for it; Chathub turns spend `TotalTurnUsageDaily` on a non-premium account and StreamHub `OfficeWebIncludedCopilot` turns spend 0. Agent-less it has a remote Code Interpreter sandbox (hitting `ComputerUseLimiter` on non-premium container limits); attaching the tool agent removes the sandbox (`relay_batch`: 10/10 with agent vs 5/10 `honest`, p = 0.033; 15/20 bench + 6/10 pi agent-less vs 0/50 for `<system>`-tagged framings). Default framing `relay_batch`. `Mai_Pro` and `Mai_Flash` are also accepted by the validator and remain unmapped (served GPT-5 included / GPT-5.6 paid on 2026-12-15; hypotheses §76) |

Mapping lives in `MODEL_TONES` (`copilot.ts`). `*_Reasoning` tones take 10–30s.

**The `*_Quick` tones are retired; the `*_Chat` tones replaced them** (2026-09-28, `tone-probe` n=3, hypotheses §19). `Gpt_Quick` and `Gpt_5_{2,3,4}_Quick` now fail validation exactly like the invalid-tone control, while `Gpt_5_{2,3,4}_Chat` serve (`DeepLeo`), so every generation from 5.2 to 5.6 is a `*_Chat` + `*_Reasoning` pair. The unversioned tones went too: `Gpt_Chat` and `Gpt_Reasoning` are also rejected, so the generic `quick` / `think-deeper` IDs pin to GPT-5.5. All the `-quick` model IDs are kept as aliases, so client configs don't change. Don't map a `*_Quick` tone.

**The server validates `tone` — and there are THREE outcomes, not two** (Aug 6 2026, §12.15). Probe a candidate tone agent-less and read `contentOrigin`:

| Outcome | Signal | Meaning |
|---|---|---|
| **Live** | content + `contentOrigin: "DeepLeo"`, seconds-to-30s | real, registered, serving — safe to map |
| **Rejected** | `type:3` error `Failed to invoke 'Chat'`, ~250-300ms | no such tone |
| **Registered but dead** | canned *"Sorry, I wasn't able to respond to that"* + `contentOrigin: "BotConnection"`, ~1.6s | route exists, serves nothing |

That third state is the trap: **"didn't error" is not sufficient to conclude a tone works.** Require `DeepLeo` before mapping anything — a `BotConnection` reply in ~1.6s looks like a *fast* model, so neither "did it error?" nor a latency check catches it. `Claude_Opus` on the included scenario was the state's standing example until October 2026; a premium account now gets Opus 4.8 there (hypotheses §36), and a non-premium one a licence refusal, `ClaudeUnavailableForLicense` (§72 F209).

**But read "registered but dead" as a reading of one connection, not a verdict on the tone** — the state is frequently just an entitlement you haven't varied yet, and it can come good later. `Gpt_5_6_Chat` was the case study for the trap from August 2026 until it stopped being one: it deflected on `OfficeWebIncludedCopilot` while serving normally on `OfficeWebPaidCopilot` the entire time, and as of 2026-09-24 it serves on both. So it was never dead — first mis-scoped (the same shape as F23's "Opus is a dead tone": a variable held fixed without anyone noticing it was a variable), then un-gated. Before recording a tone as dead, probe it on **both** scenarios; before leaving it recorded that way, re-probe it. `scripts/tone-probe.mjs` pairs the entitlement-sensitive cells for exactly this reason.

The GPT-6 rollout is a useful contrast on exactly this axis: `Gpt_6_Reasoning` is live (under the paid scenario), while `Gpt_6_Chat` is **rejected** — a validator error, not the BotConnection deflection `Gpt_5_6_Chat` used to give. Only one of those two survives a "did it error?" check, and for those two the distinction predicted what happened next: the deflecting tone was gated and later served on both scenarios, while the rejected one was still rejected on 2026-11-20 (hypotheses §49 F143). A `BotConnection` route is worth re-probing, and so is a validator error: `Gpt_63_Astra_Reasoning` was rejected on 2026-11-17 and served on 2026-12-14 (hypotheses §70).

Rejected on test: `Anthropic_Claude`, `Claude_Haiku`, `Claude_3_7_Sonnet`, `Gpt_6_Chat`, and (since 2026-09-28) `Gpt_Quick`, `Gpt_Chat`, `Gpt_Reasoning`, `Gpt_5_{2,3,4}_Quick`; over StreamHub (an `error` item, `InvalidRequest` / `InvalidNote`), `Gpt_61_Astra_Reasoning`, `Gpt_62_Luna_Reasoning` and `Gpt_63_Astra_Reasoning` (2026-11-17; it served a premium account on 2026-12-14, hypotheses §70 F196). Accepted-but-NOT-Claude: `Claude_Reasoning` (self-IDs as GPT-5 — don't use). New tones still appear by pattern (`Gpt_5_N_{Chat,Reasoning}`, `Claude_*`).

**`Claude_Fable` is a fourth shape: accepted, answers — and answers as something else.** It exists in the real web client's tone list (§12.6), it is accepted here, and it returns content. But it self-identifies as **GPT-5, not Fable**, so "it replied" once again proves only that *a* model answered. Best current reading: the Fable route is gated on the **Frontier program**, and an unentitled account is quietly served the house model instead of being rejected — the entitlement gate degrades silently where the tone validator would have errored. Unlike Opus, no scenario string is known to open it; program membership is not a query parameter. It is therefore deliberately **absent from `MODEL_TONES`** — mapping it would ship a model ID that lies about which model answers — and lives only in `scripts/tone-probe.mjs`, where a self-ID check can catch the day that changes.

**Resolved 2026-11-18 (hypotheses §45 F122): it serves Fable now, and is mapped as `claude-fable`.** Over StreamHub on 2026-11-11 it self-identified as "Claude Fable 5.1". By 2026-11-18 self-ID named no model on any route (the house persona now declines to), so the evidence is indirect: it reported a June 2026 training cutoff on both transports where `Gpt_5_5_Chat` reports June 2024, and its StreamHub turns were charged to Copilot credits, as the web client's "Fable 5.1 — Uses credits" entry says. It serves on the included scenario.

### Entitlement: `scenario` (and its `licenseType`) gate which models will serve

The WS query carries `scenario` and `licenseType`. We sent `OfficeWebIncludedCopilot` + `Starter` unconditionally, which silently capped the model list:

| `scenario` | `licenseType` | Serves |
|---|---|---|
| `OfficeWebIncludedCopilot` | `Starter` | everything in the table above **except** `Claude_Opus` and `Gpt_6_Astra_Reasoning` (and previously `Gpt_6_Reasoning`, which on 2026-12-15 served `GPT 5.5` `2024-06` on both scenarios, §72); `Claude_Sonnet` and `Claude_Sonnet_5` are both **Sonnet 4.6**; `Gpt_62_Sol_Reasoning` and `Gpt_62_Astra_Reasoning` downgrade to a `2025-12` model, and `Gpt_62_Chat` downgrades to a `2024-06` model. Exception: on a premium account `Claude_Opus` serves **Opus 4.8** here, with the tool agent or without it (until October 2026 it was **Opus 4.5**, with the agent only). A non-premium account is refused every Claude and GPT-6.x tone here (below) |
| `OfficeWebPaidCopilot` | `Premium` | the same, **plus `Claude_Opus` and `Gpt_6_Astra_Reasoning`** — and `Claude_Sonnet` becomes **Sonnet 5.6** or **Sonnet 5.5**, by account (§80 F246), `Claude_Sonnet_5` **Sonnet 5**, `Claude_Opus` **Opus 5.5**, `Gpt_62_Chat` serves **GPT-6.2 (`2026-04`)** (§71), `Gpt_62_Astra_Reasoning` serves its **`2026-05`** model, and `Gpt_62_Sol_Reasoning` serves its **`2026-06`** model (2026-12-15, hypotheses §72) |

**A scenario can change which model a tone IS, not only whether it serves.** `Claude_Sonnet` is live on both scenarios, so a liveness probe (`contentOrigin: "DeepLeo"`) reads the same on each — only a self-ID prompt shows that the included route is Sonnet 4.6 and the paid one Sonnet 5.6 or 5.5, by account (§80 F246; Sonnet 5 until 2026-10-06; tone-probe ×3, 2026-09-28; tone-probe + agent-tone-probe, 2026-10-06, hypotheses §26). The tone table alone is therefore not enough to route: `claude-sonnet-5.6` and `claude-sonnet-5.5` differ from `claude-sonnet` only in their scenario, which is why routing is derived from the **model ID** (`getScenarioForModel`, via `PAID_SCENARIO_MODELS`), not the tone. `Claude_Sonnet_5` has the same split (Sonnet 4.6 included, Sonnet 5 paid), but since nothing maps it for 4.6 it simply sits in `PAID_SCENARIO_TONES`. `Claude_Opus` is the mirror image: a paid tone whose included route is a different model (Opus 4.8, premium accounts only), so `claude-opus-4.8` (and the legacy `claude-opus-4.5`) opts back into the included scenario (`INCLUDED_SCENARIO_MODELS`). `Gpt_62_Chat` (`2024-06` included vs GPT-6.2 `2026-04` paid, §71), `Gpt_62_Sol_Reasoning` (`2025-12` included vs `2026-06` paid, §72), and `Gpt_62_Astra_Reasoning` (`2025-12` included vs `2026-05` paid, §72) split by scenario the same way, and sit in `PAID_SCENARIO_TONES` because nothing maps their downgraded included routes.

**A tone's paid route can also be swapped for a newer model under the same name.** On 2026-10-06 `Claude_Sonnet` @ paid started answering as Sonnet 5.5 and Sonnet 5 moved to a new tone, `Claude_Sonnet_5`. Nothing on the wire announced it; the self-ID did, and so did a new pair of `metering` keys (below). So `claude-sonnet-5` now maps to `Claude_Sonnet_5`, and a pinned model ID is only as stable as the tone it maps to — re-run the self-ID probes when a new budget key appears, and when the selector's title for a tone changes. The second swap, Sonnet 5.5 to 5.6 on 2026-12-22, brought no new key: the title showed it, and `scripts/chathub-tones.mjs` reads the titles without a turn (hypotheses §80 F246). It wasn't every account's either.

Two things worth separating, because conflating them wastes probes:

- **`scenario` is the lever.** Flipping it to `OfficeWebPaidCopilot` is what made `Claude_Opus` serve a real answer instead of the canned BotConnection apology. This also rewrites the old F23 reading of "Opus is a dead tone, 0/3": that measurement was taken on the included scenario, where the observation was correct and the conclusion wasn't. (On a premium account the included scenario has served a different model there since October 2026, Opus 4.8: hypotheses §36.)
- **`licenseType` is not.** `Premium` is simply the value the paid scenario travels with; setting `licenseType` alone does **not** grant access to different models. We send the pair for coherence with the real client, not because both halves do work.

This is an entitlement, not a bypass: the account has to actually hold the paid/premium access. On 2026-10-01 the paid scenario refused a seat that doesn't outright: the final item carried `result.value: "ForbiddenRequest"`, `errorCode: "InvalidCopilotLicense"`, and a BotConnection reply *"It looks like you don't have a valid licence. To get access, please check with your administrator…"* (~2.5 s). It was about the account, not the tone: `Gpt_5_6_Chat`, `Claude_Sonnet` and `Claude_Opus` were all refused this way (6/6 across two runs, agent attached; hypotheses §22 F46), and `Gpt_5_6_Chat` serves on the same account under the included scenario. One exception: with the agent attached, `Gpt_6_Reasoning` returned its dead-route `InternalError` instead (2/2), so an `InternalError` on the paid scenario didn't prove the account was licensed. The licence refusal is a different wire state from the dead route's `InternalError` + "Sorry, I wasn't able to respond to that". The proxy has no handling for it yet. A non-premium seat was refused the same way under `officeweb`, StreamHub's scenario, on either transport (Nov 20, hypotheses §49 F145). **M365 no longer sends `InvalidCopilotLicense` under either scenario** (2026-11-23, agent-less, hypotheses §61 F170, F171). It came again on the paid scenario in December 2026, for `Magic` and `Mai_Auto` (hypotheses §70 F196, §76 F224) and for `Grok_Auto` (below). A Claude or GPT-6.x tone gets its own model refusal, `ClaudeUnavailableForLicense` or `PremiumModelUnavailableForLicense` (below), the same as on the included scenario; on the paid scenario that covers every tone the proxy routes there. A tone without that gate (`Gpt_5_5_Chat`, `Gpt_5_6_Chat`, `magic`) gets a turn that ends `Success` with no text and no `errorCode` (§13).

**A non-premium seat is also refused by model.** On the included scenario, the one it can use, a non-premium account is refused the Claude tones (`Claude_Auto`, `Claude_Sonnet`, `Claude_Sonnet_5`, `Claude_Reasoning`, `Claude_Opus`, `Claude_Fable`, §62/§72, and, over Chathub without the agent on 2026-12-23, `Claude_Sonnet_Reasoning`, #237) with `result.value: "ForbiddenRequest"`, `errorCode: "ClaudeUnavailableForLicense"` ("Claude isn't available with your current license. Choose another model and try again.") and the GPT-6.x tones (`Gpt_6_Reasoning`, `Gpt_6_Sol_Reasoning`, `Gpt_6_Sol_Chat`, `Gpt_61_Sol_Reasoning`, `Gpt_62_Sol_Reasoning`, `Gpt_62_Astra_Reasoning`, `Gpt_6_Astra_Reasoning`, `Gpt_62_Chat`, `Gpt_63_Astra_Reasoning`, and `Gpt_63_Supernova_Reasoning`, hypotheses §70–§72) with `PremiumModelUnavailableForLicense` ("This model requires a Premium license…"), in 0.5–3.5 s, on both transports, agent-less or with the tool agent. On Chathub the refusal is only in the final `result`; StreamHub ends the turn at a `request_end` carrying it (§13). That leaves `magic`/`Magic`, `Chat`, `Reasoning`, `Mai_Auto` (on rolled-out accounts, §76), and the GPT-5.5 and GPT-5.6 tones (§72 F209). The refusals were recorded on another tenant on 2026-11-03 (open PR #99), on a non-premium account on 2026-11-06, and on 2026-11-20 on every non-premium account probed (hypotheses §49 F146). The proxy has no handling for them either: on Chathub it reads the turn as empty, re-sends "Please continue." twice and answers 502.

**The gate is not a budget.** Opus is both entitlement-gated *and* metered by priority access (below), and while it was the only paid-scenario tone those two properties were indistinguishable — it was easy to read "paid scenario" as shorthand for "scarce". `Gpt_6_Reasoning` separates them: same gate, no priority-access allowance, throttled by the ordinary per-conversation cap and thread-rate governor like everything else. Sonnet 5 (`Claude_Sonnet_5`) is the same, and the paid Sonnet (`Claude_Sonnet` @ paid, 5.6 or 5.5 by account) is metered like Opus. So membership of `PAID_SCENARIO_TONES` says what a tone needs to *reach* a model and nothing about what it costs once it does. Downstream code should not infer one from the other — the metered models are listed on their own (`meteredBudgetOf`), the priority-access detector keys on `OutOfCredits` (so it simply never fires for GPT-6), and the framing default is decided per model (`defaultFramingForModel`). Opus and GPT-6 both end up on user-voice relays, for unrelated reasons: on Opus the `<system>`-tagged framings trip the jailbreak classifier and its budget counts turns, hence `relay_batch` (hypotheses §24 F56, F60); GPT-6 runs agent-less, next to M365's code interpreter, hence a relay (§22 F47) — batched, as `relay_batch`, since it cut a third of its turns without sending it to that sandbox (§25 F61).

Implemented in `getScenarioForModel()` (`copilot.ts`), applied per-turn in `session.ts` from the **model ID** — paid when the resolved tone is in `PAID_SCENARIO_TONES` (Opus, Sonnet 5, GPT-6, GPT-6 Astra, GPT-6.2 Sol, GPT-6.2 Astra, `Claude_Auto`, GPT-6.2, GPT-6.3 Astra) or the ID is in `PAID_SCENARIO_MODELS` (the paid Sonnet, 5.6 or 5.5 by account: `claude-sonnet-5.6` and `claude-sonnet-5.5`, including unmapped `claude-sonnet-5.6…` / `claude-sonnet-5-6…` / `claude-sonnet-5.5…` / `claude-sonnet-5-5…` strings, `PAID_SONNET_PATTERN`), included when the ID is in `INCLUDED_SCENARIO_MODELS` (Opus 4.8, including unmapped `claude-opus-4-8…` strings and the legacy `claude-opus-4-5…` ones) — so a request routes itself and no caller has to know the rule. `getScenarioForTone()` remains for tone-only callers. Override with `M365_SCENARIO` / `M365_LICENSE_TYPE` (independent, for a tenant whose entitlement is named differently).

### Claude Sonnet 5 arrives with its own tools — and reads our framing as an injection

Under the paid scenario `Claude_Sonnet_5` is Sonnet 5 (and, until 2026-10-06, so was `Claude_Sonnet`), and it comes with a **real function-calling toolset of its own**: `bash_tool`, `create_file`, `str_replace`, `view` (it names them in its reasoning), running in a **remote sandbox** — cwd `/home/claude`, uploads `/mnt/user-data/uploads`, outputs `/mnt/user-data/outputs` (shared back as Teams artifact links). On the wire they are `Progress` frames (§6). Nothing the client sends turns them off: `pwd` ran natively → `/home/claude` with the proxy's optionsSets, with **no** optionsSets, and with no plugins and minimal variants; with `Progress` undeclared the frames vanish but the answer is still `/home/claude` — `scripts/sonnet5-native-tools-probe.mjs`, n=1 per cell, hypotheses §21 F36. Sonnet 4.6 has no such toolset; its sandbox is the M365 code interpreter (§ below). **The tool agent does remove it** (premium only, where the agent route serves Claude): 0 sandbox frames in 51 Sonnet 5 agent turns, against 6 of 20 tasks agent-less — but the agent's enterprise fetch tools then sit in its context, and it refuses the harness instead (10/20 vs 19/20; hypotheses §30). **Sonnet 5.5 has it too:** the same probe with `TONE=Claude_Sonnet` ran `pwd` natively → `/home/claude` (2026-10-06, n=1, hypotheses §26).

So a Sonnet 5 tool turn has two execution paths, and the wrong one looks right: the model inspects its own empty sandbox and reports, truthfully, that the task's files don't exist — or creates the file there and hands back a Teams link. What decides which path it takes is how our framing is **labelled**: a `<system>` block inside the user turn reads to Sonnet 5 as a forged system prompt, and its chain-of-thought summary says so ("an embedded "system" block… a prompt injection attempt I should disregard"). The same framing text relabelled `<harness_instructions>` stopped being flagged. The shipped default for Sonnet 5 is the `relay` framing — a user-voice note asking it to guide the user through their own terminal one command at a time, which also names the sandbox as the wrong machine (27/30 on the bench from 5/30; 5/5 through real pi). Sonnet 4.6 shows the same reflex more weakly; it defaults to `relay_batch` (hypotheses §25). Sonnet 5.5 inherits Sonnet 5's `relay`, unbenched (§26). Measurements and the failed alternatives: hypotheses §21; the prompting lesson: prompt-engineering.md.

### GPT-6 Sol: a sandbox of its own on the agent-less path

`Gpt_6_Sol_Reasoning` agent-less (every non-premium account in October, see the agent notes below) runs commands in a remote sandbox by itself: `Progress` frames "Coding and executing" whose `hiddenText` is the command (`bash -lc find /mnt/data /home/oai -name check.py …`, `bash -lc pwd; ls -la; cat calc.py …`), and files it makes come back as Teams `asyncgw` links. It is not (only) the code interpreter the proxy enables: with `M365_NO_CODE_INTERPRETER=1` and no `cwc_code_interpreter*` optionsSets on the wire it ran there just the same (20/28 turns, 0/20 solved). Most of these turns carry **no** `contentOrigin: CodeGenerator`, so look for the Progress frames, not that origin. With the tool agent attached (premium) it never ran there (0/132 turns). Every framing but `relay` sent it to the sandbox; relay kept it out almost entirely (hypotheses §23 F50/F51). Its batching variant `relay_batch` is the shipped default on both paths: it goes there no more often than relay (13 vs 15 turns in 40 tasks each, 2026-10-07, hypotheses §28 F71). The rate of these turns drifts with the service: 2 per 20 relay tasks on 2026-10-05, 15 per 40 two days later, most of them a look around (`bash -lc pwd`, `bash -lc true`) before the model writes the fence, and none cost a task.

### Opus (and the paid Sonnet) priority access is a separate, much smaller budget

Opus is metered by a **priority-access** allowance that has nothing to do with the ~600-message per-conversation cap or the thread-rate throttle: **40 turns a day and 75 a week**, per account, one per M365 turn whatever its size (Opus 5.5 on the paid scenario only; Opus 4.8 on the included scenario isn't metered). When it runs out, M365 does not throttle or disengage — it ends the turn with a refusal, verbatim:

> You've used your available priority access to the Opus model for today. You can choose another available model or wait until tomorrow to use the Opus model again.

and, once the weekly allowance is gone:

> You've used your available priority access to the Opus model for the week. You can choose another available model or wait until Monday to use the Opus model again.

**Both reset at midnight UTC** (the weekly one on Monday). The hazard is the shape, not the limit. **The refusal is not streamed:** no delta and no content update arrive; the text exists only as a `BotConnection` message inside the final `type:2` item, and as `result.message` next to `result.value: "OutOfCredits"`. A client that builds the answer from the streamed updates (as `session.ts` does) sees an *empty* turn — and the proxy used to treat it as one: two "Please continue." retries (each another refused turn), then a 502 "empty response" (hypotheses §24 F59). A client that reads the final item sees a refusal dressed as the model's answer. Either way, every generic guard misreads it — the same failure class as the image-quota text (§14 H14.4). Refused turns cost no allowance.

**It is flagged on the wire, and the allowance is visible** (service `1.0.0356x`, 2026-10-02/04, hypotheses §24 F55). The refusal turn's final item carries `result: {value: "OutOfCredits", message: "<the refusal text>", creditScenario: "TotalTurn"}`, and the reply comes from `contentOrigin: "BotConnection"`. Every turn on the **paid scenario** — any tone, Sonnet 5 included — also carries a `metering` map inside `throttling`:

```json
"throttling": { "maxNumUserMessagesInConversation": 600, "numUserMessagesInConversation": 1, …,
  "metering": { "ClaudeOpusQuery75": {"remainingAllowance": 0}, "ClaudeOpusQueryDaily": {"remainingAllowance": 40},
                "ClaudeOpusQuery": {"remainingAllowance": 100}, "ClaudeOpusQueryDev": {"remainingAllowance": 5},
                "ClaudeOpusQueryHourlyDev": {"remainingAllowance": 2}, "ClaudeOpusQueryWeeklyWord": {"remainingAllowance": 75},
                "ClaudeOpusQueryDailyWord": {"remainingAllowance": 40}, "DeepResearch": {"remainingAllowance": 100}, … } }
```

`scripts/metering.mjs` reads the map with one such turn, agent-less, on `Grok_Auto` (`METERING_ROUTE`), and prints it: the budgets in `METERED_BUDGETS` that the map has as a table, every other key as a list. No model answers that turn (2026-12-22, hypotheses §78 F237): on a premium account it ended `InvalidRequest` / `InputTokenLimitExceeded`, on a non-premium one `ForbiddenRequest` / `InvalidCopilotLicense`, each from `contentOrigin: "BotConnection"` in about 2 s, with the whole map in the final item. It lowered no key, 109 times of 109 on a premium account and 3 of 3 on a non-premium one, whose map has `TotalTurnUsageDaily` too. The account's throttle counts it like any other turn (§7): with `M365_AVOID_THROTTLING=1` the script waits for the turn budget first, and sends no turn and exits 75 when that would take longer than 15 minutes (`M365_BUDGET_MAX_WAIT_MIN`), and with `M365_DEBUG=1` it writes its turn to the debug log, where the turn budget of a proxy on the account counts it. A `Magic` turn lowered none either (hypotheses §65 F184), and on a premium account a model answered it. A premium account's map has fewer keys: 26 against a non-premium account's 61 on 2026-12-22 (49 on 2026-11-28, hypotheses §65 F184), all of them Claude, GPT-6.1 Sol or GPT-6.2 Sol keys except `DeepResearch`. After the map the script asks the model contracts of the agents of Word, Excel and PowerPoint (§15), which costs no turn, and prints what each answers about its picker's entries and about one model of each other allowance whose model ID is known; with `--contracts-only` it sends no turn at all. It deletes the chat that its turn leaves in the user's history (§8).

Each Opus turn on the paid scenario (agent or not) lowers `ClaudeOpusQuery75` and `ClaudeOpusQueryDaily` by exactly 1, read after the turn; Sonnet 5 turns lower neither. `ClaudeOpusQuery75` is the weekly allowance, 75 turns from the Monday reset (it read 74 after the first turn of the week): the "for the week" refusal arrived when it reached 0. `ClaudeOpusQueryDaily` is 40 per UTC day. One per turn, whatever the prompt size, and `creditScenario: "TotalTurn"`: the budget counts **turns**, not tokens. **Included-scenario turns carry no `metering` at all** — including every Opus 4.5 turn and every Opus 4.8 turn (`claude-opus-4.8`, 0 of 271 turns, hypotheses §36 F90), which is why that model isn't metered. In November a premium account's included-scenario turns carry a map of 5 keys: `DeepResearch` and GPT-6.2 Sol's four (hypotheses §61 F167, §66 F186).

**The paid Sonnet has an allowance of its own** (2026-10-06, hypotheses §26 F64). When `Claude_Sonnet` @ paid became Sonnet 5.5 the map gained `ClaudeSonnet55QueryDaily` and `ClaudeSonnet55QueryWeekly`. They read 79 / 149 after the first Sonnet 5.5 turn of the day (a Tuesday, so the week had started a day earlier) and dropped by exactly 1 on each later Sonnet 5.5 turn, agent or not, including a follow-up turn in the same conversation; Sonnet 5 (`Claude_Sonnet_5`), GPT-6 Sol and GPT-5.5 turns lowered neither. So: **80 turns a day and 150 a week**, one per turn, separate from the Opus budget. Where the paid `Claude_Sonnet` is Sonnet 5.6, its turns lower the same two keys by 1 (§80 F246). **The weekly key resets at midnight UTC every day, not on Monday** (three resets running, 2026-10-06 to -08: it read 94 at 21:56Z on a Wednesday and 150 on the first paid turn after midnight; Opus's weekly key stayed at 0 over the same midnight; hypotheses §30), so with 80 a day the 150 never binds. Its refusal text hasn't been observed yet; the proxy assumes Opus's (`OutOfCredits`, midnight UTC; it would remember a weekly wall until Monday, which can't happen while the weekly key resets daily).

**GPT-6.1 Sol's allowance, `GPT61SolQueryDaily` (40) / `GPT61SolQueryWeekly` (75), is spent by `Gpt_61_Sol_Reasoning` on the paid scenario** (2026-10-06, hypotheses §27 F67). The tone turned up after §26 had found the keys with no tone to match. On a premium account each paid-scenario `Gpt_61_Sol_Reasoning` turn lowered the weekly key by exactly 1, agent or not (74 → 69 over five turns, daily 34 alongside), and included-scenario turns carry no `metering` at all and lowered nothing. On that date both scenarios self-IDed identically ("GPT-6 reasoning model"), and nothing else in the frames M365 sent differed. `gpt-6.1-sol` therefore routes on the included scenario, so it spends nothing. On 2026-11-28, on a premium account, an included-scenario turn still lowered nothing (its map had GPT-6.2 Sol's keys and none of GPT-6.1 Sol's), while a StreamHub `officeweb` turn and a paid-scenario turn each lowered both keys by 1 (hypotheses §66 F188): there the proxy's StreamHub `gpt-6.1-sol` turns spend the budget, and only a paid-scenario turn's map, read by `scripts/metering.mjs`, shows what is left. On 2026-10-06 that scenario also served non-premium accounts, and the paid one refused them with `InvalidCopilotLicense`; §5 says what each scenario does with such an account now. `M365_SCENARIO=OfficeWebPaidCopilot` would put it on the budget. `METERED_BUDGETS` lists the budget (since 2026-11-28), so `usage` (`x_m365_gpt61sol_*`) and `scripts/metering.mjs` report it; `meteredBudgetOf` maps no model to it.

**GPT-6.2 Sol's allowance, `GPT62SolQueryDaily` (40) / `GPT62SolQueryWeekly` (75), was spent on every route on a premium account, the included scenario's too** (2026-11-28, hypotheses §66 F186; re-confirmed 2026-12-15 at n=12 — 6 included and 6 paid turns — §72 F209, so `gpt-6.2-sol` now routes on the paid scenario for its `2026-06` model). The keys have been in the paid scenario's map since at least 2026-11-18 (§45 F121), and a premium account's included-scenario map has them too. One `Gpt_62_Sol_Reasoning` turn on each route, Chathub's included scenario, StreamHub's `officeweb` and Chathub's paid scenario, lowered both keys by exactly 1, read with `scripts/metering.mjs` after each turn (n=1 per route); the `…Word` keys didn't change. On Nov 28 the weekly key read 72 while the daily key read 40, so it wasn't reset at 00:00 UTC that day. Whether every account's turns are metered so is open (§66 H66a). `METERED_BUDGETS` lists the budget, so `usage` and `scripts/metering.mjs` report it; `meteredBudgetOf` maps no model to it, and an `OutOfCredits` on `gpt-6.2-sol` is remembered under the model ID, as for any model it doesn't map to a budget.

**GPT-6.3 Astra's keys, `GPT63AstraQueryDaily` / `GPT63AstraQueryWeekly`, read 0 in a non-premium account's map, and a premium account's maps don't have them** (2026-12-14, hypotheses §70 F196). That non-premium account is refused the model on both scenarios (`PremiumModelUnavailableForLicense`). On a premium account one `Gpt_63_Astra_Reasoning` turn on each route, Chathub's included scenario, StreamHub's `officeweb` and Chathub's paid scenario, left all 26 keys of the map unchanged, read with `scripts/metering.mjs` before and after each turn. No map of that account had an Astra key that day, and the `GPT62AstraQuery*` keys that a premium account's paid-scenario map carried on 2026-11-18 (§45 F121) weren't there either. `METERED_BUDGETS` lists GPT-6.3 Astra's keys, so `usage` and `scripts/metering.mjs` report them where a map has them; `meteredBudgetOf` maps no model to them.

**Turns over StreamHub spend these budgets without reporting them, except `Claude_Auto` turns** (2026-11-23, premium account, hypotheses §62 F173). A StreamHub turn carries no `metering` map, under `OfficeWebPaidCopilot` too (§13), so the allowances were read with a Chathub paid-scenario `Gpt_5_5_Chat` turn, which lowers none of them, before and after each StreamHub turn (`docs/experiments.md` E-METER repeats it with `scripts/metering.mjs`). Over StreamHub every `Claude_Opus` turn lowered both Opus keys by exactly 1, under the paid scenario (7 of 7) and under `officeweb` (1 of 1), and every `Claude_Sonnet` turn under the paid scenario lowered both Sonnet 5.5 keys (3 of 3). `Claude_Auto`, which self-IDs as Opus 5.5, lowered Opus's keys over Chathub's paid scenario (2 of 2, a one-word prompt included) and **no key over StreamHub** (0 of 10 probe turns under the paid scenario, 0 of 1 under `officeweb`, and 0 of 37 turns of a bench and real-pi runs through the proxy, §62 F176), with a charged `Claude_Opus` StreamHub turn before and after each of the first two. No StreamHub turn carried a `billing_info` item. So `claude-auto` routes to StreamHub's paid scenario (§5 table), and the proxy's budget handling leaves it out (`meteredBudgetOf`). The proxy can't read the allowances on StreamHub, so it can't tell when one is close to 0, and what a StreamHub turn gets once a budget is used up hasn't been observed.

**What the proxy does with it** (`priority-access.ts`, `handler.ts`): `priorityAccessExhaustionOf()` reads `OutOfCredits` / `result.message` (and still the text, in case a refusal ever streams), and the proxy returns **HTTP 429** with `code: "priority_access_exhausted"`, `param: "day"|"week"` and a `Retry-After` counted to the UTC reset. It remembers the exhaustion until that reset (`activePriorityAccessExhaustion`, per budget), so later requests on that budget get the 429 without an M365 turn. Each turn's allowances are surfaced as `usage.x_m365_opus_daily_remaining` / `x_m365_opus_weekly_remaining`, `usage.x_m365_sonnet55_daily_remaining` / `x_m365_sonnet55_weekly_remaining`, `usage.x_m365_gpt61sol_daily_remaining` / `x_m365_gpt61sol_weekly_remaining`, `usage.x_m365_gpt62sol_daily_remaining` / `x_m365_gpt62sol_weekly_remaining` and `usage.x_m365_gpt63astra_daily_remaining` / `x_m365_gpt63astra_weekly_remaining`, each when the turn's map has that budget's keys. The `…Word` keys in the same map are the allowances of Word's Copilot agent, which the responses of the `word` backend report (§15). With `M365_OPUS_FALLBACK_MODEL=claude-opus-4.8` (opt-in) the request is re-sent, whole, to that model in a fresh conversation instead of the 429, and later requests go straight there until the reset (issue #18). `M365_SONNET_FALLBACK_MODEL` does the same for the paid Sonnet, 5.6 or 5.5 by account (e.g. `claude-sonnet-5`, which is unmetered). A fallback that names a metered model is ignored.

On the **streaming** path HTTP 200 is committed before the turn even starts, so there is no status code left to set (except when the wall is already known: then the 429 comes before any stream). Two things cover it instead: `couldBePriorityAccessPrefix()` holds the head of the stream until it can no longer be a refusal (releasing within ~45 chars — one short delta on a normal turn), so the refusal is never forwarded as content; and the failure is then emitted as an in-stream `error` chunk carrying the same `type`/`code` plus `retry_after` in seconds. A streaming client can therefore distinguish a quota wall (back off until the reset) from a transient upstream blip (retry now) without string-matching the message.

Prompt size doesn't matter to this budget — it counts turns (above). So the proxy's old default for Opus, the lean `minimal` framing, saved no quota; the only lever is fewer turns per task. Both Opus models now default to `relay_batch` (hypotheses §24 F56, F60): on Opus 4.5 the `<system>`-tagged framings (`minimal`, `baseline`) tripped the jailbreak classifier on 20 of 60 bench tasks and the user-voice relays on none — each of those costs a dead turn plus a retry in a fresh conversation — and relay_batch, which asks for as much as fits in each block, took 2.30 turns per bench task against relay's 3.65.

> ⚠️ **The declarative agent overrides the tone and forces GPT-5.** This is the big one (June 2026, `scripts/tone-probe.mjs`): with **no agent**, `Claude_Sonnet` → real Claude; with the agent attached (`threadLevelGptId`, §10) the *same* tone silently routes to **GPT-5**. So a non-default tone (Claude, and the `*_Reasoning` tones) only takes effect on the **agent-less / plain-chat** path. With a heavy tool prompt a Claude tone + agent goes further and **Disengages persistently** (the `DeepLeo` reasoning pipeline meta-analyses the injected prompt instead of obeying it). Ruled out as causes: prompt wrapper, the `variants` flag list, conversation reuse — isolated cleanly to agent presence.
>
> **Consequence:** Claude (and other non-default tones) are usable for plain chat but **not** for tool calling via our emulation agent — tool requests get GPT regardless. The proxy therefore attaches the agent **only when the request carries tools** (`ModelSession.run(..., useAgent=hasTools)`), so plain chat reaches the model the tone selects. Getting Claude-grade *tool* use needs the native-action / MCP path (no declarative agent) — see `docs/hypotheses.md` §8.
>
> **Update, 2026-10-01: it depends on the account, and neither account shows the silent switch to GPT-5** (`scripts/agent-tone-probe.mjs`, hypotheses §22 F44, 🟡). On a **premium** account, with the agent attached, `Claude_Sonnet` self-IDs as Sonnet 4.6 on included (2/2) and Sonnet 5 on paid (1/1), and `Claude_Opus` as Opus (1/1), all agent-handled (`3PDeclarativeAgent`). Since 2026-10-06 the paid `Claude_Sonnet` answers as Sonnet 5.5 (3/3), and `Claude_Sonnet_5` serves too: Sonnet 4.6 on included (2/2), Sonnet 5 on paid (1 of 2; the other reply named only "Microsoft Enterprise Copilot") — hypotheses §26. On a **non-premium** account, `Claude_Sonnet` (and `Claude_Sonnet_5`) with the agent is a dead route (BotConnection apology, `result: InternalError`), so Claude tool requests must stay agent-less there. That path is also the one the benchmarks measured (§21). **`Gpt_6_Reasoning` has never served with the agent attached** (dead route on both accounts; agent-less it serves GPT-6, and its 24/30 bench ran agent-less). Because the proxy attached the agent to every non-Claude tool request, `gpt-6-think-deeper` tool calls failed with a 502 (F45). **Fixed (#41):** `toneUsesToolAgent()` now keeps GPT-6 tool requests agent-less too, and its default framing is `relay`. Under `baseline` it worked in M365's code interpreter instead (0/30 vs 30/30, F47).

> **Benched, 2026-10-07 (hypotheses §30):** on a premium account the agent route serves `Claude_Sonnet` and `Claude_Sonnet_5` with all three models behind them — Sonnet 4.6 (both tones @ included), Sonnet 5.5 (`Claude_Sonnet` @ paid) and Sonnet 5 (`Claude_Sonnet_5` @ paid) — and on every one of the three it removes the sandbox (0 of 390 agent tasks and pi runs; agent-less 59% of tasks over 17 framings): the agent path sends no code-interpreter optionsSets, and Sonnet 5's `bash_tool` goes too. They still stay agent-less (`AGENT_CLAUDE_TONES`, F75): Sonnet 5 refuses the harness under the agent, Sonnet 4.6 spends a turn more per real-pi run, Sonnet 5.5 gains nothing else. `Claude_Sonnet` and `Claude_Sonnet_5` @ included are one model (Sonnet 4.6) to the bench as well as to self-ID (F73).
>
> **GPT-6 Sol (2026-10-02, hypotheses §23 F49) splits the same way Claude does:** with the agent, `Gpt_6_Sol_Reasoning` serves GPT-6 on a premium account (4/4, both scenarios) and is the dead route (`InternalError`) on a non-premium one (2/2). Nothing on the access token says which kind of account it is, so the proxy learns it: the tone is in `PREMIUM_ONLY_AGENT_TONES`, its first tool request carries the agent, and an `InternalError` with no content marks the agent route dead for the process and re-sends the request agent-less in a fresh conversation (one ~3 s wasted turn per process on a non-premium account; `M365_FORCE_AGENT=0` skips it, `=1` disables the fallback). A premium account occasionally returns the identical `InternalError` mid-conversation as a transient (hypotheses §23 F52), so once the agent has answered for the tone (`noteAgentRouteAlive`) an `InternalError` is retried like on any other agent tone instead of switching the process agent-less.
>
> **GPT-6.1 Sol (2026-10-06, hypotheses §27) splits exactly like GPT-6 Sol:** with the agent, `Gpt_61_Sol_Reasoning` serves on a premium account (8/8 across both scenarios) and is the dead route on both non-premium accounts (3/3, included and paid); agent-less it serves on the included scenario everywhere. It is in `PREMIUM_ONLY_AGENT_TONES` too, and the learned fallback is per tone.
>
> **Since November 2026 M365 refuses a non-premium account every Claude and GPT-6.x tone by licence**, with the agent or without it (*A non-premium seat is also refused by model*, above). The refusal isn't an `InternalError`, so on such an account the proxy no longer learns to leave the agent out, and a tool request on GPT-6 Sol or GPT-6.1 Sol ends in a 502 (#155, #237).

### Reading the picker's model list (no quota)

When the web client's model picker shows a label that matches no known tone, the cheapest first
check is the picker's own data, which costs no chat turn and no quota.

**The selector's own request (2026-11-23, hypotheses §62 F177, F178).** The web client gets its model
selector with `POST https://copilot.cloud.microsoft/resources/app-shell-action`, body
`{"action":"RefreshNavPane"}`. `scripts/chathub-tones.mjs` sends it and prints the items as a table
with `Tone` and `Title` columns; given the path of a saved reply, it reads that file and sends nothing.
The items are in
`store.bizchatAsAgentGpt.clientPreferences.modelSelectorMetadata.availableModelSelectionOptions`, and again
under `store.bizchatAsAgentGptWebTab`: an object with `type: "item"`, `id` (the tone the item sends) and
`menuItemTitle`, or a group whose `itemGroup` array contains such objects. Saved to a file, this jq
filter lists the same items, one line each:

```sh
jq -r '([.store.bizchatAsAgentGpt.clientPreferences.modelSelectorMetadata.availableModelSelectionOptions[]] +
  [.store.bizchatAsAgentGptWebTab.clientPreferences.modelSelectorMetadata.availableModelSelectionOptions[]])[] |
  ([select(.type == "item")] + [select(.itemGroup != null) | .itemGroup[] | select(.type == "item")])[] |
  "Tone: " + .id + ", Title: " + .menuItemTitle' RefreshNavPane.json | sort -u
```

The server answers with JSON only when the request sends `Accept: application/json`; without that header
it returns the app's HTML page (200, `text/html`). The browser's request carries no `Authorization`
header: the site's session cookies (`OhpAuth`, `OhpToken`, `OH.SID` and others) authenticate it. The
server accepts a bearer token too, and the token decides what the store holds. With a token for
`https://m365.cloud.microsoft/v2/M365Copilot.Read.All`, the scope the web app's own sign-in asks for, the
reply is the whole store, and the proxy's MSAL client gets that token from its cached refresh token; the
script sends it. With the proxy's Sydney token the reply holds only `store.notebooks`, with
`"errorMessage": "HTTP 401: "`. With no credentials the server answers 302, to the web app's sign-in page.

On a premium account on 2026-11-23 it listed `Magic` (Auto), `Chat` (Quick response), `Reasoning` (Think
deeper), `Gpt_5_6_Chat` (GPT-5.6 Sol Quick response), `Gpt_5_6_Reasoning` (GPT-5.6 Sol Think deeper),
`Gpt_6_Sol_Chat` (GPT-6), `Gpt_61_Sol_Reasoning` (GPT-6.1 Sol), `Claude_Sonnet` (Sonnet 5.5) and
`Claude_Opus` (Opus 5.5) (hypotheses §63 F179), and no `Claude_Auto`. On a non-premium account the same
day it had 5 items (`Magic`, `Chat`, `Reasoning`, `Gpt_5_6_Chat`, `Gpt_5_6_Reasoning`) and no Claude or
GPT-6.x item, so read the list on the kind of account in question. Each Claude item names a policy in
`policyExpression`, with `policyFailureBehavior: "disable"` and `policyDisabledInfoMessage: "Your
organization did not enable this model."`; the GPT items have `policyExpression: null`. So a Claude item
in the list can still show as disabled in the client. On a premium account on 2026-12-11 and 2026-12-14 it
listed seven items: `Magic`, `Chat`, `Reasoning`, `Claude_Sonnet` (Sonnet 5.5), `Claude_Opus` (Opus 5.5),
`Gpt_62_Chat` (GPT-6.2) and `Gpt_62_Sol_Reasoning` (GPT-6.2 Sol) (hypotheses §70 F196, §71 F201).

On an account billed in Copilot credits on 2026-12-15 it listed fourteen: those seven with Fable 5.2
(`Claude_Fable`), GPT-6.3 Astra (`Gpt_63_Astra_Reasoning`) and MAI Flash (`Mai_Auto`, mapped as
`mai-flash` / `mai-auto`, hypotheses §76), plus `DeepSeek_Flash` (Copilot-1), `Grok_Reasoning`
(Grok 4.6), `Forum` (Compare) and `Enhance` (Critique), which nothing maps (hypotheses §73 F210). An item can carry more than its tone and title:
`thinkingLevels: {options, default, infoMessage}` (GPT-6.3 Astra and Fable `low` … `max`, defaults medium
and high; Grok `low` … `high`), which the client sends as the request's `thinkingLevel` (§4);
`fastModeLevels`; and the billing fields `usageBasedBillingEnabled`, `serviceMeterName:
"PremiumModelsInM365Chat"` and `status` (`creditInUse` on the items the client marks as using credits).

**From the browser's HTTP cache.** The same items can be read without making the request: the client's
menu JSON pairs a tone `id` with a `menuItemTitle`, for example
`{"id":"Gpt_5_6_Chat","menuItemTitle":"GPT-5.6 Sol Quick response"}` (a reported reading, Nov 2026). In
that reading, the browser cache contained a gzip-encoded response body; the following scans for that
format without capturing traffic:

1. Open the picker once in the signed-in web client, so the menu has been fetched.
2. Find the cache directory: for Edge on Windows, usually
   `%LOCALAPPDATA%\Microsoft\Edge\User Data\<profile>\Cache\Cache_Data`. The one reported
   reading found the bodies in `data_2` there; larger bodies may sit in the `f_*` files, so scan them all.
3. Save the following as `scan-picker.mjs` and run `node scan-picker.mjs <Cache_Data dir>`.
   It reads only regular files up to 8 MiB, tries at most 256 gzip signatures per file, and caps
   each decompressed body at 1 MiB. Skipped files/members and unsupported cache layouts can hide
   the menu. The cache is sensitive: run locally and review output before sharing it. Only `id`
   and `menuItemTitle` strings are projected; those values themselves are untrusted and could
   contain sensitive data. The scan never prints raw objects or error contents.

```js
// node scan-picker.mjs <Cache_Data dir>
import { readdirSync, openSync, fstatSync, readSync, closeSync, constants } from "node:fs";
import { gunzipSync, inflateRawSync } from "node:zlib";
import { join } from "node:path";

const MAX_FILE = 8 * 1024 * 1024, MAX_BODY = 1024 * 1024, MAX_HITS = 256;
const found = new Set();
function headerEnd(b, start) {
  if (start + 10 > b.length || (b[start + 3] & 0xe0)) throw Error();
  const flags = b[start + 3];
  let p = start + 10;
  if (flags & 4) {
    if (p + 2 > b.length) throw Error();
    const n = b.readUInt16LE(p); p += 2 + n;
    if (p > b.length) throw Error();
  }
  for (const flag of [8, 16]) if (flags & flag) {
    p = b.indexOf(0, p);
    if (p < 0) throw Error();
    p++;
  }
  if (flags & 2) p += 2;
  if (p > b.length) throw Error();
  return p;
}
function collect(root) {
  const todo = [root];
  while (todo.length) {
    const v = todo.pop();
    if (!v || typeof v !== "object") continue;
    if (typeof v.id === "string" && typeof v.menuItemTitle === "string" &&
        v.id.length <= 256 && v.menuItemTitle.length <= 256) {
      found.add(JSON.stringify({ id: v.id, menuItemTitle: v.menuItemTitle }));
    }
    for (const child of Object.values(v)) if (child && typeof child === "object") todo.push(child);
  }
}
for (const name of readdirSync(process.argv[2])) {
  const path = join(process.argv[2], name);
  try {
    const fd = openSync(path, constants.O_RDONLY | (constants.O_NOFOLLOW || 0));
    let b;
    try {
      const stat = fstatSync(fd);
      if (!stat.isFile() || stat.size > MAX_FILE) continue;
      b = Buffer.alloc(MAX_FILE + 1);
      let n = 0, got;
      while (n < b.length && (got = readSync(fd, b, n, b.length - n, null)) > 0) n += got;
      if (n > MAX_FILE) continue;
      b = b.subarray(0, n);
    } finally { closeSync(fd); }
    let hits = 0;
    for (let i = b.indexOf(Buffer.from([31, 139, 8])); i >= 0 && hits++ < MAX_HITS;
         i = b.indexOf(Buffer.from([31, 139, 8]), i + 1)) {
      try {
        const p = headerEnd(b, i);
        const inflated = inflateRawSync(b.subarray(p), { info: true, maxOutputLength: MAX_BODY });
        const end = p + inflated.engine.bytesWritten + 8;
        if (end > b.length) continue;
        // Full member validation checks gzip header, CRC32 and ISIZE, unlike raw inflate.
        const body = gunzipSync(b.subarray(i, end), { maxOutputLength: MAX_BODY });
        collect(JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(body)));
      } catch { /* invalid, incomplete, unsupported or over limit */ }
    }
  } catch { /* unreadable file */ }
}
for (const item of found) console.log(item);
```

This scans embedded complete single gzip members, including optional gzip headers; it does not
understand every browser cache format, concatenated members, other encodings, or bodies exceeding
its limits. No output is inconclusive, not evidence the menu is absent. The scan has only been
exercised against synthetic files, not a real browser cache; the location above is one reported
reading. Capture the picker's requests as in hypotheses §45 F120 if needed.

### Code interpreter — a real server-side Python sandbox

Enabling these `optionsSets` on the chat turn unlocks M365's actual Python execution environment (the engine behind the "Analyst" experience):

```
cwc_code_interpreter, cwc_code_interpreter_amsfix, cwc_code_interpreter_citation_fix,
code_interpreter_interactive_charts, code_interpreter_matplotlib_patching
```

…plus `GeneratedCode` (and `GenerateContentQuery`) in `allowedMessageTypes`. The model then **writes and runs real Python** and returns true results — verified with a SHA-256 oracle (a correct digest of a unique string is impossible to fake from memory; M365 emitted a `GeneratedCode` frame running `hashlib.sha256(...).hexdigest()` and returned the correct hash). `contentOrigin: DeepLeo`.

The proxy enables this on the **agent-less path** (so plain chat can compute; the tool/agent path is left alone so it doesn't compete with tool-JSON emission). `CODE_INTERPRETER_OPTIONS_SETS` in `session.ts`; disable with `M365_NO_CODE_INTERPRETER=1`. Note it's M365's sandbox, not the harness's — useful for accuracy (hashing, math, parsing, data transforms), not a substitute for the harness's own tools.

> The `optionsSets` array was previously sent **empty**. Live reference implementations (`kuchris/m365-copilot-openai-proxy`, Microsoft's own `PyRIT`) populate it richly — code interpreter, memory, custom-instructions, image input. See `docs/hypotheses.md` §8 for the full catalogue of flags still on the table.

---

## 6. Receiving a response

Streaming arrives as **`type:1`, `target:"update"`** frames whose `arguments[]` contain one of:

### a) Delta update (incremental text)
```json
{ "writeAtCursor": "partial text", "streamingMode": "Delta" }
```
A delta carries **no `messageId`**. It extends whichever message the most recent **cursor** named (below).

### b) Message update (full snapshot)
```json
{ "cursor": { "j": "$['<messageId>'].adaptiveCards[0].body[0].text", "p": -1 },
  "messages": [{ "author": "bot", "messageId": "<messageId>", "text": "full text so far", ... }] }
```
**Only treat a bot message as content when `messageType` is absent.** Messages *with* a `messageType` are control/meta (see below).

**A turn can contain several bot messages** (distinct `messageId`s — separate bubbles in the real client). Claude narrates in one message and writes its tool fence in the next; Sonnet 5 interleaves text with its own tool calls. Each message streams the same way: its **first token arrives only as a snapshot** that carries a `cursor` naming the message, then `writeAtCursor` deltas that extend it, then a final full snapshot. Since Dec 2026 Chathub can also send a **second cursor frame restating the same message as `""`** followed by a `writeAtCursor` delta carrying the whole text again (the same restatement pattern StreamHub uses, §13); `handleUpdateArg` restarts that message with `TurnTextComposer.restart` when a cursor frame's text is `""` so the reply is not doubled (#224, #225, hypotheses §77). So text must be assembled **per message** — deltas routed by the last cursor, snapshots by their `messageId` — and the messages joined in order of first appearance. Folding everything into one string (what the proxy did until 2026-09-28) drops the head of every message after the first: the new message's head snapshot is shorter than the accumulated text, so it is ignored, and its deltas get glued onto the previous message. Every multi-message turn in that day's dumps was corrupted this way — mostly garbled prose (`"Let me fix that now.python\` tool runs…"`), and sometimes a lost tool call (`"…the SECRET_CODE.bash\ngrep -r …"`: the fence's opening backticks were the dropped head). `TurnTextComposer` (`session.ts`) implements the per-message assembly (#29).

The final-state bot message (in either the last update frame or the `type:2` stream item) also carries:

| Field | What it is | Useful for |
|---|---|---|
| `scores: [{ component, score }]` | Per-message classifier scores. Known components: `BotOffense`, `dea_violation`. Values are tiny floats; `dea_violation` correlates with Disengaged firing. | Surface as `usage.x_m365_dea_score`. Lets clients back off before tripping the filter (empirically: clean tool calls ~1e-8, prose ~1e-6, jailbreak-framed ~1e-3, Disengaged > some threshold above 2e-3). |
| `offense` | `Unknown` / `None` / etc. | Coarser version of the score signal. |
| `turnCount` | Authoritative server-side turn count for this conversation. | Cross-check against our local counter. |
| `turnState` | `Completed`; `Failed` on a turn M365 failed (StreamHub, GPT-6.x over its input limit, hypotheses §47 F128). | Explicit "this turn is done" signal. |
| `contentOrigin` | `DeepLeo` (reasoning pipeline) / `officeweb` (user echo) / etc. | Tells which back-end answered without parsing text. |
| `gptIdentifiers[].compliantAgentName` | `3PDeclarativeAgent` when our Copilot Studio agent handled it. | Confirms the agent attachment took. |

### c) Throttling update
```json
{ "throttling": {
  "numUserMessagesInConversation": 3,
  "maxNumUserMessagesInConversation": 600,
  "numLongDocSummaryUserMessagesInConversation": 0
}}
```
See §7.

### Control messageTypes you'll see
`Disengaged` (see §9), `ReferencesListComplete`, `Progress`, `InternalSearchQuery`, `RenderCardRequest`, `EndOfRequest`, … — none of these carry the answer text.

Two `Progress` shapes are worth reading rather than skipping, both first seen on Claude Sonnet 5 (paid scenario, §5):
- `contentOrigin: "ChainOfThoughtSummary"`, `addToChainOfThought: true` — the model's reasoning, as it goes. It is the best RE instrument this API has: it says in plain words *why* the model refused a framing ("this looks like a prompt injection…"). The proxy returns it as `reasoning_content` (hypotheses §50).
  - **Who sends it** (a premium account, agent-less, 2026-11-20, n=1 per tone and prompt): `Claude_Sonnet` @ paid (Sonnet 5.5) and over StreamHub, `Claude_Sonnet_5` over StreamHub, `Claude_Opus` @ included (Opus 4.8) and over StreamHub, and `Gpt_5_5_Reasoning` on both transports; in the Chathub frame dumps from Sep 28 to Nov 9, `Claude_Sonnet_5` @ paid (Sonnet 5) on 21 of 39 turns. Not on every turn: an easy step usually has none. For a puzzle those tones reasoned about, `Claude_Sonnet` @ included (Sonnet 4.6) and `Claude_Fable` over StreamHub sent none and used the code interpreter, and so did `Gpt_62_Sol_Reasoning` over StreamHub; @ included it answered with neither. None of the 34 GPT-6.x turns in the frame dumps carried one.
  - **What it says:** `Claude_Sonnet`, `Claude_Sonnet_5` and `Claude_Opus` over StreamHub send summaries ("I'm setting up the equations: …"); `Gpt_5_5_Reasoning`'s open with a bold title line (`**Validating Pell sequence calculations** \n…`); `Claude_Opus` @ included (Opus 4.8) sends text that reads like its own thinking ("This is a Pell equation! … Wait, let me check: (1, 0) is also a solution but y must be positive.").
  - **How it arrives:** one `messageId` per message, a turn can hold several, all of them so far before the answer's first text. A message comes as full-text snapshots, each the last one plus a sentence or so; no cursor names it and no delta extends it. Chathub restates each message unchanged in the final item; StreamHub doesn't restate it. Of 87 such messages in those Chathub dumps, 21 grew over two or more snapshots, and no snapshot rewrote the text before it.
- `contentType: "Code"` (text "Coding and executing", the command in `hiddenText`) and `contentOrigin: "CreateFileExecutor"` — the model calling its **own** server-side tools. They are declare-to-receive: drop `Progress` from `allowedMessageTypes` and the frames vanish, but the reply still reports `/home/claude` after a tool-call-length pause (10.7 s), so hiding the frames doesn't stop the sandbox (n=1).

### End of turn
A `type:2` (stream item), `type:3` (completion), or `type:7` (close) ends the turn; we close the socket. Reply to `type:6` pings in the meantime.

### Cancelling a turn (the "Stop generating" button)
Captured from the real `m365.cloud.microsoft` client (June 2026, `scripts/cancel-frame-capture.mjs`): clicking **Stop generating** sends a single frame **on the same socket**, then the client closes it:
```
{"arguments":[{}],"invocationId":"1","target":"stop","type":1}\x1E
```
Notes:
- It's a normal **`type:1` invocation** with `target:"stop"` and **`invocationId:"1"`** (distinct from the chat invocation's `"0"`) — *not* a SignalR `CancelInvocation` (type 5) and *not* a bare socket close.
- The server **acks with a `type:3` completion** (no error) and replaces the in-progress bot message with the canned text **"You have stopped this conversation."** — the partial answer is discarded.
- **The cancelled user message still counts** against the 600-msg/conv quota, but its **context persists** server-side (a secret planted in a cancelled turn is recallable next turn). See `docs/hypotheses.md` F11.
- **Implemented (June 2026):** the proxy now propagates an HTTP-client disconnect as an `AbortSignal` (`completions.post.ts` → `handler` → `model.ts` → `session.ts`); on abort it sends this Stop frame and closes (`STOP_FRAME` in `session.ts`). Before this, every turn ran to a terminator before `ws.close()` and a caller's abort orphaned the generation.

### `type:2` stream item — the conversation summary

The final `type:2` frame carries the canonical state of the whole conversation in `item`:

| Field | Notes |
|---|---|
| `messages` | All messages (user + bot, with the final scores attached). |
| `throttling` | Authoritative quota state. |
| `result.{value, message, serviceVersion}` | `value: "Success"` + `message:` the final bot text + the M365 service build (e.g. `1.0.03443.34112`). |
| `turnState` | `Completed` (`Failed` on a failed turn, §8). |
| `conversationExpiryTime` | ~30 days out — the conversation itself has a hard expiry. |
| `conversationTransferToken` | Base64. Decodes to `{"type":"FullConversation","conversationId":"..."}`. Mechanism unclear — possibly a handle for migrating a conversation across sessions/hosts; not yet investigated. |
| `firstNewMessageIndex` | Which message is "new" since the previous turn — could power smarter delta sends. |
| `telemetry.startTime`, `telemetry.userMessageRequestStartTime` | The latter is always null in our captures; might require a feature-flag flip. |

---

## 7. Throttling & quotas

- **600 user messages per conversation** (`maxNumUserMessagesInConversation`). This is the hard cap; it is **per `ConversationId`**, not per day.
- This is why we **reuse one conversation** across an agent session and send **only new messages** on follow-up turns (delta mode) — every `Please continue.` retry also counts against the 600.
- There is also opaque **account-level throttling** (rapid-fire requests can start returning empties). It recovers on its own.

### A daily turn allowance across the whole account: `TotalTurnUsageDaily` (2026-11-22)

On a non-premium account, a Chathub turn's `throttling.metering` map now carries **`TotalTurnUsageDaily`**: the turns the account has left today, the web UI's turns included (day 2, below). It drops by exactly 1 per Chathub turn, whatever the model, agent or not, follow-up turns included, and it resets at 00:00 UTC (the change fell within a 25-second window on the study's account and a 52-second window on another, 2026-11-23; day 2, hypotheses §61 F167). Images, license refusals and StreamHub turns cost nothing, and concurrent turns can overshoot it (day 2; StreamHub on another account too, §61 F172). **The allowance differs between accounts.** The usage-limit study's account (data in `docs/quota/`), a Basic account in one tenant, reads 49 after the first turn of the UTC day, so it gets **50 turns a day**. A non-premium account in another tenant read 998 after its first turn on 2026-11-23, so it got **999** then (§61 F167). A premium account's map has no such key. What sets the allowance is open (§61 H61b). The study's tenant has the consumptive-billing flags on (*Other limits the client knows about*, below). So read the account's own counter, `usage.x_m365_total_turns_daily_remaining`, instead of assuming 50. Now and then a turn reports a value higher than one already reported (12 of 120 turns, §61 F167; day 2 has one 48 minutes old), so keep the lowest value of the UTC day.

On 2027-01-01 and 02 the day's first Chathub turn read 29 on every non-premium account probed, so those accounts got **30** turns a day. The account that read 998 above is among them: the highest reading of a day in its frame dumps was 49 on 2026-11-29 and 29 on 2026-12-27 (hypotheses §86 F272). The study's account is not among them. Turns that begin at the same moment each report the count before them less 1 (8 sets of 4 to 30 such turns, 86 turns). After five of the sets a turn that began when every turn of the set had ended read the count later that day, and its reading had each of them: after n such turns the lowest reading is n - 1 above the account's count. One of the 86 turns reported a higher value, as a turn now and then does (above).

On 2026-11-22 a bench took the study's account from 49 to 0 between 01:11:18Z and 01:20:53Z, one turn every ~5 s. The next turn was refused like this:

```json
"result": { "value": "OutOfCredits", "message": "You've used your daily chat limit. Please try again tomorrow.",
            "errorCode": "TotalTurnDailyQuotaExhausted", "creditScenario": "TotalTurn", "serviceVersion": "1.0.03611.67938" }
```

The reply comes from `contentOrigin: "BotConnection"` with `turnState: "Failed"`, the same shape as the priority-access wall, and the message names no reset time. This is not `PerUserThrottled` (that one clears in about an hour) and not priority access (that one is per model). Refusals ("no tool is available") showed up before the wall did.

At 50 a day this is the binding limit for an agent harness on the `chat` backend: every tool step is a turn, so 50 is a few tasks a day. Turns on the Copilot agents of Word, Excel and PowerPoint don't count on it (§15). Since ba10843 the proxy handles it: the first refusal is remembered for the whole account, and every chat model gets a 429 `daily_turn_quota_exhausted` with `Retry-After` to midnight UTC, without an M365 turn and without falling back to another model (all of them are refused alike). It goes by the result's `errorCode`; the refusal text alone counts only on a turn that didn't succeed, so an answer that quotes the text doesn't block the account. `usage.x_m365_total_turns_daily_remaining` carries the counter on every answered turn whose map has it. Image generation is not blocked, because it still works past the limit (below).

The key wasn't in the study's log before 2026-11-21, and that log doesn't go back far enough to say when Microsoft added it. In another tenant, a non-premium account's map had 40 keys and no `TotalTurnUsageDaily` on 2026-10-24 (§61 F168). `M365_DEBUG=1` doesn't show the key: it logs each frame cut to 500 characters, and `throttling` comes after the `messages` array. A frame dump (`M365_DUMP_FRAMES=1`) or `M365_TRACE=1` has it.

### How the daily turn limit behaves (measured 2026-11-22 on the study's account, 50 a day)

Data: `docs/quota/` (`direct.jsonl` for turns sent straight to M365, `sent.jsonl` for turns sent through the proxy, and the proxy log extracted with `scripts/quota-log.mjs`). Tooling: `scripts/quota-direct.mjs`, `scripts/quota-probe.sh`, `scripts/quota-day.sh`.

**Cost per turn.** 49 consecutive think-deeper turns (01:11–01:21Z, prompts from 300 to 56,000 characters, first turns and follow-ups alike) each took the counter down by exactly 1. An image turn at 01:14Z (`tone: magic`, temporary chat, a `GraphicArt` result) cost **0** and moved no key, `ImageGeneration` (100) included. `ReasoningModelTurnUsage` stayed at 10 through all 49 reasoning turns, so this path doesn't spend it. The client knows an errorCode `ReasoningTurnExhausted` for it, which hasn't been seen yet.

**What 0 refuses.** Every tone tried (`Gpt_5_5_Chat`, `Gpt_5_5_Reasoning`, `Gpt_5_4_Reasoning`, `Gpt_5_6_Reasoning`, `magic`), on Chathub, on StreamHub (included scenario; StreamHub carries no metering at all), and in the web UI. Claude (all tones) and GPT-6.x never reach the meter on that license: they come back `ForbiddenRequest` / `ClaudeUnavailableForLicense` / `PremiumModelUnavailableForLicense`, at any count.

**Two kinds of refusal.**
- *Fast* (~1.2 s): almost every refusal. The gate is checked before the model runs.
- *Slow* (10–13 s): the turn right after the one that reached 0 (01:21Z), and one after 23 minutes of silence (01:44Z). The model ran and the turn was judged at the end.

**Images get past it.** At 0, `/v1/images/generations` still produced and delivered the image (12:06Z). The `ImageGeneration` progress frame streams it, and only the final frame turns the turn into `Failed` / `OutOfCredits` / `TotalTurnDailyQuotaExhausted`. The proxy takes the image from the stream and returns 200.

**The wall leaks about 8 %.** Of ~155 text turns the server judged at 0, **12 succeeded** with a normal answer and still reported `TotalTurnUsageDaily: 0`. A run of 120 fresh-conversation `Gpt_5_5_Chat` pongs, one a minute from 13:41Z to 15:41Z, got 10 passes, spread evenly (0–3 per 10 minutes). Passes take 3.5 s on average and refusals 1.8 s. The leak doesn't depend on:
- the model or tone (`quick` and `gpt-5.5` send the same `Gpt_5_5_Chat` payload);
- `isStartOfSession`;
- new conversation or follow-up (one pass was turn 9 of a conversation with 8 refusals in it);
- idle time (probes after 3, 5, 7, 10, 15, 20 and 30 minutes of silence were all refused).

It looks like the gate failing open now and then. The proxy doesn't use it: hammering for a ~1-in-12 pass costs thread-rate budget (F58) and is working around the limit.

**Web UI at 0.** The same refusal text, plus a card "**Upgrade to keep going** — You've reached your daily chat limit. Upgrade your plan to get more Copilot features and usage." with an Upgrade button. The client builds it from the final frame's `result.errorCode` (`TotalTurnDailyLimitUpsell`, behind the flag `enableTotalTurnDailyLimitUpsell`, AAD accounts only). No `MeteringInfo` frame, no `throttling.meteringLimitAlerts`. Adding the web client's opt-in variants `feature.EnableMeteringThrottleChatRequest` and `feature.EnableFreeMSA_AADUser100TurnLimit` to the WS query doesn't change the refusal.

**Not this limit.** `PerUserThrottled` ("We're temporarily unable to respond to this volume of requests") is the thread-rate bucket of hypotheses §24 F58 (~100 turns, refilling ~1.6 a minute, then a ~1 h hold). A turn that M365 refuses itself takes one from it as an answered turn does, and so does a turn on Word's Copilot agent (§15), which the throttle refuses too (hypotheses §78 F237, F238). An ask of that agent's model contract takes none, and is answered during a throttle (F239). All 25 occurrences in the study's proxy log came in one burst on 2026-10-14 (11:28–12:01Z). None have come since.

**Other limits the client knows about** (bundles from 2026-11-22). Upsell reasons: `MaxTotalTurn TotalTurnDailyLimit ReasoningTurnLimit ConversationTurnLimit MaxDailyUsage MaxPromptPerSession MaxCharactersPerQuery MaxOneFileUploadPerPrompt FileSizeLimit MaxGPTImageAnalysis MaxGPTImageAnalysisUpgrade`. Result codes: `TotalTurnDailyQuotaExhausted`, `ReasoningTurnExhausted`, `ConversationTurnLimitReached` (also `turns >= maxTurns` on the conversation), and `creditScenario` values `TotalTurn` and `ImageKnowledge` ("Max GPT Image analysis per account"). The flag `enableFreeAadUser100TurnLimit` adds the variant `feature.EnableFreeMSA_AADUser100TurnLimit`, which suggests a 100-turn per-conversation cap for free AAD users. The study's tenant has the consumptive-billing flags on in its loki config (`PLGSDKConsumptiveBilling`, `EnableConsumptiveBillingCostCommand`, `EnableConsumptiveBillingCreditRequestScenarios`). Whether they are what sets its allowance to 50 is open (hypotheses §61 H61b).

### Day 2 (2026-11-23, the study's account): reset, cost per kind of turn, overshoot

Run with `scripts/quota-day.sh` (rows `reset`, `c*`, `sh-*`, `web-*`, `burn`, `race-*`, `zero-d2` in `direct.jsonl`). Anything that doesn't report a value of its own was bracketed by control pongs.

**Reset: midnight UTC.** A probe every 20 s was refused at 23:59:43Z and answered at 00:00:08Z with `TotalTurnUsageDaily: 49`. No frame carries a `resetAt`.

| Turn | Cost |
|------|------|
| Chathub text turn, any included tone (`Gpt_5_5_Chat`, `Gpt_5_5_Reasoning`, `Gpt_5_4_Reasoning`, `Gpt_5_6_Reasoning`, `magic`) | 1 |
| 60,000-character prompt; 400,035-character prompt (accepted, answered) | 1 |
| Turn with a web search (weather) | 1 |
| Follow-up turn in a conversation (proxy, delta mode) | 1 |
| Web-UI turn (copilot.cloud.microsoft, which goes over Chathub) | 1, same counter (the web turn read 27, between API turns reading 28 and 26) |
| Cancelled turn (socket closed 2.5 s in, mid-answer) | 1 |
| Image generation (`/v1/images/generations`) | **0** (also seen 3× on day 1 and in the other thread's run) |
| `ForbiddenRequest` license refusal (Claude) | **0** |
| **StreamHub text turn**, with a real answer, on `Gpt_5_5_Chat`, `Gpt_5_5_Reasoning` and `magic` | **0** (6 turns; a control 16 minutes later showed no delayed charge) |

StreamHub turns aren't charged, but they are refused at 0 (day 1). They don't get around the wall; they just don't count toward it. StreamHub carries no `throttling.metering` and no `billing_info`. The proxy uses Chathub by default (`M365_TRANSPORT=streamhub` switches it, with the agent caveats in hypotheses §49 F144; a non-premium account also needs `M365_SCENARIO=OfficeWebIncludedCopilot`, or a model without its own licence gate gets empty turns, §13). Switching the proxy to save quota is a decision for a person, not a default: it relies on a metering gap that Microsoft can close at any time.

**Concurrent turns overshoot 0.** With 1 turn left, 6 turns were started within 2.6 s. **5 succeeded** (the 4 that started within 0.5 s of each other, plus the first). Only the one that started last was refused. The check before the turn isn't atomic with the decrement, so turns already in flight all pass. The counter stops at 0, so it doesn't show the overshoot.

**The counter is read from somewhere that can lag.** At 01:00:44Z one turn reported `TotalTurnUsageDaily: 29`, which is the value from 48 minutes earlier (00:12:05). The true value was 23, and the next turn, 5 s later, reported 22. Every other key in the map was the same. A lagging, replicated count would also explain the ~8 % of turns that get through at 0 (day 1).

**The web UI gives no warning before 0.** Screenshots after web turns at 5, 2 and 1 turns left show only the answer. No banner, and no `meteringLimitAlerts`, `MeteringInfo` or `billing_info` in the frames. The only UI is the "Upgrade to keep going" card at 0.

**Refusals at 0.** After today's 0, the refusals were fast (1.8 s; 2.5 s inside the race). Both of day 1's slow (10–13 s) refusals were on large requests: a think-deeper agent follow-up and a 24k-character prompt. So the slow kind is more likely the cost of loading the request than the model running. That isn't settled.

**What's still unknown**
- Why `ReasoningModelTurnUsage` (10) never moves, and what triggers `ReasoningTurnExhausted`.
- Whether the free AAD 100-turn per-conversation limit applies to the study's account (no conversation here went past 9 turns).
- What the ~8 % leak at 0 is exactly (a lagging replica fits but isn't proven).
- Whether Teams shares the counter. The Copilot agents of Word, Excel and PowerPoint don't (§15); besides them, only the web UI was tested.

### Turns at the same moment (2027-01-01 and 02)

In the stages of hypotheses §86, M365 refused no turn at any number of turns at the same moment that was tried, on either kind of account (F269). On a premium account 32 Chathub sockets were open at the same moment, each with a turn on `Gpt_5_5_Chat`, together with 39 connections to AugLoop, 32 of which had just opened a session; on a non-premium account 30 Chathub sockets, together with 32 connections to AugLoop that had just opened a session. Every reply was right. For two of the 32 AugLoop sessions of that stage on a non-premium account the proxy opened another session, and for none of the 32 on a premium account: one session's store answered the upload of PowerPoint's blank presentation with HTTP 502 three times, and one Word session sent no annotation for its turn in 60 s. From its first frame to its last, a Chathub socket with a turn on `Gpt_5_5_Chat` was open for 2.6 to 4.6 s on a premium account, with 1 to 32 of them open at the same moment, but for one of 8.5 s among 8, and for 2.5 to 4.4 s on a non-premium account, with 1 to 30. The median of a round of 4 or more sockets was 2.8 to 3.6 s on a premium account and 3.0 to 3.4 s on a non-premium account. The socket of a conversation alone was open for 3.3 and 3.2 s on a premium account and for 3.2 and 3.0 s on a non-premium account. The non-premium figures are not all of one account: §86 F270 says which stage ran on which. With 32 conversations on one agent alone, Word's agent, Excel's agent and PowerPoint's agent each answered all 32, each on a non-premium account. The limits on an account's turns and conversations that are on record count them over time: besides the allowances of single models (§5), a turn of the `chat` backend or of Word's agent takes one from the account's bucket (`PerUserThrottled`, above), on a non-premium account each Chathub turn takes one of the day's allowance, and hypotheses §9 F13 has a limit on the conversations that an account starts (§86 F272).

### The API behind usage limits (2026-11-22)

Found in the web client's bundles (all 2,356 rspack chunks, listed in `runtime.<hash>.js`, public on `res.public.onecdn.static.microsoft/midgard/versionless-v2/`). There are three channels. Only the first applies to the study's account.

**1. In-band on the chat stream.** This is where the chat client reads limits. The client's parser (`meteringInfo` / `billing_info` handling in the Sydney client chunk) knows three frame kinds:
- `throttling.metering`, every turn: `{<key>: {remainingAllowance}}`, as above. The full key list on 2026-11-22: `TenantDataAccess ImageAnalysis LLMOnly VisualCreator PersonalDataAccess GraphicArt CodeInterpreter FileReference DeepResearch CopilotTuning DeepWork WXPAgentMode NotebookCowork ImageGeneration ClaudeOpusQuery ClaudeOpusQuery75 ClaudeOpusQueryDev ClaudeOpusQueryC1 ClaudeOpusQueryC2 ClaudeOpusQueryDaily(…C1/C2) ClaudeOpusQueryHourlyDev ArtifactGeneration ReasoningModelTurnUsage ClaudeOpus(55)Query{Daily,Weekly}Word Gpt6Query{Daily,Weekly} GPT61SolQuery{Daily,Weekly}(Word) ClaudeSonnet55{Query,}{Daily,Weekly}(Word) TotalTurnUsageDaily GPT62SolQuery{Daily,Weekly}(Word) GPT62AstraQuery{Daily,Weekly}(Word) CostQuota`.
- A `MeteringInfo` message carrying `meteringInfo: {meterError, meteredResource, hasAccess, remainingAllowance, totalAllowance, resetAt, serviceName, meteredModelInfo.modelId}`. The client shows its "limit reached" banners from this, behind the flag `enableMainlineDaybreakMeteringInfoBanners`. The enums are `meteredResource` ∈ `CostQuota TenantDataAccess ImageAnalysis LLMOnly VisualCreator PersonalDataAccess GraphicArt CodeInterpreter ClaudeOpusQuery FileReference VoiceRealTime VisionRealTime DeepResearch CopilotTuning DeepWork WXPAgentMode NotebookCowork ModelUsage ImageUpload AICredits` and `meterError` ∈ `None Limit Billing ImageGenInsufficientTokensThrottled`. The banner kinds are `ModelUsage` (a per-model limit), `CostQuota` and `ImageCapacity`. None has turned up in this proxy's logs yet.
- A `billing_info` frame (StreamHub persistent stream) carrying `billingInfo: {usageBasedBillingUtilizationPercentage (-1..100), usageBasedBillingResetOn, serviceMeterName, status: creditInUse|creditNotInUse|outOfCredit}`, plus a `cost_info` frame. These feed the header's `creditStatus` meter, behind `enableUbbUsageState` / `enableAadUbbCreditBanners`. The model picker's options carry the same fields (`usageBasedBillingEnabled`, `usageBasedBillingUtilizationPercentage`) when a model is billed by usage.

**2. AI-credits entitlement, GraphQL on `loki.delve.office.com/api/v2/graphql/`.** The request is a POST with `ConvertSimpleRequest=POST`; the auth headers go in the JSON body as `__request_headers`, not as real headers. The client sends `fetchAiCreditsQuery`:
```graphql
viewer { aiCredits {
  evaluateAiCredits(input: {evaluationTypes: ["Usl","Capacity"], entitlements: ["AICredits"], context: {services: $services, operationType: "OR"}}) {
    entitlements { hasAccess serviceName availableQuantity entitledQuantity uslDetails{evaluationResult licenseId} capacityDetails{billingPlanId evaluationResult billingPolicyEvaluationResult} } }
  creditRequests { requestId state approvedCredits … } } }
```
Valid services: `PremiumModelsInM365Chat`, `M365CopilotChatAdvancedWork`, `ResearcherCritiqueAndCouncil`. A wrong service name gives "Neptune request failed". There are also mutations `creditRequestCreate` / `creditRequestUpdate` (asking the admin for more credits). On the study's account all three services return `hasAccess:false`, 0/0, USL `Skipped` and Capacity `Skipped`, which the client maps to `NotConfigured`: its tenant has no AI-credits plan. The same endpoint serves `PLGEnvironmentQuery` (upsell scenarios).

**3. Cowork v2 ("Aether") REST**, base `aether-*.microsoft.com/api` or a routed `*.island.powerapps.com` gateway: `GET /users/me/cost` and `GET /users/me/creditRequest`, next to `/v1/tasks`, `/conversations` and `/projects`. That's Cowork's agentic billing, not chat.

To call #2: take the `__request_headers` from the app's own `PLGEnvironmentQuery` POST, swap in the query and variables, and post to the same URL. It's read-only and costs no chat turn.

### What the web UI shows about usage (2026-11-22, the study's Basic account)

Read-only look at copilot.cloud.microsoft, no chat sent. The plan label under the account name reads **"M365 Copilot (Basic)"**, and its info tooltip says "Availability may be limited during peak demand." That is all there is: **no usage meter**, nothing in the model picker (Auto / Quick response / Think deeper / GPT ▸) and no usage page in Settings. The `PLGEnvironmentQuery` call (loki.delve.office.com) asks for the scenarios `ImageLimitsCapacityUpsell` and `ImageLimitsDailyLimitUpsell` but only gets an "Upgrade" button back, so the image-limit UI seems to show up only once a limit is hit.

Microsoft has built a full meter UI, though. It's in the PLG SDK strings (`res.public.onecdn.static.microsoft/midgard/versionless-v2/plg-sdk-ui-strings/en-gb.<hash>.json`, 354 keys) and is waiting for a plan that turns it on:

- **Consumer tier:** a *weekly AI limit*. There's a banner ("{0} of weekly AI limit remaining", "Weekly AI limit reached"), the fallback "continue with Copilot Chat until your limit resets on {0}", and Copilot Credits that take over once the limit is used up.
- **Org tier (`consumptiveBilling`):** *monthly credits* set by an admin, per user or as a shared group pool. There are banners at 50% and 20% remaining, "{n} credits used for this chat", and a "Usage" dialog with a meter ("Your usage limit" / "Shared usage pool"), a daily bar chart of credits spent, and credits broken down by use case, chat, task and session. It covers Chat ("Advanced models in Chat"), Code, Cowork and Autopilot. "Limits reset on {0}" is the first of the month.

None of those strings is "daily chat limit"; that text comes from the server. Watch for the **Usage dialog or credit banner appearing on the study's account**: it would mean its tenant moved onto metered credits, and the turn-count assumptions above stop holding.

### Account degradation under sustained use (observed June 13 2026)

A full session of heavy use (~80+ messages across probes, bench runs, and logins
in a few hours) drives the account into a **degraded state** that is distinct from
the per-conversation 600 cap (which we never approached — every probe used a fresh
conversation at `1/600`). Characterised behaviour:

- **Onset:** progressive. Early in the session responses were clean; after
  sustained activity, turns increasingly return **`Disengaged` (→ proxy 502) or
  empty replies**, even for benign single-tool prompts and fresh conversations.
- **Signature:** in the benchmark, *work-requiring* tasks (`edit-config`,
  `find-needle` — must read a real file) **Disengaged on every run** once degraded,
  while trivial/ fakeable tasks still returned (prose). So degradation manifests as
  the Disengaged filter firing far more readily, not as an explicit rate-limit error.
- **Recovery:** self-heals with a lull (a clean `pong` returned after a ~15-min
  idle gap mid-session). No action needed; just wait.
- **NOT token-related:** regenerating the MSAL token does **not** clear it — the
  fresh token carries the same `oid`, so it lands in the same identity-keyed bucket
  (see §2, `scripts/token-regen-probe.mjs`). Re-auth is not a recovery lever.
- **NOT the 600 cap:** the per-conversation counter stays low; this is an
  account/identity-level governor.

**Operational implications.**
- Treat a sudden rise in `Disengaged`/empty across *fresh* conversations as
  degradation, not as a content/format problem — **back off and wait**, don't retry
  (retrying burns quota and re-disengages; the proxy now fails fast on Disengaged).
- **It confounds experiments.** A/B results gathered while degraded are unreliable
  (a `Disengaged` can be misread as a format/prompt failure). Run comparative
  experiments (bench A/Bs) on a **rested account**, and pace requests.
- The exact trigger (cumulative volume vs requests-per-minute vs a sliding window)
  is **unquantified** — characterise it with the throttle experiment
  (`docs/experiments.md` E-T1 / `scripts/throttle-probe.mjs`; hypotheses §8 H8.20).

---

## 8. Conversations & sessions

- A "conversation" = a stable `ConversationId` (+ `X-SessionId`). M365 keeps **server-side context** for it.
- Each **turn opens a fresh WebSocket** (with `invocationId:"0"`), but reuses the same `ConversationId`/`sessionId`, so the server threads them together. `isStartOfSession:true` only on turn 0.
- An idle watchdog starts before handshake and restarts on every received frame. It fails the handshake promise or, after handshake, the stream after `M365_TURN_IDLE_MS` of silence (default 120 seconds). However a turn ends — Chathub's type 2/3/7 frames, StreamHub's `request_end` or `error` item or its EndOfRequest grace timer, the watchdog, a socket error or the transport's close — it ends through one path that settles the turn's text (restoring the `[word]:` tokens M365 strips from the final snapshot) before the stream completes. Recognized pre-stream network failures wait `M365_RECONNECT_DELAY_MS` (default 5 seconds, 0 disables the delay) before the existing budget-gated retry; abort cancels that delay and prevents the resend. These are client-side safeguards, not proof of why a server was silent.
- **Send `X-RoutingParameter-SessionKey: <ConversationId>` as a header on every upgrade.** Without it the front end spreads a conversation's connections over backends in two regions (`x-calculatedbetarget` in the upgrade response names the one you got), which keep separate copies of the conversation: the turns fork, the server's `turnCount` steps back (1,2,3,2,4,…), and the model answers from a partial history. The query-string form does not pin. See hypotheses §32 F85 and `scripts/fork-probe.mjs`.
- Because the server remembers prior turns, follow-ups should send **only the new messages** (the delta), not the whole history. Re-sending the full history confuses it and burns quota. See `ModelSession`/`CopilotSession` and `SessionPool` (`handler.ts`).
- **M365 doesn't keep an opening prompt of about 500k characters.** It answers the turn, but the conversation's next turn finds nothing there: its `numUserMessagesInConversation` reads 1 and the model answers without context (420k kept, 540k not; every turn on one backend, with or without the routing header; hypotheses §46 F125). Claude too: a 900k opening on Sonnet 5 wasn't kept (§47 F129). So a follow-up turn whose count is 1 has lost its history, and that is how the proxy notices: it stops that turn and re-sends the whole request in a fresh conversation (`handler.ts`). And it never sends a turn over 400,000 UTF-8 bytes (`M365_TURN_CHUNK_BYTES`): a longer history goes up as parts the model acknowledges, then the request (`replay.ts`, F131). The conversation itself lasts: one idle for 21 h still had its history (F126).
- **How much a model reads (§47).** In one turn: GPT-6.x about 270k tokens (780k characters answered, 900k refused, the Astras included), the Claude models 2M characters or more (Sonnet 5 refused 2.6M). On StreamHub (the transport tested) GPT-6.x refuses with `request_end` `InternalError` from M365's "GHCP runtime", and its message, `turnState: Failed`, carries M365's canned "Sorry, I wasn't able to respond to that…" as text: that is no answer. Claude refuses with `InvalidRequest (InputTokenLimitExceeded)`. Over a conversation of turns M365 keeps: Claude has about 1.6M characters verbatim, and by 2M M365 had dropped the oldest turn whole; past its window GPT-6.x works from a summary of the older turns.
- The proxy adds `disableMemory=1` to the Chathub URL **by default** — M365's temporary-chat control. Both halves are verified (§16 F28/F29, `scripts/temporary-chat-probe.mjs`): the live `ConversationId` still retains multi-turn context across turns, and the thread never appears in the Copilot history sidebar. Without it the proxy leaves one saved thread per prompt in the user's history. The trade is that a proxy conversation can't be recovered from the UI afterwards; `M365_SAVE_HISTORY=1` opts back into saved history. M365 stores a temporary chat too, and the history's list has it (below).

### The stored chats: `GetChats` and `DeleteConversation` (2026-12-27)

M365 stores each conversation of M365 Copilot Chat as one of the user's chats, with the chats of the Office apps' agents and of other clients, and `substrate.office.com/m365Copilot/` lists and deletes the chats, with Chathub's token (hypotheses §83 F258). An Office app's history pane uses the same two requests for the chats of its agent (§15).

- **`GET …/GetChats?request=<JSON>`** with `{source, traceId, threadType, productThreadType?, MaxReturnedChatsCount?, syncState?}` answers `{chats: […], totalCountOfSavedChats, syncState, result: {value, message, serviceVersion}, …}`, newest `updateTimeUtc` first. The headers are those of §15's history requests; `X-Scenario` is required (403 without one, 200 with `OfficeWebIncludedCopilot`), and the two routing headers aren't.
- **Which chats.** `threadType: "appchat"` without a `productThreadType` listed the temporary conversations of M365 Copilot Chat and the chats of Word's, Excel's and PowerPoint's agents. `productThreadType: "Word"` narrows it to one app's chats, as that app's pane asks. `threadType: "webchat"` listed the conversations that are not temporary: on a non-premium account, one that a proxy with `M365_SAVE_HISTORY=1` opened was there within 15 s of its turn, and not in the `appchat` list, where the temporary one that another proxy opened 4.4 s after it was. `"bizchat"` answered 200 on both kinds of account and `"coworkchat"` on a premium account, and neither list had a conversation that the `chat` backend had opened. `readCopilotHistory` reads the `appchat`, `bizchat` and `webchat` lists and the lists of the apps that its caller names (`scripts/delete-conversations.mjs` names Word, Excel and PowerPoint), and not `coworkchat`. `source` selected nothing (`officeweb`, `word` and none gave the same list).
- **Which client a chat is of.** A chat has no field that names its thread type. One of M365 Copilot Chat has a `tone` (`Magic`, `Claude_Sonnet`, `Grok_Auto`). One of an Office app's agent has a `copilotReferenceId` and no tone: `WordAgentV2`, `ExcelAgentV2`, `PPTAgentV2-<64 hex digits>`; a chat of Outlook has `OutlookAuditLog`. `readCopilotHistory` takes a chat for one of M365 Copilot Chat only when it names a tone, in whichever list it is, and a chat without a tone that is in none of the app lists that it read counts as a chat of another client, as the chats of Outlook do in the script. The other fields: `conversationId`, `chatName`, `createTimeUtc` and `updateTimeUtc` (ms), `turnState` (`Completed`, `Failed`, `Canceled`, `None`), `threadId`, `plugins`, `latestMessageSequenceId`, and flags. `createTimeUtc` is not always the time of a conversation's first turn: for the conversations with several turns that a premium account's proxies opened from 2026-12-19 on it was a time of whole seconds, 2.0 s or more after the last request began (all but one of them), and for every one of those opened until 2026-12-16 it was 0.5 to 3.3 s after the first request.
- **Pages.** Without `MaxReturnedChatsCount` a page has up to 200 chats, with 1000 up to 1,000, and with 5000 up to 1,100. The number is not exact: a small one (1, 3, 5) was exceeded by one. Each page that had chats had a `syncState`; the same request with that `syncState` gives the next page, and the last page of every list read had no chat and no `syncState`. The server reads a batch of chats and then leaves some out of its answer (a result's message names both, `ChatsReturned=…, ChatsReceivedFromIC3=…`, and the first was the lower one for a page of the long list and for an app's list, and nothing for `bizchat`), so a page can be short and not be the last. `listCopilotChats` reads until a page names no `syncState` or names the one that it was asked with, until three consecutive pages have brought no new chat, and for 1,000 pages at most. Every answer read had `result.value: "Success"`; `listCopilotChats` rejects on another value, so that a list that wasn't read doesn't count as an empty one.
- **Temporary chats are stored.** On a premium account the `appchat` list of 2026-12-27 had every temporary Chathub session (`disableMemory=1`) that the account's recent debug logs record, each with its tone, and the list's oldest chats were temporary ones. Without a manual deletion, a temporary chat is not deleted any sooner than a chat that is not temporary. A turn that M365 refuses itself (`Grok_Auto`, `turnState: "Failed"`) is stored as well. The proxy opens at least one conversation for each client conversation, temporary by default, and another one each time that it sends a request again in a fresh conversation, and deletes none of them.
- **`POST …/DeleteConversation`** `{conversationIdsToDelete: […], source: "officeweb", traceId}` with `X-Scenario: OfficeWebIncludedCopilot` deleted chats of M365 Copilot Chat, temporary and saved: a list read right after the deletion, and 10 s and 30 s later, had none of them. The answer names what it deleted (`conversationIdsDeleted`); it is `Success` with an empty list for an ID that the history doesn't have.
- **A request deletes its conversations one after another, and several requests run at the same time.** On a non-premium account a request that names one conversation took 1.1 s, and one that names many took 0.34 to 0.40 s for each conversation (4 requests of 3 sizes), which is 2.5 to 3.0 conversations a second. With 4 requests at the same time the history deleted 9.8 conversations a second, with 8 it deleted 17 and with 16 it deleted 28. No request was refused, also in a run of the script that deleted a history's conversations at 17 a second.
- **Deleting the chat ends a conversation of the `chat` backend.** On a non-premium account a conversation's second turn, sent 9 s after its chat was deleted, found no history (`numUserMessagesInConversation: 1`), where the second turn of a conversation opened 7 s earlier, whose chat was not deleted, had it (2). The proxy then sends the whole history again in a new conversation, as it does for any conversation that M365 has lost. An Office agent's conversation continues after its chat is deleted (§15).
- `scripts/delete-conversations.mjs` lists and deletes every conversation of M365 Copilot Chat and every chat of the agents of Word, Excel and PowerPoint (`--dry-run`, `--only`, `--since`), 10 a request and 8 requests at once. `scripts/metering.mjs` and the proxy's own turn for a metering map delete the chat that the turn leaves.

---

## 9. The "Disengaged" filter

The single biggest gotcha for agentic use.

When M365 dislikes a prompt — **looks like a jailbreak / prompt injection**, or carries a heavy tool block — it returns a bot message:

> **Update (June 2026, F10):** *raw size alone does not trigger Disengaged.* 2M chars (~500k tokens) of benign filler never disengaged and never raised `dea_violation`. The trigger is **shape** (jailbreak framing, large *tool-block* count), not byte count. Read the "too large" lore below as "too large **and** tool-block-shaped." See `docs/hypotheses.md` F9/F10.

```json
{ "author": "bot", "messageType": "Disengaged",
  "hiddenText": "> Conversation disengaged", "offense": "None" }
```
…and **no answer text**. `offense` is usually `"None"`, so it's not a content-policy block per se — it's a "I'm not going to engage with this" refusal.

**Why it bites agents:** the response has empty content, which is indistinguishable from rate-limiting unless you specifically look for `messageType:"Disengaged"`. Our handler historically retried it as a rate limit (`Please continue.`), which just disengaged again and burned the 600 quota.

**What triggers it (observed):**
- Large injected tool blocks. Empirically: ~1 tool is fine; **~12 tools is borderline** (disengages once, recovers on retry); a full coding-agent toolset (~15+, e.g. opencode's) disengages **persistently**. (opencode's count has since dropped to 9 — see "Trimming a heavy harness" below.)
- Aggressive, jailbreak-shaped instructions: fake `<system>`/`<user>`/`<assistant>` turns, "output ONLY JSON", "STRICT RULES", "never describe your intent". These read as manipulation.

**Mitigations:**
- Keep the **toolset lean** (a handful of tools). Lean harnesses like [pi](https://pi.dev/) stay under the threshold; heavy ones trip it.
- Prefer a **Copilot Studio agent** (§10) whose tool-calling instructions live server-side, so the per-request prompt can be gentle instead of a wall of rules.
- Detect `Disengaged` explicitly and surface it rather than retrying blindly.

### Trimming a heavy harness: opencode

> **Scope:** contributed from outside; everything here is measured against **opencode
> 1.18.18**, not against M365. Whether the trimmed payload actually clears the Disengaged
> threshold is **not** verified — no live tenant was involved. Read it as "how to get a
> heavy harness under the limit", not as a new measurement of the limit.
>
> One number worth re-checking: opencode 1.18.18 offers **9** tools, not ~15 — the count
> has moved across releases. Nine is *below* the ~12 borderline stated above, so on tool
> count alone current opencode may no longer be the persistent-disengage case this
> section describes. What is unambiguous is the size and shape of the prompt around those
> tools (below); whether trimming it is still necessary is a live-tenant question we
> could not answer.

"Keep the toolset lean" is the right instruction, but opencode gives a plugin **no
supported way to follow it**. Measured against 1.18.18:

| Lever | What actually happens |
|---|---|
| `config.tools` from a plugin's `config` hook | Resolved into the config — `opencode debug config` shows it correctly — and then **ignored**. A config disabling eight tools still produced a request offering all nine. |
| `experimental.chat.system.transform` | Fires, accepts a replacement `system` array, and the request still carries the **original** prompt. |
| `agent.<name>.prompt` from the `config` hook | Ignored the same way. |

So the trim has to happen in whatever sits between opencode and this API — a proxy sees
the final OpenAI request and is the only place it reliably lands.

**Most of the payload is a catalogue of things the model cannot use.** On one agentic
turn the system message was 53,676 chars, of which **`<available_skills>` alone was
34,263 (64%)** — an inventory of every skill on the machine. Once the toolset is trimmed
there is no `skill` tool left to invoke any of them, so it is pure weight advertising
capabilities the model does not have. Dropping that block and the harness persona prose,
and cutting 9 offered tools to 4, took the same turn to **1,853 chars**.

Two traps for anyone else doing this:

- opencode injects `AGENTS.md` and global rules **as prose** inside the system message,
  under an `Instructions from: <path>` line — not in a structured block. A "keep only the
  `<tag>` blocks" rule silently deletes the user's own project rules.
- opencode 1.18.18 ships **`apply_patch`** as its editing tool where other versions ship
  `edit`/`write`. A name-based allowlist that covers only one of those leaves the model
  unable to edit files at all, with only the shell to fall back on.

---

## 10. Tool calling & Copilot Studio agents

M365 Copilot has **no native `tool_calls`**. We emulate it:

1. Inject tool definitions into the prompt as compact text.
2. Instruct the model to emit a JSON object `{"tool":"name","arguments":{…}}` (a fenced ```` ```json ```` block is fine — `parseToolCalls()` strips the fence).
3. Parse that back into OpenAI `tool_calls`. A synthetic `reply` tool lets the model return plain text in the same channel.

**The catch:** with prompt-injection alone, M365 **ignores the instructions and answers in prose, or hallucinates tool *results*.** The thing that actually makes it comply is a **server-side system prompt**, delivered via a **Copilot Studio agent**.

> Empirically, the JSON *format* (bare vs ```` ```json ```` vs ```` ```tool_call ````) barely matters — all ~3/3 compliant **with the agent on**. The agent is the lever, not the syntax.

### Model behaviour under tool calling (measurement traps)
Two behaviours of the chat-tuned model distort any naïve "is it tool-calling yet?" read:

- **It hallucinates success on *fakeable* tasks.** Asked to do something it can answer from
  its own knowledge (write fizzbuzz, count lines), the model emits a confident *"created and
  ran it"* prose claim with **zero tool calls** — it "knows" the answer, so it shortcuts the
  loop. It only reliably calls a tool when the task is **unfakeable** — when proceeding
  *requires* real file/command state it cannot guess (fix a bug it must read first, find a
  value in a file, edit an exact config). So a compliance scoreboard built on fakeable tasks
  flatters the model; weight the unfakeable ones (`needsTool` in `scripts/bench/tasks.mjs`).
  This is the §9 F-series "create-from-scratch still fakes it" gap.
- **The harness's own system prompt changes compliance.** The same model is *more* compliant
  under the bench's short, blunt system prompt than under pi's longer, polished assistant
  prompt — a strategy can score well on the bench and still confabulate turn-1 ("I can't
  access the files, please paste them") under real pi (§9 F14). Consequence: the bench picks
  the *direction*, but a win isn't real until a live **pi/openclaw** run confirms the model
  actually drives the loop end-to-end.

### Creating the agent (`agent.ts`)
1. **Discover the environment** via the BAP API:
   `GET https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/environments/~default?api-version=2023-06-01`
   → `name` like `Default-<tenantGuid>` or a bare environment GUID.
2. **Build the Power Platform host.** Strip dashes and lowercase the ID. Use the `default` host prefix only when the name starts with `Default-`; a bare GUID has no prefix. Power Platform splits the ID across **two DNS labels**: everything but the last two characters, then those two characters as a label of their own —

   ```
   [default]<envId[..-2]>.<envId[-2..]>.environment.api.powerplatform.com
   ```

   e.g. `…9a0eeaa273df` → `default…9a0eeaa273.df.environment.api.powerplatform.com`.

   **This was previously documented (and implemented) as a hardcoded `.df.` plus a "trim the last 2 characters" DNS quirk.** That is wrong, and it was invisible here because this tenant's env ID *ends in* `df` — so the trimmed candidate landed on the correct host by coincidence. Any tenant whose env ID ends in something else got two names that don't resolve, and provisioning failed outright. Measured (@FreemindTrader, [#8](https://github.com/cramt/m365-copilot-proxy/issues/8)): for an ID ending `df` the old and new forms hit the same host (200, byte-identical bot list); the full-length label `ENOTFOUND` either way. Implemented in `getEnvironmentUrl()`.
3. **Create a bot** via the Copilot Studio `minimalBots` API (`…/copilotstudio/minimalBots/api?api-version=2022-03-01-preview`), with the tool-calling instructions as the GPT component's `instructions` text.
4. **Publish** it → returns a `TitleId`. A `CopilotExtensibilityNotEnabled` denial during creation or publication is treated as a tenant-policy block for the process lifetime: subsequent resolution returns no agent, including forced refresh. A policy-denied publish is not deleted and recreated; ordinary publish failures retain the existing delete-and-recreate recovery. Restart after the policy changes.
5. The usable **agent id** is `T_{titleId}.{botId}.gpt.default`, cached in `~/.config/opencode-m365/agent-id.json`.

### Referencing the agent in a chat turn
Instead of `plugins`, set on the chat message:
```json
"threadLevelGptId": { "id": "<agentId>", "source": "MOS3" },
"gpts": [{ "id": "<agentId>", "source": "MOS3", "version": "1.0.0",
           "clientOverrides": { "capabilities": [], "deepResearchModels@odata.type": "Collection(String)" } }]
```

### Versioning the agent by instructions hash
The agent's instructions are **baked in at create time** and can't be cheaply updated in place (the update API needs a `changeToken` only returned by *create*; `updateBotInstructions()` is dead code). So instead of editing in place, the agent is **versioned by name**:

- Name = `m365-tool-agent-<hash>`, where `<hash>` = first 8 hex of `sha256(getAgentInstructions())`.
- `getOrCreateAgent()` computes the wanted name, looks for it via `listBots`, and **creates a fresh agent** if absent (instructions are baked into `createBot`). The local cache (`agent-id.json`) stores `instructionsHash`; a mismatch forces a rebuild.
- Stale `m365-tool-agent-*` bots are **never deleted** — we removed the cleanup pass entirely (multi-host safety, see below). A few orphaned lightweight bots per instruction change are harmless.
- Hosts sharing a tenant compute the **same name for the same instructions**, so they converge on one agent with no coordination.
- **Empirically verified:** Copilot Studio reflects the `displayName` we set → `shortBotName` **byte-for-byte** (hyphens, length, case all preserved), which is what makes name-based lookup reliable.

> ✅ Multi-host footgun (resolved by design): editing the instructions changes the hash, so a host on the new build creates a new agent — but it **never deletes the old one**, so hosts still running the old build keep working. (This is *why* there's no cleanup: the previous deletion pass would pull an in-use agent out from under another host mid-conversation.)

> ⚠️ **The deleted-agent trap (observed live, June 2026; now largely moot).** This was *caused* by the cleanup pass, which has since been **removed** — agents are never auto-deleted, so this trap can now only occur if a bot is deleted manually. Kept for diagnostics. A long-lived host (e.g. the systemd service) resolves its agent **once** at first request and keeps the id in memory for the whole process lifetime — `ModelSession.cachedAgentId` is only set when `=== undefined`, and `reset()` does **not** clear it. So a host **cannot self-heal**: once its agent is deleted from the tenant, every subsequent request keeps sending `threadLevelGptId` pointing at a **bot that no longer exists**, and M365 returns an **instant empty reply** (`hasContent=false`, `throttle=null`, ~0.7 s). Symptoms: plain chat hangs (old builds retried empties forever; see quirk #16), tool chat reports a bogus **"rate limited"**. Meanwhile the browser UI works fine because its session is independent of this agent/token state, and `getToken()` is healthy — which makes it look like a token/throttle problem when it is neither.
>
> **How to tell it apart:** an empty reply with `throttle: null` returning in well under a second is a dead/invalid agent, **not** throttling (real throttling carries `throttle.current >= throttle.max`). Confirm by listing tenant bots (`scripts/listbots-probe.mjs`) and checking the host's `agent-id.json` `botId` is still present.
>
> **Immediate fix:** restart the host (`systemctl restart m365-copilot-proxy`) — it re-resolves/recreates the agent at startup. **Avoid recurrence:** now automatic — agents are never auto-deleted, so an agent only disappears if someone deletes it by hand. **Durable code fix:** clear `cachedAgentId` on an empty reply (and in `reset()`) so the next `run()` re-resolves the agent and the host recovers without a restart.

### Agent types: declarative (`minimalBots`) vs Studio/Dataverse — and why you can't bind a model
A natural idea is "give each model its own agent with the right system prompt." **You can't, with our agent type.** Reverse-engineering the real Copilot Studio UI (drive it with Playwright, capture its network — see `scripts/studio-dig.mjs`) shows there are **two different species of agent**:

| | **Declarative agent (ours)** | **Studio / PVA bot** |
|---|---|---|
| Created via | `copilotstudio/minimalBots/api` | Dataverse + `powervirtualagents/bots/<id>/api/botcomponents` |
| Stored in | M365/MOS3 declarative-agent layer | **Dataverse** (`<org>.crm4.dynamics.com/api/data/v9.2/bots`) |
| Plugs into BizChat | ✅ (this is the whole point) | ❓ (untested) |
| Has a **model field** | ❌ none (only `aISettings.useModelKnowledge` + `gptCapabilities`) | likely (the Studio "model picker" targets these) |
| Shows in `bots` Dataverse table | ❌ (table is **empty** for us) | ✅ |

Evidence (`scripts/dataverse-bot-probe.mjs`, with a `<org>.crm4.dynamics.com/.default` token):
- `GET bots(<ourBotId>)` → **404, "Entity 'bot' Does Not Exist"**.
- Listing **all** Dataverse `bots` → **0 rows**. Our `minimalBots` agents simply aren't Dataverse bots.
- Copilot Studio *does* ship an agent-model feature — its ECS config (`ecs.office.com/config/v1/CopilotStudio`) exposes `displayModelPicker=true`, `AgentModelSelectionV2`, `isReasoningCardEnabled=true`, even `cuaAnthropicModels` with `modelHint: "sonnet4-6"/"opus4-6"`. But that picker operates on **full Studio/Dataverse bots**, which we neither have nor create.
- `msdyn_aimodels` exists but is **AI Builder** (invoice/receipt/sentiment/OCR models), unrelated to the Copilot chat LLM.

**Conclusion:** our declarative agent has **no model knob**. The model is *only* the BizChat chat-layer `tone` (§5). Pairing our declarative agent with a non-default **reasoning** tone is an **unsupported combination** — the reasoning pipeline (`contentOrigin: "DeepLeo"`) meta-reasons over the injected prompt instead of obeying it (it will literally critique your few-shot, echo the `{"tool":"<tool_name>"}` template verbatim, and reason itself *out* of using tools). The agent is still attached (`threadLevelGptId` rides along, response is tagged `3PDeclarativeAgent`) — it just loses its grip under a reasoning tone.

**Open frontier:** create a *full* Studio/Dataverse PVA bot (which *can* bind a model) and test whether it's reachable over the same BizChat WS. Different APIs (Dataverse write + PVA `botcomponents` + a different publish path) and unknown BizChat compatibility — filed as the next experiment, not yet done.

---

## 11. Quirks cheat-sheet

| # | Gotcha | Where |
|---|---|---|
| 1 | Token goes in the **WS URL query**, not a header | `copilot.ts`/`session.ts` |
| 2 | Node native `fetch`/`WebSocket` fail; use `ws` + browser `Origin`/`User-Agent` | `session.ts` |
| 3 | Frames terminated by `0x1E` (RS); multiple per WS message | everywhere |
| 4 | **Metrics frame required** in the same send as the chat frame | `sendChat()` |
| 5 | Model chosen by `tone` string, not model id | `MODEL_TONES` |
| 6 | `nativeclient` redirect bounces to `/common/wrongplace`; scrape `code` from the request | `runBrowserLogin()` |
| 7 | Hidden duplicate password inputs on the AAD page | `fillVerified()` |
| 8 | `Disengaged` returns empty content (≠ rate limit) | §9 |
| 9 | Tool calling needs a Copilot Studio agent | §10 |
| 10 | Power Platform env host needs last-2-chars trimmed to resolve DNS | `getEnvironmentUrl()` |
| 11 | 600 messages **per conversation**; reuse + delta to conserve | §7/§8 |
| 12 | Only bot messages **without** `messageType` are real content | `handleMsg()` |
| 13 | **Reasoning tones** (`*_Reasoning`/`DeepLeo`) meta-analyze the prompt and disengage; only `magic` + the chat tones (`*_Chat`, which replaced the retired `*_Quick`) work with the agent | §5/§10 |
| 14 | Our `minimalBots` agents are **not** Dataverse bots (that table is empty) and have **no model field** — can't bind a model | §10 |
| 15 | Agent is **versioned by name** (`m365-tool-agent-<sha256-prefix>`); editing instructions auto-provisions a new one + cleans up old | §10 |
| 16 | Empty reply ≠ rate limit unless throttle is at-limit; otherwise fail fast (don't burn 60s of retries) | `handler.ts` |
| 17 | M365 invents `{"confidence":N}` / `{"final":"…"}` JSON and batches calls + premature `✅ SUCCESS`; proxy strips them + enforces one call/turn | `tools.ts`/`handler.ts` |
| 18 | **Deleted-agent trap:** a long-lived host caches its agent id for life (`reset()` won't clear it) and can't self-heal when its bot is cleaned up; dead agent → instant empty reply (`throttle:null`, ~0.7s) misread as "rate limited". Restart, or clear `cachedAgentId` on empty | `model.ts`/§10 |
| 19 | **Cancel** = send `{"type":1,"target":"stop","invocationId":"1","arguments":[{}]}` then close; server acks `type:3` and wipes the partial answer. Still costs 1/600; context persists. **Proxy now sends this on client-abort** | §6/F11 |
| 20 | **I/O is asymmetric:** input is retrieval-backed ≥500k tokens (benign size never Disengages); output soft-caps ~3k tokens by *concluding early*, not truncating — so big writes look complete but aren't. Proxy advertises 128k window + emits `finish_reason:"length"` near the cap | §6/F9/F10 |
| 21 | **The agent overrides `tone` → GPT-5** (June 2026). A non-default tone (Claude, `*_Reasoning`) only takes effect with NO agent attached; with the agent it silently routes to GPT (or Disengages on heavy tool prompts). Proxy attaches the agent only for tool requests. **2026-10-01: account-dependent. Premium gets Claude through the agent; non-premium gets a dead route. `Gpt_6_Reasoning` is dead with the agent on both, so its tool requests now go agent-less too** (`toneUsesToolAgent`, #41; hypotheses §22). **`Gpt_6_Sol_Reasoning` takes the agent on premium only; the proxy learns which from the dead route's `InternalError` and falls back agent-less** (`PREMIUM_ONLY_AGENT_TONES`, #23; hypotheses §23). **`Gpt_61_Sol_Reasoning` splits the same way** (hypotheses §27 F68). Since November 2026 a non-premium account is refused Claude and these three GPT-6 tones by licence, with the agent or without it (§5) | §5/§10 |
| 22 | **`tone` is server-validated** (unknown → `type:3` error), so an accepted tone is real. `Claude_Sonnet` = real Claude Sonnet 4.5; `Gpt_5_5_*` current gen; `Claude_Reasoning` accepted but actually GPT | §5 |
| 23 | **Code interpreter is real:** `cwc_code_interpreter*` optionsSets + `GeneratedCode` msg type → genuine server-side Python execution. Proxy enables it on the agent-less path. **GPT-6 Sol runs `bash -lc …` in a sandbox (`/mnt/data`, `/home/oai`) agent-less even without those optionsSets** (hypotheses §23 F50) | §5 |
| 24 | **`optionsSets` was sent empty** — leaves code-interpreter/memory/custom-instructions/image off the table. Reference impls (PyRIT, kuchris) populate it | §5/hypotheses §8 |
| 25 | **`scenario` gates the model list.** `Gpt_6_Astra_Reasoning` (and previously `Gpt_6_Reasoning`, which on 2026-12-15 served `GPT 5.5` `2024-06` on both scenarios, §72) is a dead route on `OfficeWebIncludedCopilot` and a real model on `OfficeWebPaidCopilot`, and so was `Claude_Opus` agent-less until October 2026 (on a premium account it is now Opus 4.8 on the included one, Opus 5.5 on the paid one, §36). `licenseType: Premium` rides along but unlocks nothing by itself. Proxy derives it per-turn from the model ID. The scenario can also change which model a tone is: `Claude_Sonnet` is Sonnet 4.6 included and Sonnet 5.6 or 5.5 paid, by account (§80 F246; Sonnet 5, now `Claude_Sonnet_5`, until 2026-10-06), and `Gpt_62_Chat`, `Gpt_62_Sol_Reasoning` and `Gpt_62_Astra_Reasoning` downgrade on included and reach their 2026 models on paid (§71–§72). The gate says nothing about metering — GPT-6 and Sonnet 5 are gated but not separately budgeted | §5 |
| 26 | **Priority-access caps — Opus 5.5 (40 turns/day, 75/week) and the paid Sonnet, 5.6 or 5.5 by account (80/day, 150/week), one per turn** — end the turn with `result.value: "OutOfCredits"` and a refusal that is NOT streamed — it exists only in the final item — so a stream reader sees an empty turn and every generic guard misreads it. Read the result; the proxy 429s, remembers it per budget until the reset (midnight UTC; weekly: Monday — though the paid Sonnet's weekly key has reset daily, hyp §30), and can fall back (`M365_OPUS_FALLBACK_MODEL`, `M365_SONNET_FALLBACK_MODEL`). Turns over StreamHub spend them without reporting a `metering` map, except `Claude_Auto` turns, which spend none (`claude-auto`) | §5, hyp §15, §24 F59, §26, §62, §80 F246 |
| 27 | **The final text loses `[word]:`.** M365's post-processing deletes a bracketed word, the colon after it and the whitespace after that from a message's final snapshot — in code blocks too, and not every occurrence: `[regex]::Replace(` → `:Replace(`, `if row[col]:` + newline + indent → `if row` glued to the next line, `{[key]: 1}` → `{1}`. Dotted names (`[IO.File]::`), `[x] :` and brackets without a colon survive. Both transports, every model tried. The token deltas carry the model's own text; a short reply may have none. The proxy restores from the deltas (`restoreStrippedBrackets`), asks PowerShell for full dotted type names, and doesn't run a PowerShell call left with `:Member(` | hyp §40 F111 |

---

## 12. Source map

| File | Responsibility |
|---|---|
| `packages/core/src/auth.ts` | MSAL PKCE, silent refresh, automated Playwright login, token-for-scope |
| `packages/core/src/copilot.ts` | One-shot WS chat, `decodeJwt`, `MODEL_TONES`, `VARIANTS` |
| `packages/core/src/session.ts` | Stateful `CopilotSession` (reconnect per turn, reuse ids), SignalR frame handling |
| `packages/core/src/model.ts` | `ModelSession` — auth + agent + conversation continuity, string-in/stream-out; `TurnSession`, what the handler drives |
| `packages/core/src/backends.ts` | Backends (`chat`, `cowork`, `code`, `word`, `excel`, `ppt`), `M365_BACKENDS`, model IDs with suffixes, measured windows |
| `packages/core/src/aether.ts` | `AetherSession` — a Cowork or Code conversation on the agent runtime (§14) |
| `packages/core/src/augloop.ts` | `AugLoopConnection` — a session with AugLoop: token, annotation activations, keepalive, reconnect, signals, asks for annotations, uploads into the session's store (§15) |
| `packages/core/src/office-agent.ts` | `OfficeAgentSession` — a conversation with an Office app's Copilot agent on AugLoop, on the app's workflow (the OfficeAgent workflow for Word and Excel): the model contract, a turn's annotations, the chats in Copilot history (§15) |
| `packages/core/src/word-agent.ts` | What is Word's own: its session's client and flights, its picker's models and the allowance each counts on, its Chat mode, the document it is given (§15) |
| `packages/core/src/excel-agent.ts`, `excel-flights.ts` | What only Excel's agent has: its session's client and flights, its models and the allowance each counts on, the fields that its chat signal carries, and the answers to the functions that the agent asks the client to run (§15) |
| `packages/core/src/powerpoint-agent.ts`, `powerpoint-flights.ts` | What only PowerPoint's agent has: its workflow, its session's client and flights, the blank presentation, its models and the allowances that two of them have (§15) |
| `packages/core/src/metering.ts` | What is left of the allowances of an Office app's agent, under the names that `METERED_BUDGETS` gives their counts (for Word's allowances the keys of Chathub's metering map): the counts of the app's model contract and of the maps, less the turns answered since (the two counts of PowerPoint's agent stay as the contract last named them), and when a turn is sent for a map (§15) |
| `packages/core/src/copilot-history.ts` | The user's Copilot history: `GetChats` page by page, `DeleteConversation`, and the chats of the `appchat`, `bizchat` and `webchat` lists and of the lists of the apps that a caller names, by client (§8) |
| `packages/core/src/agent.ts` | Copilot Studio agent create/publish, BAP env discovery |
| `packages/core/src/schemas.ts` | Zod schemas for SignalR frames & JWT claims |
| `packages/proxy-lib/src/handler.ts` | OpenAI ↔ M365 translation, `SessionPool`, delta mode, tool-call parsing, one-call-per-turn, empty-response fail-fast |
| `packages/core/src/tools.ts` | Tool-definition prompt, real-tool few-shot, `parseToolCalls` (bare + fenced, strips `confidence`/`final`) |

### Reverse-engineering probe scripts (`scripts/`, read-only)

| Script | What it digs |
|---|---|
| `listbots-probe.mjs` | Dumps `minimalBots` list — shows `displayName`→`shortBotName` round-trip, existing agents |
| `agent-model-probe.mjs` | Full `minimalBots` agent definition; hunts for a model field (there is none) |
| `agent-tone-probe.mjs` | `tone-probe` with the tool agent attached: which tones the agent lets through, judged by self-ID + the `3PDeclarativeAgent` tag. Results depend on the account, so it prints and saves which account ran it. `--baseline` adds the agent-less comparison; `--tones=X,Y@paid` narrows the sweep. 1 thread per cell |
| `studio-dig.mjs` | Logs into the real Copilot Studio UI (Playwright + TOTP) and **captures every API call** → revealed Dataverse + PVA + ECS layers |
| `dataverse-bot-probe.mjs` | Queries Dataverse (`<org>.crm4.dynamics.com`) directly — proved our agents aren't Dataverse bots |
| `proxy-verify.mjs` | End-to-end proxy check (`--agent --multiturn --manytools`) — reproduces disengagement, verifies the tool loop |
| `frame-dump-probe.mjs` | Sends one chat turn and dumps every field of every WS frame; flags token/usage-shaped keys/values. Hunts for hidden metrics. |
| `tool-compliance-experiment.mjs` | A/B harness over prompt variants × prompts. Scores tool-call compliance and Disengaged rate per variant. Burns ~30 messages. |
| `usage-endpoint-hunt.mjs` | Sweeps Sydney/Power Platform/BAP REST endpoints looking for token-usage / context-window data outside the WebSocket. |
| `variants-bisect.mjs` | Bisects the 40-flag `VARIANTS` query-string list to find which flag controls Disengaged / streaming routing. ~10 messages per target. |
| `toolformat-experiment.mjs` | Older tool-format A/B (bare JSON vs ```` ```json ```` vs ```` ```tool_call ````); kept around for reference. |
| `office-agent-probe.mjs` | Sends single turns to an Office app's Copilot agent over AugLoop (Word's agent, or with `--app excel` or `--app ppt` the agent of that app), by picker entry or any ID to send as the turn's model (`selectedModel`; `agentModelType` in a turn of PowerPoint's agent), at a reasoning level, in the pane's Chat mode or without it, with a session flight changed or a field added to the signal; `--contract` reads the model contract and `--history` lists the app's chats, both without a turn (§15). |

Run unsandboxed with `CHROMIUM_PATH` set and `M365_NO_INTERACTIVE=1`. They reuse the stored MSAL cache / automated login. Output (screenshots, captured network) lands in `scripts/*-out/` (gitignored).

### Frame dumping at runtime (`M365_DUMP_FRAMES=1`)

When set, `CopilotSession` appends every WS frame (both `send` and `recv`,
both raw chat invocation and bot updates) to
`~/.config/opencode-m365/frames/<requestId>.ndjson` (`M365_FRAME_DIR` names
another directory, relative to `~/.config/opencode-m365/`). Use this in production
to catch a regression mid-flight: ship the suspect NDJSON to a dev box and
diff against a known-good capture. Negligible overhead since the data is
already in memory. An AugLoop session (§15) writes its frames, without its tokens,
to `augloop-<sessionId>.ndjson` in the same directory.

---

*If a future reader finds any of this is now wrong: M365 Copilot is an undocumented,
first-party-only surface and Microsoft changes it freely. Re-capture a real session
from `m365.cloud.microsoft` (browser devtools → WS frames) and diff against the above.*

---

## 13. StreamHub — the new web client's transport (Nov 2026)

The new web client (`copilot.cloud.microsoft`) doesn't use Chathub. Not every user gets it: on Nov 23
2026 some users' client at the same address still sent its turns over Chathub (hypotheses §45 F120).
The new client talks to

```
wss://substrate.svc.cloud.microsoft/m365Copilot/StreamHub/{oid}@{tid}?{query}
```

with the same SignalR JSON protocol, `0x1E` separators and Sydney token (`access_token=` in the
query). The proxy sends a turn this way under `M365_TRANSPORT=streamhub` (`getTransport`,
`session.ts`), and so does the probe helper `scripts/_probe-chat.mjs`, under the same variable or
with `transport: "streamhub"`. Observed 2026-11-11 on a premium account; hypotheses §40. A non-premium
account gets no answer under the `officeweb` scenario on either transport, whatever the model, and is
served under `OfficeWebIncludedCopilot`, which `M365_SCENARIO` selects for the proxy and the probes
(hypotheses §49 F145). On Nov 20 2026 every model got `InvalidCopilotLicense` there (§5). Since Nov 23
a tone without its own licence gate (`Gpt_5_5_Chat`, `magic`) gets a turn that ends `Success` with no
text and no `errorCode`, on either transport, whose only bot messages are an EarlyProgress one and, on
Chathub, an empty `ReferencesListComplete` one. A Claude or GPT-6.x tone gets its model refusal, as on
the included scenario (§5; hypotheses §61 F170).

**Query string** (the client's order): `chatsessionid`, `XRoutingParameterSessionKey` (the user's `oid`:
a browser can't set the Chathub header), `clientrequestid`, `X-SessionId`, `disableMemory=1` for a
temporary chat (as on Chathub), `access_token`, `variants`, `source=officeweb`, `product=Office`,
`agentHost=Bizchat.FullScreen`, `licenseType`, `isEdu=false`, `agent=work`, `scenario=officeweb`.
Headers: `Origin: https://copilot.cloud.microsoft` and a browser `User-Agent`.

- **`variants` must include `streamhub11`.** It turns on the items that bracket a turn
  (`request_pending`, `request_start`, `answer_complete`, `request_end`). Without it the answer
  streams but nothing ends the turn, and the socket idles on pings. The client sends 261 flags; the
  proxy sends its Chathub list plus `streamhub11` and `feature.enablestreamhubstop`.
- **`scenario=officeweb` for every model.** Under `OfficeWebIncludedCopilot`, StreamHub refuses
  `Gpt_61_Sol_Reasoning` with `InputTokenLimitExceeded` exactly as Chathub does; under `officeweb` it
  serves it. `licenseType` changed nothing (`Claude_Sonnet` is Sonnet 5.5 under `officeweb` with
  `Starter` or `Premium`). The scenario-picked models collapse: under `officeweb` `Claude_Sonnet` is
  Sonnet 5.5, not 4.6.

**Client → server**, after the handshake:

```jsonc
{"type":6}
{"arguments":[],"invocationId":"1","streamIds":["0"],"target":"stream","type":4}   // opens the server stream
{"invocationId":"0","type":2,"item":{"type":"subscribe","topicId":"/conversations/<cid>","action":"create","noteId":"<uuid>"}}
{"invocationId":"0","type":2,"item":{"type":"chat_request","topicId":"/conversations/<cid>","noteId":"<uuid>","chatStreamRequest":{…}}}
```

- `subscribe` carries `action: "create"` on **every** fresh socket, a resumed conversation included
  (that's what the client does after a reload). Without it a follow-up turn got no reply at all.
- `chatStreamRequest` is Chathub's chat argument, reshaped: `conversationId` and `requestId` move in,
  `streamingMode: "ConciseV2"`, `clientInfo.clientPlatform: "ccmcopilot-web"` (also inside `message`),
  `gpts: [{id: "bizchat-as-gpt-scenario", source: "BuiltInAgents"}]`, plus the usual `optionsSets`,
  `allowedMessageTypes`, `plugins`, `tone`. An unknown tone is rejected as a note (below). A declarative
  agent in place of the built-in one (a MOS3 `gpts` entry and `threadLevelGptId`, as on Chathub) isn't
  applied: the turn is answered as plain chat (hypotheses §49 F144).
- **Work IQ.** That `gpts` entry and the `officeweb` scenario are the web client's Work IQ switch, on by
  default: M365 then searches the user's work files (OneDrive, SharePoint) on its own and answers from them,
  `sourceAttributions` naming them. With the switch off the client sends no `gpts`, no connectors, and the
  `OfficeWebPaidCopilot` scenario, and the search is gone. `M365_WORK_IQ=0` sends the proxy's turns that way
  (hypotheses §64 F182).
- Stop: `{"type":"stop","topicId":"/conversations/<cid>","turnId":"<requestId>","requestId":"<requestId>","reason":"ClientRequested"}`
  as an item on stream `"0"`.

**Server → client:** type-2 items on invocation `"1"`.

| item | carries |
|---|---|
| `network_info` | the client's IP prefix (none came on Nov 20, hypotheses §49 F141) |
| `request_pending`, `request_start` | the echoed user message; the turn started |
| `message_part` | `argument` = what a Chathub `update` invocation carried (below) |
| `answer_complete` | the answer is done |
| `request_end` | `outcome.category`: `Success`, or e.g. `InvalidRequest` with `code: "InputTokenLimitExceeded"`, `message`, `error` (the server exception). A model the account isn't licensed for (§5) ends the turn at `request_end` alone, with no `message_part`: `ForbiddenRequest`, `code: "ClaudeUnavailableForLicense"` or `"PremiumModelUnavailableForLicense"`, the refusal in `message` (hypotheses §49 F146) |
| `error` | a rejected note: `errorCategory: "InvalidRequest"`, `errorCode: "InvalidNote"` (an unknown tone). No `request_end` follows; the server holds the socket ~120 s, then a type-7 close |

`message_part.argument` shapes:
- `{messages}`: Progress messages, the user echo, the final snapshot of a short answer
  (`isLastUpdate`), and an `EndOfRequest` message whose `author` is `null`. A chain-of-thought message
  (§6) comes this way, its whole text again each time it grows, and isn't restated at the end of the turn.
- `{throttling}`: the message cap. It carried no `metering` in any observed turn, under
  `OfficeWebPaidCopilot` too (the web client also asks for `MeteringInfo` messages; not tried), so the
  proxy can't read priority-access allowances on StreamHub. The turns still spend the budgets, except
  `Claude_Auto` turns (§5, *priority access*; hypotheses §62).
- `{cursor, messages}`: names the message the next deltas extend, and **restates it**, usually as `""`.
- `{w: "…"}`: a delta — Chathub's `writeAtCursor`, renamed.
- `{patches, isLastUpdate}`: JSON patches (suggestions, metadata).

A long answer streams as deltas, then a second cursor frame restates the same message as `""` and one
`w` delivers the **whole** text again. Folding that restatement in with keep-the-longest snapshot folding
duplicates the answer, so StreamHub replaces the message at every cursor frame (`TurnTextComposer.restart`),
and the composed text is authoritative when the turn ends. (Since Dec 2026 Chathub also sends an empty
second cursor restatement followed by full-text `writeAtCursor` deltas, so the proxy restarts the message on
empty Chathub cursor frames too; §6, #225.)

Subscribing to an existing conversation **replays its earlier turns' items**, `request_end` included.
Every item carries the `requestId` it belongs to; keep to this turn's (the server echoes the request's
id as sent).

**Not StreamHub: Cowork and Code.** The web app's Cowork and Code tabs run an agent runtime (Copilot
Studio): a message is queued over REST and the run streams back as server-sent events. See §14.

---

## 14. The agent runtime — Cowork and Code (Nov 2026)

The web app's Cowork and Code tabs run on an agent runtime (a Copilot Studio "island", `Aether` in its
scripts). The proxy uses it as two more backends, `cowork` and `code` (`M365_BACKENDS`,
`packages/core/src/aether.ts`). Observed 2026-11-18/19 on a premium account; hypotheses §48.

**Token.** Scope `6ab48b67-cd74-4ad4-81af-5932984589be/access_as_user`, which the proxy's MSAL client gets
silently (`getTokenForScope`). Every call sends it as a Bearer with `x-tenant-id` (`tid`) and `x-user-id`
(`oid`).

**Endpoint.** `GET https://cowork.us-ia888.gateway.prod.island.powerapps.com/v1/routing` returns the
user's cluster, `{"endpoint": "https://mcsaetherruntime-eus2.us-ia302.gateway.prod.island.powerapps.com",
"geo": "unitedstates"}`. `M365_AETHER_ENDPOINT` overrides it.

**Headers** on a conversation's calls: `x-cowork-host-type: officeweb:web`, `x-copilot-timezone`,
`x-request-id`, `x-conversation-id`, `x-container-config`, and for Code `x-container-type: copilot`.

| | Cowork | Code |
|---|---|---|
| session key | `<uuid>` | `code-<uuid>` |
| `conversationId` (header and body) | `<tid>:<oid>:<uuid>` | `code-<uuid>` |
| `x-container-config` | `renderUi=true;durableArtifactsEnabled=true;acceptLanguage=en-us;model=<id>:copilot`, plus `;reasoningEffort=<level>` when set | `appGenerationEnabled=true;appGenerationConnectorsEnabled=true;model=<id>;reasoningEffort=<level>` (`medium` by default) |

On both tabs the proxy sends a level the model's catalog entry lists in `supported_effort_levels`
(`runtimeEffort`): Codex's `ultra` goes as the model's highest, and an unlisted level is lowered to the highest
listed level below it, or raised to the lowest listed level when none is below it. Without the catalog (it
didn't answer within 10 s, or lists no levels for the model) the request's level goes as it is, `ultra` as
`max`.

**A turn** is three calls:
1. `POST /v1/prewarm` with `{}`: 200 `{"status":"accepted"}`. Once per conversation, as the web app does.
2. `POST /v1/messages` with `{content: [{type: "text", text}, …], conversationId, messageId, queue: true,
   role: "user"}`: 202 `{id, messageId, conversationId, streamId, status: "accepted"}`. A text item holds
   at most 1,000,000 characters; longer text goes as several. `id` (`1795113760540-38`) is the message's
   place in the conversation's event stream.
3. `GET /v1/subscribe` with `accept: text/event-stream` and `last-event-id` set to that `id`: the events
   from the message on (from `0-0`, every turn's). CRLF lines; most events carry `id: seq:<n>`; an empty
   keep-alive comes every 30 s.

The server keeps the conversation: a follow-up sends only its new message, and is cheaper (cached).

**Attachments.** The first-party client uploads files with multipart field `file` to
`POST /v1/conversations/<conversationId>/files?conflict=error`, using the same
conversation/config/auth headers as its messages. `<conversationId>` is the full
Cowork `tid:oid:uuid` or Code `code-uuid`, not Cowork's short session key.
The HTTP 200 reply includes `file_id`, `filename`, `size_bytes` and `workspace_url`.
The next `/v1/messages` request includes `{type: "attachment", workspaceUrl: <workspace_url>}`
alongside its text item. Images are uploaded as files too, not inline `image_url` items. The upload takes a
flat file name, no folders: `m365-copilot-api review` sends `src/a.ts` as `src__a.ts` (Dec 4).
Verified Nov 21 on one premium account with GPT-6.2 Sol (`gpt-6.2-sol-substrate`):
PNG, TXT, PDF, DOCX and XLSX all uploaded and their hidden validation codes were
read correctly on both backends (one turn each, 5/5 files per turn; hypotheses §48 H48b).
This verifies file ingestion, not direct native vision on every model or arbitrary
file-format support. `AetherSession.run` still does not forward these inputs, so
the proxy continues advertising Cowork/Code as text-only until that adapter is implemented.

**Turn events.**

| event | `data` |
|---|---|
| `session` | the session (no `id:`) |
| `u`, `q` | the user message; it was queued (`mid`, `eid`) |
| `rl` | the run: `{st: "started", mid}`, then `{st: "ok"` or `"fail", mid, tc, code, err}`. `tc` counts the runtime agent's own tool calls |
| `dx` | `{t}`: a text delta, with no `mid` (an earlier run still going streams into the same subscription, so count them only after this message's `rl started`) |
| `fr` | `{stop, mid: "<messageId>:<n>:<hex>", content}`: an assistant message's final text |
| `uv` | `{type: "session_stop", id: "<messageId>:…", reason}` |
| `cq` | `{d, m, t, r}`: a charge, `d` Copilot credits for model `m` on message `r`. `t` is the message ID for the title call and the run's own ID for the model's calls; the run's charge lands within milliseconds of `rl ok`, before or after it |
| `error` | `{code, err, retry, sev}`, e.g. `engine.v2_refusal` "This request couldn't be completed. Please send your message again." |
| `uq` | `{b, r, k, rs}`: the monthly entitlement, after `rl` |
| `ts` | `{tid, tn, d, inp, it}`: the runtime's agent starts a tool call of its own: `tn` the tool (`mcp__core__web_search`, `mcp__core__web_fetch`, `Bash`, …), `d` what it's for (the query, the URL, a command's description), `inp` its JSON input. The proxy sends `tn` (prefix dropped) and `d` to the client as a `reasoning_content` line, from this run's `rl started` on |
| `tx` | `{tid, tn, dur, ok, d, wr}`: that call ended; `wr` holds a web call's results |
| `tho` | `{kind: "tool_call", tool}`: just ahead of a `ts` |
| `th` | `{c}`: a delta of the model's thinking (161 of a 48-second Cowork run's events, Dec 3); the proxy ignores it |
| `ti` | `{title}`: the task's title, set from the first message; the proxy ignores it |
| `si` | `{idle_s, timeout_s}`: the container went idle (`timeout_s` 300), minutes after the run; the proxy ignores it |
| `tk`, `ic`, `tst`, `co`, `ck`, `rh`, `rpc`, `cs`, `up`, `ci`, `cv`, `pg`, `ps` | task progress, citations, the worker that ran it (`cv.wid`) and the rest; the proxy ignores them |

**Other calls.** `GET /v1/models`: the catalog, the same for both tabs (`supported_effort_levels`,
`usage_multiplier`, `llm_health_bucket`). It changes: on Nov 19 2026 it listed eight models in the
morning and only `opus-5.5`, `opus-5.5-fast` and `sonnet-5.5` by 15:55 ET, and from then a message naming
a model outside it was refused: `POST /v1/messages` → 400 `{"detail": {"type": "error", "code":
"MODEL_NOT_IN_CATALOG", "message": "Model 'gpt-6.2-sol:copilot' is not a known catalog entry. …",
"model": …}}` (hypotheses §48 F137). On 2026-12-22 it listed `opus-5.6` and `sonnet-5.6`, with no
Fast variant, beside `opus-5.5`, `opus-5.5-fast`, `gpt-6.3-astra`, `gpt-6.3-astra-fast`,
`gpt-6.2-sol-substrate` and `gpt-6.2-sol-fast`, and no longer `sonnet-5.5`, which `POST /v1/messages` still
takes: on 2026-12-24 a turn sent as `sonnet-5.5` was charged as `claude-sonnet-5-5` (its `cq` event's `m`), and
on 2026-12-23 a made-up `sonnet-9.9` got the 400 above (§80 F244). The proxy names the two `claude-opus-5.6` and
`claude-sonnet-5.6`, with the 5.5 models' 640k window until theirs is measured (H80a).
`GET /v1/entitlement`: `{budget, consumed, remaining}`. `GET
/v1/tasks`: the sidebar's tasks, both tabs. `GET /v1/tasks/live/detail?sessionId=<key>`: a task's live
detail (below). `DELETE
/v1/conversations/<key>`: 204, and the task leaves the sidebar (the web app's `tasks.delete`), with only
the auth headers; with the message's `x-conversation-id` and `x-container-config` too it answered 400 and
the task stayed (hypotheses §48 F140). There's no temporary mode: every conversation stays listed, in the
Copilot app's Recent list too, until it's deleted, and an open app keeps listing a deleted one until it
reloads. Projects: `POST /v1/projects` `{title, instructions, tags}` creates one (its ID a Teams thread ID),
and `POST /v1/projects/<id>/tasks` `{conversationId}` binds a conversation to it (`DELETE …/tasks/<id>`
unbinds); a project's tasks leave Recent, but only on the app's next load. `X-Experience-Id` (set at
creation) takes `tasks` and `cowork`, which the app shows alike. No stop
call turned up: closing the stream leaves the run going, and the next message queues behind it.

**A task's live detail** (`GET /v1/tasks/live/detail?sessionId=<key>`, Dec 3 2026) is `{task, snapshot}`:
`task` as the task list has it (`title`, `state`), and `snapshot` with `activeModel`, `modelSelection`,
`reasoningEffort`, `costCredits` (all the task's charges; `costFullyCounted`), `containerType` (`copilot` on
Cowork and Code alike), `messageArtifacts`, `taskSlug`, `lastEventId`, and the task's OneDrive folder,
`odFolderDriveId` and `odFolderItemId`. `GET /v1/conversations/<conversationId>` and `…/files` answer 405
(400 with a mismatched `x-conversation-id`, as when the path has the session key), and `GET
/v1/files?path=…` answers 403 `PATH_NOT_SERVABLE`, "This path cannot be served without a file_id."

**A task's files are in the user's OneDrive.** A Cowork task's folder (named after `taskSlug`), in the
user's own OneDrive (`/me/drive` is the folders' drive, Dec 4), holds
`input/`, the files uploaded with its messages, and `output/`, what its agent made through its artifact
tools (`CreateArtifact`, `EditArtifact`): a run asked for `summary.docx` left `output/summary.docx`
(37 KB), and a follow-up that edited it replaced it in place. Microsoft Graph reads the folder with the
proxy's own sign-in (`https://graph.microsoft.com/.default`, which carries `Files.ReadWrite.All`):
`GET /drives/<odFolderDriveId>/items/<odFolderItemId>/children`, then `…/items/<id>/content`. Deleting the
task (`DELETE /v1/conversations/<key>`) leaves the folder and its files: the folder still answered 200 after
its task was gone, so the uploads stay in OneDrive until the folder is deleted. The detail names the folder
late: an upload (**Attachments** above) lands in the container first (the upload answers `workspace_url:
file:///mnt/workspace/input/<name>` and a runtime `file_id` that isn't a Graph item), and after an
upload-only run `odFolderDriveId` stayed empty until the container idled, 6 minutes on (n=1); a run that
made a document had it within minutes. The reply links each document it made as
`context:file?itemId=<id>&driveId=<drive>&name=<file>`, usable at once. A Code task
had no folder (`odFolderDriveId` empty): its agent copied a `.py` file with `CopyArtifact` and reported
the copy "on hold until the workspace restore finishes", and nothing arrived (n=1). Code's
`x-container-config` has no `durableArtifactsEnabled`, which Cowork's sets. `m365-copilot-api agent files` and
`agent download` ([m365-copilot-api](https://github.com/andyzengmath/m365-copilot-api)) read these folders (hypotheses §75 F223).

**What runs a turn** (Dec 3 2026, hypotheses §75 F222). The agent runs inside the task's Linux container
(Azure Linux 3.0, user `cowork`, working directory `/mnt/workspace`). Its process tree, from the agent's
own `ps` (which cuts names at 15 characters): `aether-orchestr…` → `copilot-runtime` → `bash` for the call,
with `rclone` and an `aether-zipfs-mo…` FUSE mount beside them. `copilot-runtime` is the name of the
Copilot SDK's standalone runtime, the agent loop behind the GitHub Copilot CLI, and the agent's own list of
its tools is the Copilot CLI's: `bash`,
`read_bash`, `stop_bash`, `list_bash`, `view`, `create`, `edit`, `skill`, `read_agent`, `list_agents`,
`write_agent`, `grep`, `glob`, `task`, `web_fetch`, `web_search`, `ExecuteSql`, `tool_search_tool`, with
Outlook, Teams, SharePoint/OneDrive, Power BI, memory and browser tools loaded on demand; the same on Code.
The event stream still names tools Claude Code's way (`Bash`, `mcp__core__web_search`); `cv.wid` names the
worker pool `aethercopilotorchestrator`, and every catalog model has `orchestrator_type: "copilot"`, the
`:copilot` of Cowork's `model=<id>:copilot`.

**What a turn holds** (needle probes, one turn each, hypotheses §48 F133): the GPT models answered 2.0M
characters (~806k tokens), and GPT-6.2 Sol (`gpt-6.2-sol-substrate`) answered 885,233 o200k tokens and
refused 891,591, on Cowork and Code alike, as GPT-6.2 Astra and Sol Fast refused 891,591 (H48a);
Opus 5.5 and Sonnet 5.5 answered 1.6M (~645k), and Sonnet 5.5 refused 2.0M with `engine.v2_refusal`.
Chat's GPT-6.x reads about 272k (§47).

**What a turn costs.** Every turn is charged to the user's Copilot credits, as `cq` events: the model's
calls, plus a title and follow-up suggestions on a small model (`claude-haiku-5-5`, `gpt-6-luna`), about
0.005–0.01 each. One line in a new conversation cost 0.04 (Cowork, Sonnet 5.5) to 9.5 (Code, GPT-6.2 Sol),
a follow-up about 0.4, and a long turn 0.28 (GPT-6.2 Sol) to 1.15 (GPT-6.2 Astra) credits per 1,000
tokens. The full table is in the README's [Credit usage](../README.md#credit-usage).

**The Code tab's local sessions are a third service.** The Copilot app (`copilotapp.exe`) runs Code
sessions on the user's own folders ("Local" in its sidebar) through a bundled runtime,
`…\Copilot\User Data\CopilotCodeTabRuntime\<version>\copilot.exe --server --stdio`: a Copilot CLI build
started with `COPILOT_OFFLINE=true` and a bring-your-own-key provider, `undocked-byok`
(`COPILOT_PROVIDER_BASE_URL=https://loki.delve.office.com/api/v1/llmapi`, the OpenAI Responses API, models
such as `gpt-61-sol` and `gpt-6-astra`), signed in with Entra for audience
`12f6db80-0741-4a7e-b9c5-b85d737b3a31`. Those sessions are the ones whose picker has a "Long context" switch:
the runtime records `contextTier: "long_context"` in the session. The proxy's app registration
(`M365ChatClient`) gets `AADSTS65001` (not consented) for that audience, so the proxy doesn't use them.
The Code app's own script sends `context_tier` in its session commands; the agent runtime's models list no
tiers (hypotheses §48 F136).

## 15. AugLoop — the Office apps' Copilot agents (Dec 2026)

The Copilot pane of an Office app for the web doesn't use Chathub. The app's editor holds a session with
AugLoop, Office's service for in-document features, over one WebSocket, and the pane's agent runs there: for
Word and Excel as the OfficeAgent workflow (`AugLoop_OfficeAgent_*`), and for PowerPoint as another workflow
(`AugLoop_PptAgentExperimental_*`). The proxy uses the agents of Word, Excel and PowerPoint as the backends
`word`, `excel` and `ppt` (`M365_BACKENDS`): `packages/core/src/augloop.ts` is the session, `office-agent.ts`
what a turn on any workflow needs (its timers, a stop and its second send, for example) and the OfficeAgent
workflow as any app would use it, and `word-agent.ts`, `excel-agent.ts` and `powerpoint-agent.ts` what belongs
to each app. Word's web client was observed on 2026-12-21 at 06:11Z, in a session with one turn, and the agent
was probed on a premium account from that day to 2026-12-26 and on a non-premium one on 2026-12-23 and 26
(hypotheses §78). Where no account is named, what follows was seen on a premium account, and what is dated
2026-12-23 or 26 on a premium or a non-premium one (§78 says which). Excel's web client was observed on
2026-12-27 at 05:42Z and its agent probed that day and the next on both kinds of account (§82). PowerPoint's
web client was observed on 2026-12-27 at 05:47Z and its agent probed on the two days after that on both kinds
of account (§85). What follows was measured on Word's agent. [Excel](#excel) has what differs for Excel's
agent and what was measured again there, and [PowerPoint](#powerpoint) has the workflow of PowerPoint's agent
and what the session does for it.

**Token.** Scope `https://augloop.office.com/v2/.default`, which the proxy's MSAL client gets silently
(`getTokenForScope`). The token is encrypted (five parts, `alg: dir`), so the client reads nothing from it.

### The session

One WebSocket to `wss://augloop.svc.cloud.microsoft/` (`M365_AUGLOOP_URL` replaces it), with the app's
`Origin` (`https://word-edit.officeapps.live.com`, `https://excel.officeapps.live.com`,
`https://powerpoint.officeapps.live.com`) and a browser `User-Agent`. Excel's editor connected to that host in
one page load and to `wss://augloop.office.com/` in another, two minutes later, and the proxy's session for
Excel opened on either. Every message is a JSON object with a type header
`H_: {T_: <type>, B_: [<base types>]}`, a `messageId` (`c1`, `c2`, … from the client, `s1`, … from the
server) and a correlation vector `cv` (`<22 base64 characters>.<n>`). `~` is the keepalive: the client sends
one before its first message and every 30 s, and the server answers each.

| client sends | server answers |
|---|---|
| `AugLoop_Session_Protocol_SessionInitMessage` `{protocolVersion: 2, clientMetadata, extensionConfigs: [], returnWorkflowInputTypes: false, enableRemoteExecutionNotification: false, createBlobStorageContainer: false}` | `…SessionInitResponse` `{sessionKey, origin, sliceUrl, sessionUrlBase, routingSessionKey, anonymousToken, tokenExpirationSeconds: 86399, forceReconnect: false, maxRPS: 250, maxBPS: 1000000000, blobFileId, …}` |
| `…TokenProvisionMessage` `{authToken, version: 1}` | `…TokenProvisionResponse` `{tokenExpirationTime, tokenExpirationSeconds, tokenType: 1}` |
| `…AnnotationActivationMessage` `{annotationType, token: "<type>-<n>", ignoreExistingAnnotations: false, sendStateUpdates: false, returnAnnotationDoesNotExist: true, sendApologies}`, one per annotation type the client reads | `…Response` for each (0.24 s later) |
| `…SyncMessage` with one operation (below) | `…SyncResponse` |

`clientMetadata` names the client: `appName` (`Word`), `appPlatform: "Web"`, `appVersion`,
`runtimeVersion`, `uiLanguage`, `releaseAudienceGroup: "Production"`, `sessionId` and `docSessionId` (one
UUID), `userSystemTimezone`, and `flights`, the session's feature flags as one string of `name:value;`
items. Word's session sent 176 flights; the proxy sends the 55 that carry `OfficeAgent` in their name.
Excel's session sent 427, and the proxy sends 418 of them, because that workflow also reads flights with other
names ([Excel](#excel)). PowerPoint's session sent 767, and the proxy sends 754 of them
([PowerPoint](#powerpoint)).

- **The server's own messages** (`s<n>`) each get `AugLoop_Session_Protocol_Response {messageId}` back,
  as the app's client sends.
- **Binary frames** carry the same JSON after a type byte (3) and a 4-byte length.
- **The server closes the socket 20 minutes after the client's last message**; keepalives don't count. A
  session that sent nothing else was closed 20 min 00 s after its activations, twice in a row (2026-12-21).
  One that sent a signal every 5 minutes for 25 minutes was open throughout and was closed 20 min 00 s after
  its last message, its acknowledgement of the last answer. A socket was also closed 75 min 00 s after it was
  opened, on a session that had sent a signal every 5 minutes (n=1). The client then opens a socket to the
  session's `sliceUrl` and sends a session init with the session's `sessionKey`, `origin` and
  `authToken: <anonymousToken>`: the answer named the same session, `forceReconnect: false`, and
  `existingTokenProvisionResponse {tokenType: 1}`, which says the session still has its Entra ID token. When
  the answer lacks that field, the client sends the token again, and `forceReconnect: true` means that the
  session no longer exists. The annotations are activated again, and the server then sends those that came
  while there was no socket (hypotheses §78 F233); the proxy reads each annotation once, by its item's ID and
  sequence number (`body.M_.seq`). The proxy tries this three times for a session in which nothing goes on,
  with waits of 3 s in all, and ten times while a turn or an upload goes on or a message waits (2.5 minutes
  in all). A connect that gets no answer takes 30 s more. The server answers each cancel, and each answer to a
  workflow's request, with the message's `messageId` (after a median of 0.05 and 0.23 s); one that has no
  answer yet when the socket closes goes again on the new one.
- **The Entra ID token is replaced** 4 minutes before it expires (`tokenExpirationSeconds`), with another
  `TokenProvisionMessage`; a token that comes with less than 4 minutes left is asked for again in 30 s, at
  most 3 times. The proxy replaced one 6 minutes into a turn that had begun 10 minutes before its session's
  token ended, and the turn's reply came 13 minutes after that end (2026-12-21, n=1).
- **A refused message** comes back as `…ErrorResponse {messageId, code, error}`. The refusal of a message that
  is too large (`code: 413`, seen for messages of 3.0M characters and more on sessions with PowerPoint's agent
  and on one with Word's agent, §85 F267) names no `messageId`. The proxy takes it for the refusal of a turn's
  signal when the turn has had no answer and its text has a million bytes or more ([PowerPoint](#powerpoint)).
- The main endpoint answered three connects with HTTP 504 after 16 s (2026-12-21 and 22); the next connect
  opened each time.
- **Each session has its own store for blobs**, where a workflow of the session finds a blob by its key. A
  client puts blobs there with `POST https://<host of sessionUrlBase>/files` and the headers `Authorization:
  Bearer <the Entra ID token>`, `x-session-key` and `x-origin` (the `sessionKey` and the `origin` of the
  answer to the session init), `x-total-length` (the bytes of the blobs, without the rest of the body) and
  `Content-Type: multipart/mixed; boundary=<boundary>`. The body has one part for each blob, with
  `Content-Type: application/octet-stream`, `Content-Length` and `x-key`, the blob's key, and the answer is
  `{fileId, uploadedPartsCount}` (seen with PowerPoint's agent, hypotheses §85 F260; Word's client wasn't seen
  to use the store). The proxy's method `AugLoopConnection.upload` sends the blobs again when a request fails
  without an answer or has none after 30 s, when the answer is an HTTP 5xx, and when an answer of success
  doesn't come whole: three tries in all, with 0.5 s before the second and 1 s before the third. A status that
  is neither a success nor a 5xx fails the upload at once (but for a 407, which `fetch` reports as no answer).
- **A client can ask a workflow for annotations with a signal that the session doesn't keep** (signals and
  annotations: below). The message is an `AugLoop_Session_Protocol_Internal_GetAnnotationsRequestMessage`,
  with the base types `AugLoop_Session_Protocol_StreamingRequest` and `AugLoop_Session_Protocol_Message`:
  `{annotationTypes: [<type>], transientItems: [{parentPath: ["Signal", <signal type>], id: <uuid>, body: {…,
  H_}}], maxDelayMs, sourceInfo: {}, caller: "Client", correlationInfo: {cvString: <the message's cv>}}`. The
  annotations come in `…Internal_GetAnnotationsResponseMessage`s with the message's `messageId`, the last of
  which has `finalResponse: true` (PowerPoint's pane sent such a message after its turn on 2026-12-27 and got
  such answers, hypotheses §85 F259). The proxy's method `AugLoopConnection.ask` sends `maxDelayMs: 60000`.

**A signal** is how a client asks a workflow for something: a `SyncMessage` with one
`AugLoop_Signals_SignalOperation`, `parentPath: ["Signal", <signal type>]`, and one item `{id: <uuid>,
body: {…, H_}, contextId: "C<n>"}`. **Annotations** are what the workflow sends back: an
`…AnnotationResultsMessage {annotationType, seq, batchSize, batchComplete, ops: [{parentPath, items:
[{id, source: "OfficeAgent", contextId, body}]}]}`, to a client that activated the type. When a workflow
fails a signal, a client that activated the type with `sendApologies: true` gets an item whose body is an
`AugLoop_Core_Apology {annotationTypeName, errorCode, consecutiveFailuresCount, scopeItemReference:
{referencedPath: ["Signal", <type>, <the signal's item ID>]}}` in place of an annotation. To stop a
signal's workflow, as the pane's Stop button does, the client sends a `SyncMessage` with an
`AugLoop_Core_CancelSignalTriggeredWorkflowExecutionOperation`, the same `parentPath`, and `items: [{id:
<the signal's item ID>}]`. The server takes one cancel for a signal. One that came before the workflow's
first annotation stopped nothing: the workflow went on to its end, and a second cancel didn't stop it either
(2026-12-22, hypotheses §78 F232).

An apology's `errorCode` is a number: 0 `LambdaExecutionUnhandledError`, 1 `LambdaExecutionError`, 2
`WorkflowExecutionTimeout`, 3 `NetworkError`, 4 `SignalNotGotToExecution`, 5 `RequestTruncated`, 6
`WorkflowWrongAnnotationType`, 7 `SequenceOutOfOrder`, 8 `WorkflowExecutionThrottled`, 9
`WorkflowExecutionCancelled`, 10 `NetworkTimeoutOrWorkflowIsBusy`, 11 `RequiredTokenNotAvailable`, 12
`InvalidInputQuantityForSingleItemWorkflow`, 13 `ExceededRequestSizeLimit`, 14 `UnknownAnnotationParent`, 15
`AnnotationsNotArray`, 16 `UnexpectedOutput`, 17 `MixedOutput`, 18 `OutputIsNotAnnotation`, 19
`UnexpectedError`, 20 `WorkflowNotActivated`. Seen on 2026-12-21 and 22: 0, 0.8 s after a chat signal with a
field the workflow doesn't have; 3 twice on one session, 12.4 s after its permissions signal and 10.5 s after
a chat signal; and 9, 0.05 to 9.3 s after a cancel.

### The OfficeAgent workflow

Its signals have the base types `AugLoop_MicrosoftAiPlugins_PluginFunctionInputSignal` and
`AugLoop_Signals_Signal`. The proxy activates six annotation types: `OfficeAgentAnnotation` (with
apologies), `OfficeAgentInvokeFunctionAnnotation`, `OfficeAgentSetClpAnnotation`,
`OfficeAgentUserPermissionsAnnotation`, `OfficeAgentGetModelContractAnnotation` and
`OfficeAgentModelSelectionAdjustedAnnotation`. Word's pane activated thirteen types of the workflow
on 2026-12-27 (hypotheses §82 F248).

**What the account may use.** `OfficeAgentGetUserPermissionsSignal {requestId, xMetadata: {agentId:
"Word"}}` (`"Excel"` from Excel's pane) is answered with an `OfficeAgentUserPermissionsAnnotation`:
`isAnthropicAvailable`, `isOpenAiSubprocessorAvailable`, `isCopilotWebSearchEnabled`,
`isCopilotFileUploadEnabled`, `isCopilotFrontierEnabled`, `isEUDataBoundary`, `allowedModelProvidersGuids`
and more. The pane asks when it opens, and so does each session of the proxy.

**The model contract.** `OfficeAgentGetModelContractSignal {appName: "word", requestId, models}` carries the
picker's entries but `Auto`, each `{modelId, entryId: "<modelId>:<level or default>", displayName,
buttonLabel, family, availabilityState: "available", isDefault: false, defaultReasoningLevel?}`. The answer
(`OfficeAgentGetModelContractAnnotation`, about 3 s later) returns each entry with what the account may
do with it. It runs no model, counts on no allowance, and the account's throttle neither counts it nor
refuses it (hypotheses §78 F239). Excel's pane asks with `appName: "excel"`, and its entries have no `entryId`
and no `defaultReasoningLevel`.

| field of an answered entry | meaning |
|---|---|
| `availabilityState` | `available`, `disabled_by_usage` (its allowance is used up) or `disabled_by_billing` |
| `usageDetails` | `{limitingPeriod: "daily" \| "weekly" \| "monthly", allowanceType: "turn", usedAllowance, totalAllowance}`: the allowance of the period that limits the model now, which is the one of the day and the week with fewer turns left; absent for a model nothing meters, and for every entry on an account without allowances (below) |
| `restriction` | why a disabled entry is disabled: `{reason, allowanceType, limitingPeriod?, usedAllowance?, totalAllowance?, accessDenied: {reason}}`, e.g. `{reason: "billing_access_denied", allowanceType: "credits", accessDenied: {reason: "not_entitled"}}` |
| `isUbb` | the model's turns are billed by Copilot credits: `true` for three of the picker's entries in a premium account's contract. `showCreditsBadge` beside it was `false` for every entry, these three too |

The proxy asks with a process's first turn on a model other than `Auto`, and again once what it knows of the
model is 5 minutes old, as the pane keeps it, or a minute after an ask that failed. The turn doesn't wait for
the answer, which is used for the turns after it. What an answer of an earlier UTC day said of a model is
never used: the daily allowances start again at 00:00 UTC. Whether the account has allowances at all, and
whether it can pay with Copilot credits, is taken from the last answer of any day. A turn on an entry that
the contract has marked `disabled_by_usage` or `disabled_by_billing` isn't sent. For a turn sent before that
is known, the server names the model that would answer in its place, with the last annotation of the table
below, and the proxy stops the turn. Each answer also brings the proxy its counts of the allowances (Reading
the counts, below).

A contract can name no allowance: a non-premium account's answered `available` without `usageDetails` for
every entry but the ones billed by credits. Chathub's map had counts for three of them all the same (80 a day
and 150 a week for Sonnet 5.5, 40 and 75 for Opus 5.5 and for GPT-6.2 Sol), and the agent's turns lowered
none (hypotheses §78 F229, F241). When the contract, as it last answered (on that UTC day or an earlier one),
has no count of a day's or a week's turns for any entry that the picker offers and an allowance is known for,
other than one billed by credits, the proxy counts no turn, reports no allowance, sends no turn for the map
and refuses nothing by the map's counts. A refusal by the server still holds until the allowance starts
again, or until a Chathub turn's map has turns left under both of the model's keys.

**A turn** is one `OfficeAgentSignal`:

```jsonc
{
  "conversationId": "",                 // the server's ID, from its first answer on; empty on a first turn
  "clientConversationId": "<uuid>",     // the client's own, the same on every turn
  "requestId": "<uuid>",
  "content": {
    "messageType": "Chat",
    "query": "<the message>",
    "messageAnnotations": [{
      "id": "app-context", "messageAnnotationType": "AppContext", "text": "",
      "messageAnnotationSource": "ClientAnnotated",
      "messageAnnotationMetadata": {
        "app": "Word", "selectedModel": "Opus55", "clientSurface": "word-user",
        "inferenceMode": "standard", "reasoningEffort": "medium",        // a level only when one is set
        "webSearch": true, "enterpriseSearch": false,
        "isAgentInChatMode": true, "interactionMode": "app_read_only",
        "source": ["keyboard"],
        "clientFeatures": ["ChainOfActionsSegmentV1", "ChainOfActionsSearchDetailsV1", "ReviewingChanges"],
        "isConversationHandoff": false
      }
    }],
    "H_": {"T_": "AugLoop_OfficeAgent_OfficeAgentMessage", "B_": ["AugLoop_OfficeAgent_OfficeAgentRequest"]}
  },
  "capabilities": {"skills": [], "connectors": [], "plugins": [], "vertical-app": []},
  "isNewConversation": true,
  "isAgentInChatMode": true
}
```

The pane also sends the open document (a `FileUrl` annotation), its sensitivity label and timings
(`xMetadata`), the tenant's plugins and its own skills (`capabilities`), and `enterpriseSearch: true`.
The proxy sends none of them. `reasoningEffort` takes `none`, `low`, `medium`, `high`, `xhigh` and `max`;
the contract doesn't say which of them a model takes, and a turn at a level its model doesn't take ends in
the agent's generic failure (below). A signal with a field the workflow doesn't have
(`excludeFromChatHistory`, tried 2026-12-21) is answered with an apology 0.8 s later, and no turn runs.

The answer arrives as annotations that carry the turn's `requestId`, in this order on an ordinary turn:

| annotation | what it carries |
|---|---|
| `OfficeAgentAnnotation`, `content: {messageType: "Progress", status: "working", text: ""}` | the first annotation of a conversation's first turn, a median of 2.9 s after the signal on 505 turns of 2026-12-21 and 22 (1.0 to 36 s, 90% within 3.7 s), and the server's `conversationId`. A later turn had none of this kind: the row below was its first, after a median of 2.6 s (194 turns). Over both, the first annotation came after a median of 3.0 s on 408 turns of 2026-12-23 (1.3 to 35 s, 90% within 3.6 s) |
| `OfficeAgentInvokeFunctionAnnotation` `{id, namespace, functionName, argumentsJson, timeoutMs, invokeMetadata: {conversationId, requestId}, workflowExecutionCorrelation}` | the agent asks the client to run a function of the app. The client answers with an `AugLoop_Session_Protocol_ExecutionCorrelatedClientResponse {workflowExecutionCorrelation, finalResponse: true, content: {items: [{contentType: "text/plain", content}], H_: OfficeAgentInvokeFunctionResultResponse}}`, `messageId: "cst-1-<n>"`. Excel's pane answered its function with `contentType: "application/json"` ([Excel](#excel)) |
| `…content: {messageType: "Progress", contentType: "ChainOfActions", text}` | `text` is JSON: `{version, responseStatus: "streaming" \| "complete", segmentId, rootRequestId, upserts: [{id, parentId?, type: "entry" \| "action" \| "branch", sortIndex, data}]}`. Each upsert's `data` is JSON too, fields to merge into the entity of that `id`. An entry of `entryType: "thought"` carries the model's reasoning in `thought`, whole so far in each upsert that has the field, under `headerText: "Thinking"`. The server changes the text: each run of spaces has become one space, and a path `internal artifact`, so code in it is no longer what the model wrote (hypotheses §78 F240) |
| `…content: {messageType: "Progress", contentType: "ChainOfThought", text, messageId?}` | another form of the reasoning, seen on turns whose signal had no `clientFeatures`: `text` is JSON `{headerText, text}`; annotations with one `messageId` are pieces of one step |
| `…content: {messageType: "Chat", status: "working", contentType: "AssistantMessage", messageId: "final-<uuid>", text}` | a piece of the reply. The replies of `Gpt5Slot12`, `GPT6-sol`, `GPT56` and `GPT55` (the tables under [Word](#word) name the models) come in many pieces, and so do Auto's on a non-premium account. Those of the Sonnet 5.5 entry, `Opus55`, `Opus5` and `Opus48` come in one, when the reply is complete, and so do Auto's on a premium account: a reply of 28,892 characters arrived whole 87 s after the signal, with nothing between (in the Chat mode). Of 100 such replies that ended in a code block, 51 had its closing fence in a second piece, within 0.3 s |
| `…content: {messageType: "Chat", status: "completed", messageId, text, suggestedResponses}` | the end of the turn. `text` is the whole reply again, without some of the spaces of its pieces in 185 of 849 replies (`count!= 1` for `count != 1`; 2026-12-23), so the proxy takes the pieces. In 15 of 1,567 replies of 2026-12-21 to 23 the pieces stopped before a `[^` in the reply's code, and this `text` was the rest of the reply and then the whole of it again: the proxy adds the rest (`restOfMessage`). A reply that began with a `[^` had no pieces, and this `text` held it twice (2 turns on `GPT56` and 1 on `GPT6-sol`, 2026-12-26): the proxy takes it once. `text` is empty when the model has written its reply into its reasoning (a `thought` entry) and not as a message (hypotheses §78 F240). After a web search `sourceAttributions` lists what was found: `{sourceType: "CITATION", providerDisplayName, seeMoreUrl, searchQuery, isCitedInResponse, referenceMetadata}`, where `referenceMetadata` is JSON whose `entityId` (`web_3b53c14a`) is the one that a mark in the text names (`【1-3b53c14a】`). The proxy passes the marks on and not the list |
| `…content: {messageType: "Disengaged", status, text, responseStatus}` | the turn ended without a reply: a stop (`status: "canceled"`, "Operation cancelled"), a refusal or a failure. `error_user_throttled` came as a `responseStatus` beside `content`, not in it |
| `OfficeAgentModelSelectionAdjustedAnnotation` `{requestId, conversationId, reason, requestedModelId, effectiveSelection, limitingPeriod, allowanceType, usedAllowance?, totalAllowance?}` | another model answers in place of the one asked for (`effectiveSelection: "auto"`), or an allowance is about to run out (`"unchanged"`: it came with a turn once 90% was used, at 68 of 75 for the week on `Gpt5Slot12` and `Opus48` and at 36 of 40 for the day, and not with every later one; 2026-12-23). `reason`: `opus_turn_limit`, `turn_limit_approaching`, `credit_exhausted`, `billing_access_denied` |

Two more kinds of message are handled, and haven't been seen on a turn (2026-12-21 to 26). An
`OfficeAgentSetClpAnnotation` is a request to the client, as the one to run a function is, and the proxy
answers its `workflowExecutionCorrelation` with `{success: true}` (`OfficeAgentSetClpResponseObject`). An
`OfficeAgentAnnotation` of `messageType: "RequireHumanInTheLoop"` asks for an approval. The proxy can't give
one, so it cancels the turn, which ends as a failed one.

Known values of `responseStatus`: `complete`, `error_internal_error`, `error_query_canceled`,
`error_workflow_timeout`, `error_throttled`, `error_user_throttled`, `error_scenario_throttled`,
`error_llm_scenario_throttled`, `error_llm_error`, `error_rdx_throttled`, `error_rdx_validation_error`,
`error_metering_consumer_credits_exhausted`, `error_metering_enterprise_at_capacity`,
`error_metering_enterprise_model_capacity_throttled`, `error_image_generation_quota_exceeded`,
`error_dlp_policy_violation` and `error_rai_policy_violation`. The proxy maps all but `complete` to the
results its handler acts on (`resultOfStatus`): the throttles to a 429, used-up credits to a 403, the policy
ones to a Disengaged turn, the rest to a failed turn. Seen so far, besides `complete`: two that this list
doesn't have, `error_user_throttled`, and from Excel's agent `error_rai_policy_violation`, which ended two
turns on `Auto` with the text "Blocked by content safety", 3.2 s after the signal on 2026-12-28 (hypotheses
§82 F254) and 9.8 s after it on 2026-12-27 (§83 F257). `RequestFailed` came 0.7 s after a signal with
`inferenceMode: "fast"`, with the text "Fast mode is not available on this route." (n=1). `AgentDisengaged`
is the agent's generic failure, with the text "Something went wrong. Please try again in a moment or start a
new chat.": 9 to 28 s after the signal for a turn longer than the model reads, 6 to 11 s after it for a turn
at a reasoning level the model doesn't take, and once, 11 s after it, for a short turn without a level, which
was answered when it was sent again (2026-12-23). A turn that failed so took no unit of its model's
allowance. And `error_user_throttled`, with the same text, 3 to 21 s after the signal: the account's
throttle, the one that Chathub answers with `PerUserThrottled` (§7). It first came at 16:49:28Z on
2026-12-21, after 460 turns on the agent since 12:24Z (191 in the hour before) and turns in a Chathub session
that weren't counted, and then ended every turn on every model tried (`GPT56`, `Gpt5Slot12`, `Opus48`,
`Auto`) for between 42 and 73 minutes: a turn at 17:31Z was refused, and the next one sent, at 18:02Z, was
answered. On 2026-12-22 turns on Chathub caused the throttle, and the agent refused the turns sent to it then
in the same way. A throttle that the agent's turns cause refuses the `chat` backend's turns too. The one of
2026-12-23, on a non-premium account, lasted between 60 and 75 minutes: a turn sent 60 minutes after the one
before it was still refused (hypotheses §78 F238, H78d).

After a cancel the server sends `Disengaged` with `status: "canceled"` (0.25 s later during a long reply, 3.5
s later when the cancel went with the agent's request for the document) and then a `Progress` of
`contentType: "ConversationReady"`; the proxy sends the conversation's next turn after it. A turn that is
cancelled before its first annotation goes on: each of four on `Auto`, cancelled 1.8 s after its signal, did,
and a second cancel after that annotation didn't stop the two that it was sent for. Six turns whose one
cancel was sent with the first annotation, or up to 0.3 s after it, got nothing more but a
`WorkflowExecutionCancelled` apology, 0.05 to 5.1 s after the cancel (2026-12-22, hypotheses §78 F232). So
when a client disconnects before anything of its turn has come, the proxy holds the turn's cancel until its
first annotation, up to 60 s after the signal. The server kept a turn that was stopped 300 characters into
its reply: the conversation's next turn knew what it had asked for. It didn't keep one that was stopped
before any of its reply had come, and saved no chat for it (2026-12-26, n=2 and 1).

**A signal that gets no answer, or an apology.** One session took a chat signal (a `SyncResponse` came) and
sent no annotation for it in 5 minutes, nor for its permissions signal; three more sent none in the 60 s
waited (of 707 chat signals of 2026-12-21 and 22), and on another the first annotation came after 36 s. Of
1,122 signals of 2026-12-23 nine got none in 60 s: each was the first of its session, six of them were sent
within eight minutes, and the model contract, when asked on the same session, got no answer either
(hypotheses §78 F233). Word's pane waits 5 minutes for a turn's first annotation, then cancels the signal and
shows an error. The proxy waits 60 s, from the signal or from the last time it connected to the session
again, then cancels the signal, closes the session and sends the turn again on a new one, once. When a turn's
signal gets a `NetworkError` apology before any annotation of the turn, the pane sends the turn again once,
under a new signal ID in the same conversation, and so does the proxy; any other apology fails the turn. A
session that closes before anything of a turn has come is treated as one that stays silent: the turn goes
again on a new session, once. A signal that was still waiting for a new socket when its session closed was
never sent, so the first such session of a turn doesn't count: a turn that had one fails when nothing has come
for it on two other sessions.

**A turn that ends without reply text.** `Auto`, `GPT56` and `Gpt5Slot12` sometimes wrote their whole reply,
a fenced tool block, into their reasoning and ended the turn `complete` with an empty `text`: 8 of 99 turns
under the `relay_batch` framing, against none of 41 on `GPT6-sol` and `GPT55` (2026-12-23, on a non-premium
account but for 20 of `GPT56`'s 39 turns; hypotheses §78 F240). The proxy sends every entry `relay_answer`,
which asks for the block as the answer to each message (none of 222 turns on these five ended so). When a
reply still comes without text, the proxy asks for it once, with a turn in the same conversation, and answers
502 `word_no_reply` if that one has no text either (`excel_no_reply` on the `excel` backend, `ppt_no_reply`
on the `ppt` backend).

**A turn that has begun** can then be silent for a long time: an entry whose reply comes in one piece sends
nothing between the agent's request for the document and the reply. Two turns on the ID `Opus48` with a logic
puzzle got that request after 4 and 5 s and nothing more in 15 minutes, and each went on, on the server, to a
complete reply 15 to 25 and 18 to 24 minutes after its signal, when it also took its unit of the allowance.
The proxy waits 3 hours for a turn's next frame, then cancels its signal and gives it up; a client that stops
waiting ends the turn before that. The server closed a socket that had carried none of the client's messages
but keepalives for 20 minutes, so during a turn the proxy asks the model contract again every 5 minutes.
Through the proxy, turns on that ID were answered after 923 s, 1,193 s and 27 min 33 s, each on the socket it
was sent on, with the contract answered every 5 minutes meanwhile. A turn whose socket was terminated 3
minutes into it got its reply, 19 minutes later, on the socket that the proxy had then opened to the session
(n=1). Two turns whose session couldn't be reached for 61 and 122 s got their whole replies after that, the
second one's written meanwhile (2026-12-23). Two whose socket was terminated between two pieces of the reply
got the pieces that were still to come on the new one, none left out and none twice (2026-12-26). No turn of
more than 75 minutes has been tried: at that age the server closed a socket.

**Conversations.** The server keeps the conversation: a later turn names its `conversationId` and sends only
its own message. A turn sent from a new session, in another process, into a conversation whose chat had been
deleted from history still had the conversation's earlier messages, and so did turns sent 9.6, 20.6, 30.0 and
44.0 hours after a conversation's last one (2026-12-23, n=1 each). A turn that names an ID the server doesn't
have is answered without history, under that ID and with the same annotations as any later turn (n=2), so
nothing tells the client that a conversation is gone. The proxy goes on with an idle one for 24 hours at most
(`M365_CONVERSATION_TTL_HOURS`). Should the annotations name another conversation than the turn's (not seen
in over 180 turns), the proxy takes that for a lost history: it stops the turn before its reply and sends the
whole history in a new conversation. The server keeps a conversation as it is only up to some length. With
the turn that takes it past that, the server puts a summary of its own in place of everything before that
turn, and no annotation says so. On Word's `Auto`, in the Chat mode, this came between 1.71M and 1.79M
characters of source code and docs (423,000 and 443,000 o200k tokens) and between 1.24M and 1.50M of dense
logs (482,000 and 582,000). In text of the first kind it came on Word's Sonnet 5.5 between 1.63M and 2.04M
characters, and on its GPT-6.1 Sol between 3.06M and 3.14M (2026-12-22, hypotheses §78 F234).

**History.** The server saves every chat with the agent in the user's Copilot history, and the workflow
has no temporary mode: `persistenceMode: "none"` in the signal changed nothing (2026-12-21). The app's
history pane lists and deletes its chats with Chathub's token, and the proxy deletes the chat of each
conversation that it opened, 5 s after the conversation's last turn (kept under `M365_SAVE_HISTORY=1`). §8
has the two requests as they serve every client's chats, the list's pages and the deletion's timing. The
pane's two requests:

- `GET https://substrate.office.com/m365Copilot/GetChats?request=<JSON>`, the JSON `{source: "word",
  traceId: "", productThreadType: "Word", mergeWorkWebChats: true, threadType: "appchat"}`: `{chats:
  [{conversationId, chatName, createTimeUtc, copilotReferenceId: "WordAgentV2", …}]}`.
- `POST https://substrate.office.com/m365Copilot/DeleteConversation`
  `{conversationIdsToDelete, source: "word", traceId}`:
  `{conversationIdsDeleted, result: {value: "Success", message: "1 conversation(s) and their chat data deleted."}}`.
  It answers `Success` with an empty `conversationIdsDeleted` for an ID its history doesn't have, and names
  an ID again whose chat it has deleted before. The agent goes on with a conversation whose chat was deleted,
  and the turns after the deletion don't put the chat back (5 turns, 2026-12-23).
- Both carry `Authorization: Bearer <Chathub's token>`, `X-Scenario: WordSidepaneWorkCopilot`,
  `X-AnchorMailbox: Oid:<oid>@<tid>`, `X-RoutingParameter-SessionKey: <oid>` and `X-ClientRequestId`.

Excel's history pane sends `source: "excel"`, `productThreadType: "Excel"` and `X-Scenario:
ExcelSidepaneWorkCopilot`, and its chats have `copilotReferenceId: "ExcelAgentV2"`.

A proxy that stops before a deletion leaves the chat. A request that fails goes three times in all, 5 s
apart, and then again only after another turn in the conversation. Each `m365-proxy` process lists the
conversations it has still to delete in `~/.config/opencode-m365/office-agent-chats/<pid>-<uuid>.json`, and
the next proxy deletes the chats of the last 7 days that processes no longer running left: at once, or in a
container, or after a Linux computer has restarted, after five minutes (`runtime-ledger.ts`). A proxy that
stops in the first seconds of a conversation's first turn can leave a chat that is never deleted: it learns
the conversation's ID with the turn's first annotation, and a chat that the history doesn't list yet when the
next one asks for it isn't asked for again. When a conversation's first turn is sent again before anything of
it has come, the proxy doesn't learn the ID of the conversation that the first one may have begun. Whether
the server saves a chat for that isn't known. A proxy deletes the chats of the apps whose backends it has
on, and keeps the conversations of another app listed for a proxy that has that app.

### Word

**Mode.** The pane has a Chat mode ("Copilot will respond in chat only"): `interactionMode: "app_read_only"`
in the AppContext and `isAgentInChatMode: true` there and in the signal's body. In its other mode it sends no
`interactionMode` and `isAgentInChatMode: false`. In either mode the agent asked the client for the open
document on every turn that it began (`word.get_active_document_html`, a median of 5.9 s after the signal,
90% within 7.3 s, on 899 turns of 2026-12-23), and the proxy answers with an empty document. Word's own
answer carries the document's properties, its author's name among them, and its styles. Once, in the Chat
mode, `Auto` asked for the document's comment threads as well (`word.read_thread_list`). Without the mode the
agent also asked to begin an edit of the document (`word.begin_edit_session {plan}`, which `Auto` on a
premium account mostly followed with `word.run_js_code {code}`), for a request to write a text. The proxy
answers any such function with the sentence that no document is open. Of the requests with a client's tools
this happened to one for a changelog entry, on `GPT56` and on `Auto`, and both then wrote the entry as their
reply. Of those without tools it happened to 28 of 30 that asked for a text, and to none of 13 in the Chat
mode (2026-12-23 and 26, hypotheses §78 F243): 22 of the replies then had the text, five, on `Auto`, only
said that it couldn't be put into the document, and one turn was stopped. The proxy sends the Claude entries
but `Opus48` in the Chat mode, and `Auto`, the GPT entries and `Opus48` without it. The turns of an ID
outside its table go in the mode of the table's first entry on the same allowance (`Opus47` in that of
`Opus5`, the Chat mode), or else in that of `Auto`, because the agent answers an ID that it doesn't know as
it answers `Auto`. In the Chat mode the agent tells the model that it can change nothing. The Sonnet 5.5 and
Opus 5.5 entries and `Opus5` wrote a client's tool blocks all the same. `GPT6-sol` answered a request to
change a file with "Chat mode can't edit `config.json`", under each of seven framing variants and two of
three notes written for that mode, and `Opus48`, on a non-premium account, answered the first request of 7 of
10 bench tasks with "I can't run terminal commands" or the like. Without the Chat mode `GPT6-sol` wrote the
tool block under `relay_batch`, `Auto` solved 10/10 and `Opus48` called the tool in all 10 (hypotheses §78
F236, F242). Two more things differ without the Chat mode: a turn holds less (the longest that was answered
was 100,000 characters shorter, below), and with web search off every ID tried wrote `unknown` to more dated
questions asked from memory (§78 F230).

**Models.** Each entry of the picker has an ID that its turns send as `selectedModel`. The entries depend on
the account's Word configuration, and with them the IDs: the Opus entry's is `Opus` and the version without
the dot, and the Sonnet entry's `anthropic-claude-sonnet-5-5` or `Sonnet` and the version. A premium account's
picker on 2026-12-21, and what the contract said of each entry that day:

| picker entry | `selectedModel` | level sent | proxy model ID | allowance (contract, `throttling.metering` key) |
|---|---|---|---|---|
| Auto | `Auto` | none | `auto(word)` | none |
| Sonnet 5.5 | `anthropic-claude-sonnet-5-5` | none | `claude-sonnet-5.5(word)` | 80 a day, 150 a week (`ClaudeSonnet55DailyWord`, `ClaudeSonnet55WeeklyWord`) |
| Opus 5.5 | `Opus55` | none | `claude-opus-5.5(word)` | 40 a day, 75 a week (`ClaudeOpus55QueryDailyWord`, `ClaudeOpus55QueryWeeklyWord`) |
| GPT-6.2 Sol | `Gpt5Slot12` | `medium` | `gpt-6.2-sol(word)` | 40 a day, 75 a week (`GPT62SolQueryDailyWord`, `GPT62SolQueryWeeklyWord`) |
| GPT-6.1 Sol | `GPT6-sol` | `low` | `gpt-6.1-sol(word)` | none |
| Fable 5.2 | `ClaudeSlot13` | none | `claude-fable-5.2(word)_credit` | Copilot credits: `disabled_by_billing` (`not_entitled`) |
| GPT-6.2 Astra | `Gpt5Slot13` | none | `gpt-6.2-astra(word)_credit` | Copilot credits: `disabled_by_billing` |
| GPT-6.3 Astra | `Gpt5Slot14` | none | `gpt-6.3-astra(word)_credit` | Copilot credits: `disabled_by_billing` |

Each answered turn of a metered entry takes one unit, whatever its size, and takes it when the turn ends: a
turn left running took its unit 18 to 24 minutes after its signal, and two that were cancelled took none,
one 15 s after its signal and one with its first annotation. The daily keys were seen to start again at
00:00 UTC and the weekly ones on Monday (n = 1 each, hypotheses §78 F229). A turn on `Auto`, or on an ID the
server doesn't know, counts on none. The agent answered such an ID as it answered `Auto`; whether one model
answers both is open (§78 F230, H78a).

A non-premium account's contract gave the same three entries as `disabled_by_billing` and the others as
`available` without an allowance. The agent answered on each of those and on `Opus5`, `Opus48`, `GPT56` and
`GPT55`, and the turns lowered no key of Chathub's map (2026-12-23, §78 F241). `Auto` and an ID the server
doesn't know were answered there by another model than on a premium account: replies in pieces, some after
reasoning, and four or five right answers to six dated questions, as `Gpt5Slot12`, `GPT56` and `GPT55` gave,
against one or two.

**Reading the counts.** Neither the turn nor its annotations say what is left, but for
`OfficeAgentModelSelectionAdjustedAnnotation`, which comes with some turns once 90% of an allowance is used.
Two things do:

- The contract, without a turn: an entry with an allowance carries the count of one of its two periods, the
  one with fewer turns left. On 2026-12-22 it read `weekly`, 43 of 75, for GPT-6.2 Sol, whose keys were 37
  and 32, and `daily` for four others, 2 of 40 for Opus 5.5, whose keys were 38 and 44.
- Chathub's `throttling.metering` map (§5), which has both counts of every allowance, in the keys above, and
  takes a Chathub turn under the paid scenario, which the throttle counts.

`used + remaining = total` in each. An answered turn takes one from both of its model's counts, so the two
differ by the same number until 00:00 UTC, and the one that the contract names gives the other once a map of
the day has given both. A finished turn is in the contract's count within half a second: asks sent up to
250 ms after the end of a turn didn't have it, and those sent 251 ms or more after one and 450 ms or more
after another did (2026-12-22, 2 turns). A map can be older than its arrival by that much: one asked for as a
turn on Word's agent ended came 2.2 s later without that turn. The proxy keeps the keys' counts
(`metering.ts`):

- It takes them from each answer of the contract: the count that the answer has, and the model's other count,
  where a map has brought one, moved by as much as that one differs from what the proxy had for it. It takes
  both counts from every map that one of its Chathub turns for a request brings. It subtracts one for each
  turn of the model answered since.
- A count is of the time at which its turn or ask was sent, and is used on that UTC day only. The proxy's own
  turns that ended less than a second before that, or after it, can be in the count or not: when they explain
  how it differs from what the proxy had, the proxy keeps what it had. When it is lower than that, turns were
  sent elsewhere too, and the proxy takes it to have all of its own: a count that is too high costs a turn
  that the server refuses, and one that is too low has the proxy refuse a turn that the server would answer.
- It keeps the counts in memory, and sends no turn for a count that the contract has: where the contract
  counts a model, the count of its one period is what is known, unless a Chathub turn of the `chat` backend
  has brought a map of that UTC day with the other one: a paid-scenario turn's map has both counts of every
  allowance, and the map of a premium account's included-scenario turn both counts of the GPT-6.2 Sol
  allowance alone. A turn for the map (`METERING_ROUTE`, §5) goes only for a model that has an allowance in
  the proxy's table (`gpt-6.2-astra` and `gpt-6.3-astra`, which are billed by credits, have one there too) and
  that the contract, asked on that UTC day, has as `available` and without a count of turns, on an account
  whose contract counts other entries: when the process has had no map with the model's two keys on that day,
  or when the counts are 30 minutes old and either its own turns have changed them or the model is used up by
  them. None went on the accounts tried: a premium account's contract counted every model with an allowance
  that it served, and a non-premium account's contract counted none (hypotheses §83 F256). Two are at least 30
  minutes apart. None goes while a throttle holds or the turn budget has no room for it and one request's turn
  above its reserve (hypotheses §37), or again on a UTC day on which one ended without a map, and no request
  waits for one. The turn's chat is deleted from the user's history afterwards (§8).
- The map isn't the same for every account. A premium account's had ten `…Word` keys on 2026-12-22. A
  non-premium account's had six more, for GPT-6.2 Astra, GPT-6.3 Astra and GPT-6.3 Supernova
  (`GPT62AstraQueryDailyWord`, `GPT63AstraQueryDailyWord`, `GPT63SupernovaQueryDailyWord` and their `Weekly`
  ones), all at 0, and there `ClaudeOpusQueryDailyWord` and `ClaudeOpusQueryWeeklyWord` were 0 too. The proxy
  counts the turns of the GPT-6.2 Astra and GPT-6.3 Astra entries on the keys of their names. The agent's ID
  for GPT-6.3 Supernova isn't known.
- One of a model's two counts at 0 and the other above it is an allowance used up for the first one's period:
  the proxy answers 429 `priority_access_exhausted` without a turn. So is the contract's count at 0 when no
  map has brought the other: it is the count of the period with fewer turns left. Both at 0 say nothing: a
  non-premium account had them so for `Opus5`, and the agent answered it. The turn is then sent, and the
  server's answer decides. So it is for an account that the contract lets pay with Copilot credits (M365
  served one with its keys at 0, hypotheses §73 F214), and until the contract has said whether it does.
- No turn goes on a model that is used up. Other turns' asks name it too when it is one of the picker's
  entries, but a turn on `Auto` asks only when it lasts longer than 5 minutes. So a request for a model that
  is used up has the contract asked on a connection of its own, at most every 5 minutes (a minute after an
  ask that failed), and its answer ends the 429s when it has turns left.
- The `/v1/chat/completions` responses of a model with an allowance carry what is left as
  `usage.x_m365_word_<model>_daily_remaining` or `…_weekly_remaining` (`METERED_BUDGETS` has the names): the
  one that the contract names, and both once a map of the day has come. `scripts/metering.mjs` prints the map
  and what the contract answers about the picker's entries and about one model of each other allowance whose
  model ID is known (with `--contracts-only` without a turn), and `scripts/office-agent-probe.mjs --contract`
  the contract's answer about an ID named.

The agent knows more IDs than the picker offers. The proxy has entries for four of them, which were seen
to reach models of their own on a premium account (hypotheses §78 F230):

| `selectedModel` | proxy model ID | allowance | seen on 2026-12-21 and 22 |
|---|---|---|---|
| `Opus5` | `claude-opus-5(word)` | 40 a day, 75 a week (`ClaudeOpusQueryDailyWord`, `ClaudeOpusQueryWeeklyWord`), shared with `Opus48` | answered an 8-house logic puzzle right in 4 turns of 4, after 389 to 736 s (the made-up ID in 172 s) |
| `Opus48` | `claude-opus-4.8(word)` | the same allowance as `Opus5` | answered that puzzle right in 5 turns of 6 in the Chat mode, and in the one turn tried without it (2026-12-23, on a non-premium account), after 15 to 25 minutes each with no frame between the agent's request for the document and the reply; given two such puzzles in one turn, said after 28 minutes that it had no verified solution of either; named three events of October and November 2025 that the `chat` backend's `claude-opus-4.8` named none of the same day, so it is not that model |
| `GPT56` | `gpt-5.6(word)` | none | replies in pieces; in the Chat mode named four to six of six dated events of May 2025 to June 2026 (8 turns) |
| `GPT55` | `gpt-5.5(word)` | none | replies in pieces; in the Chat mode named five or six of the same events (7 turns); fails at the level `none` |

The proxy names these entries as it names its other models, and the name doesn't say which model answers:
`GPT56` and `GPT55` named the winner of the NBA finals of June 2026, and the `chat` backend's `gpt-5.6` and
`gpt-5.5`, with and without Think Deeper, named the year before's in 12 turns of 12 (hypotheses §78 F230).
IDs without an entry: `gpt61sol` has an allowance of its own (`GPT61SolQueryDailyWord` 40,
`GPT61SolQueryWeeklyWord` 75) and answered a dated question as the made-up ID did. Asked about more IDs
(2026-12-22), the contract counts `Opus45`, `Opus46` and `Opus47` with `Opus5`; `Sonnet55`, `ClaudeSlot5` and
`ClaudeSlot7` with the Sonnet 5.5 entry; and `gpt62sol` and `GPT62-sol` with the GPT-6.2 Sol one
(`WORD_OTHER_BUDGETS`).

**Flights that name a model.** Word's session sent `…OfficeAgent.AgentRuntime.Gpt6SolModelAlias:False` and
`…OfficeAgent.EnableGpt6Sol:False`, and the agent then answered `GPT6-sol` as it answers a made-up ID.
With both `True` a model answered that streams its reply in pieces and sends its reasoning as
`ChainOfActions` thought entries. The proxy's session sends both `True`.

**What a turn holds** (the needle log of §73 F213, 2026-12-21 to 23; o200k tokens). Without the Chat mode, as
the proxy sends them: `Auto` answered 1,600,258 characters (621,077 tokens) and failed 1,700,266 (659,942)
(in the Chat mode it answered every size up to 1,700,266 and failed 1,800,290, 1,900,273 and 2,000,256 with
the generic failure); `GPT6-sol`, `GPT56` and `GPT55` each answered 2,200,326 characters (853,846 tokens) and
failed 2,300,334 (892,878), twice each; in the Chat mode all three answered 2,300,334, and `GPT6-sol` failed
2,600,322 (1,009,188). The Sonnet 5.5 and Opus 5.5 entries, `Opus5` and `Opus48` (it in either mode) answered
1,600,258 characters (621,077 tokens), the longest tried on them, and GPT-6.2 Sol's 1,000,291 (388,203), the
longest tried on it. `/v1/models` gives an entry the size answered in the mode the proxy sends it in, as
`context_window`: 620,000, 850,000 or 388,000. On a non-premium account every entry answered a turn of its
size there too, and `Auto` one of 2,200,326 characters (2026-12-23, n = 1 each, hypotheses §78 F241). A reply
of 28,892 characters (the integers to 6,000) arrived complete in the Chat mode.

**Reasoning levels** (2026-12-21 in the Chat mode, 2026-12-22 the GPT IDs without it, one to three turns
each). `GPT6-sol` answered at every level: at `none` it sent no reasoning and got a sum wrong in both modes,
and from `low` to `max` it was right, with up to 1,955 characters of reasoning (none in one turn of 12). The
Sonnet 5.5 entry answered at `none`, `medium` and `max`, and at `none` did the sum in its reply; `Auto`
answered alike at `none`, `medium`, `xhigh` and `max`; `Opus55` answered at `max`; `GPT56` answered at
`none`, `low` and `high`. `GPT56` and `GPT55` sent reasoning in one turn of seven each. `Gpt5Slot12` and
`GPT55` got the generic failure at `none` in both modes and answered at `low`, so the proxy sends their
`none` as `low`. For any other level, the proxy leaves it out of an entry's turns for an hour after a short
turn at it ended in the generic failure, whatever its cause, and sends the entry's own level instead.

### Excel

Excel's pane sends its turns to the same workflow (observed 2026-12-27 at 05:42Z, one turn; the agent was
probed that day on both kinds of account, in the pane's Chat mode and without it, and the next day on both
kinds without it: where no account is named below, hypotheses §82 says which). Its session and signals differ
from the session and signals of Word's pane in these places:

- **Session.** `clientMetadata.appName: "Excel"` and 427 flights, a `documentId` (the workbook's ID), a
  `docSessionId` that is the session's ID followed by `_singleProxy`, and no `privateMode` or
  `disabledServiceGroups`. The pane's `extensionConfigs` has one entry, the open workbook's session with
  Excel's calculation service and a token for it. The proxy sends the init that it sends for Word, with
  `extensionConfigs: []` and no `documentId`, and the agent answers: the workflow needs no session with a
  workbook.
- **Annotation types.** The pane activates thirteen of the OfficeAgent workflow, twelve of which Word's pane
  activated that day too, and eight of an `ExcelAgentExperimental` one. The proxy activates the six that it
  activates for Word.
- **AppContext.** `app: "Excel"`, `clientSurface: "copilot-sdx"`, no `isConversationHandoff`, and no reasoning
  level in its one turn. The proxy sends `isConversationHandoff: false` for every app, as Word's pane does.
- **Chat signal.** `content.includeCustomSkills: false`; `appMetadata: {excel: {installedAddIns: [],
  registeredFormulas: [], changeHistoryEnabled: true, skillsMenuLabel: "Manage plugins & skills",
  financeAgentClientTools: {tools: []}, activeDocumentMetadata: {fileType, webUrl}}}`;
  `provisionedFileMetadata`; `capabilities: {skills, connectors, plugins}`, without Word's `vertical-app`. The
  proxy sends these without `activeDocumentMetadata` and `provisionedFileMetadata`.
- **Model contract.** `appName: "excel"`, and an entry is `{modelId, displayName, buttonLabel, family,
  availabilityState, isDefault}`. The pane's asks named its conversation (`conversationId`); the proxy's asks
  name none.

**Modes.** The pane has three. Its Chat mode sends what the Chat mode of Word's pane does
(`interactionMode: "app_read_only"`, `isAgentInChatMode: true`), the mode that allows editing sends
`isAgentInChatMode: false` and no `interactionMode`, and a Plan mode sends `isAgentInChatMode: false` with
`content.planRequestType: "plan-query"`, and later `"execute-plan"` with a `planId`. The proxy sends every
Excel entry as the second does. In the Chat mode `GPT55` answered four of five bench tasks with a sentence
such as "I can't edit your project files in Chat mode", and solved four of the five without it; the seven
other entries that aren't billed by credits solved four or five in either mode (a non-premium account, §82
F255). Without the mode the longest turn that an entry answered was 100,000 characters shorter (below), and a
request without a client's tools can be taken for a change to the workbook or for another app's work. Sent as
the text alone, with web search off, a request for a table had the agent ask for a script that writes it (6
turns of 6, on six IDs; each reply then had the table), and the GPT-6.2 Sol entry, `GPT56` and `GPT55`
answered one for an email with "Please open Copilot in Outlook" and the like (4 turns of 4), where `Auto` and
the Sonnet 5.5 and Opus 5.5 entries wrote it (5 of 5).

**The functions that the agent asks the client for.** On every turn that wasn't cancelled or refused before
that, in either mode, the agent asked for `excel.executeScript` (`namespace: "excel"`,
`functionName: "executeScript"`, `timeoutMs: 60000`) with `argumentsJson`
`{script, allowUnsafeApis: false, rollbackOnError: false}`: one script of 21,473 characters, Office.js code
that describes the open workbook and ends in `return JSON.stringify(snapshot);`. Without the Chat mode it came
a median of 10.2 s after the signal on a conversation's first turn and 4.7 s on a later one, and the turn
ended after a median of 14.9 and 7.9 s (308 turns with a client's tools, hypotheses §82 F248). The client's
answer is one item of `contentType: "application/json"`:

```jsonc
{"scriptResponse": {"result": "<what the script returned, as a string>", "resultType": "success"}}   // or "noReturn", or "error"
```

For a new, empty workbook the pane's `result` was `{"activeCell": "Sheet1!A1", "selectedRanges": "Sheet1!A1",
"activeSheet": "Sheet1", "sheets": [{"name": "Sheet1", "tables": [], "charts": []}], "dashboardCount": 0,
"dashboards": [], "rulesCandidateCount": 0}`, and the proxy answers the describing script with that. With
`resultType: "error"` the `result` is a text for the model. Without the Chat mode a model that is asked to
change cells sends a script of its own, inside the agent's code (17,445 to 17,645 characters for a request
to enter six cells, with the arguments `captureWorkbookIdentity` and `__officeAgentProgressToken` as well),
and the agent asks for the describing script again at the turn's end. The proxy runs no script. It answers any
script but the describing one with `resultType: "error"` and a text that says that no workbook is open, that
this is not an error in the script, that running it again gives the same result, and to answer in the chat.
After that text each reply had what the script was to write (10 turns of 10: four that asked for values in
cells and six that asked for a table), and one model sent a second script. After a text that named only the
failure the model sent a second script in 3 turns of 4 and replied only that it couldn't (4 of 4; §82 F251).
An answer without `result` (`{"scriptResponse": {"error": …}}`) was "an unusable response" to the agent. The
pane also has an error answer, `OfficeAgentInvokeFunctionErrorResponse {code, message, messageToModel,
additionalDataJson}` with JSON-RPC codes (`-32601` for a function that the client doesn't have), in place of
the result one; the proxy doesn't send it. `finance_agent_client.discover_capabilities` is a second function:
the agent asked for it without the Chat mode when the signal had no `appMetadata` (7 turns of 7), and in none
with `financeAgentClientTools: {tools: []}` there. The proxy answers it with `{"tools": []}`. In the 423 turns
that carried a client's tools the agent asked for the describing script once each and for nothing else.

**Models.** A premium account's picker on 2026-12-27, and what the contract said of each entry that day:

| picker entry | `selectedModel` | proxy model ID | allowance (contract) |
|---|---|---|---|
| Auto | `Auto` | `auto(excel)` | none |
| Sonnet 5.5 | `ClaudeSlot7` | `claude-sonnet-5.5(excel)` | 80 a day |
| Opus 5.5 | `ClaudeSlot6` | `claude-opus-5.5(excel)` | 40 a day |
| GPT-6.2 Sol | `Gpt5Slot9` | `gpt-6.2-sol(excel)` | 40 a day |
| Fable 5.1 | `ClaudeSlot8` | `claude-fable-5.1(excel)_credit` | Copilot credits: `disabled_by_billing` (`no_access_policy`) |
| Fable 5.2 | `ClaudeSlot9` | `claude-fable-5.2(excel)_credit` | Copilot credits: `disabled_by_billing` (`no_access_policy`) |

The proxy has entries for four IDs that the picker didn't offer and that the agent answered with models of
their own (hypotheses §82 F252): `Gpt5Slot6` as `gpt-6.1-sol(excel)` (40 a day), `Opus5` as
`claude-opus-5(excel)` (40 a day, a count that `Opus45` to `Opus48`, `ClaudeOpus46`, `ClaudeSlot1`, `2`, `4`
and `10` to `14` share), and `GPT56` and `GPT55` as `gpt-5.6(excel)` and `gpt-5.5(excel)` (no allowance).
`Auto` was answered as the Sonnet 5.5 entry is, on both kinds of account and in either mode, and a made-up ID
by another model, one that writes its reply in pieces; of `Auto`'s turns that asked for a change to the cells,
the three whose pieces were counted came in pieces too. `Gpt5Slot2` and `GPT6-sol` were answered as a made-up
ID is. `Opus48` ended in the generic failure in 9 turns of 9, in either mode and on both kinds of account, so
Excel has no entry for it.

**Allowances.** The contract is the only thing that shows them: no account's `throttling.metering` map had a
key for Excel, and two of the agent's turns on metered IDs changed no key of a premium account's map while the
contract's counts rose by one each (§82 F250). It gave the count of the day for each allowance; no count of a
week has been seen. One unit an answered turn: at 09:00Z of that day each of the five counts had risen by the
number of answered turns on its IDs, and 211 turns on IDs without one had moved none. `Opus55` and
`anthropic-claude-opus-5-5` count with the Opus 5.5 entry, `Sonnet55` and `anthropic-claude-sonnet-5-5` with
the Sonnet 5.5 entry, and `gpt61sol` with `Gpt5Slot6`. So the proxy sends no turn to read Excel's counts
(`inMap: false` in `METERED_BUDGETS`): it has the contract's count of the day, less its own turns since, and
refuses a turn on a model whose count is at 0 (unless the account can pay with Copilot credits), or that the
contract has marked `disabled_by_usage`, or that the server refused. The `/v1/chat/completions` responses of a
model with an allowance carry `usage.x_m365_excel_<model>_daily_remaining`. A non-premium account's contract
gave no ID an allowance, and its credit-billed ones `disabled_by_billing` (`not_entitled`); the agent answered
its turns on every entry of the table but those. The agent's turns took none of that account's `chat` turns of
the day (`TotalTurnUsageDaily` was the same before and after 246 of them), and the agent answered after that
number was used up.

**Flights that the workflow reads.** Among Excel's 427 flights, `…OfficeAgent.OfficeAgent.<ID>ModelId:<model>`
names a model for 13 IDs (`ClaudeSlot6ModelId:custom-substrate-anthropic-claude-opus-5-5`,
`Gpt5Slot9ModelId:custom-substrate-gpt-6.2-sol`, `Gpt5Slot6ModelId:custom-substrate-gpt-61-sol`, …),
`…AugLoop.AgentMode.<ID>Label` and `…Enabled` are the picker's entries, and
`…AugLoop.DailyMeteringUnit.<ID>:<unit>` and `…WeeklyMeteringUnit.<ID>:<unit>` name the allowance of four IDs
(`ClaudeSlot7:ClaudeSonnet55DailyExcel`, `ClaudeSlot6:ClaudeOpus55QueryDailyExcel`,
`Gpt5Slot9:GPT62SolQueryDailyExcel`, `Gpt5Slot6:GPT61SolQueryDailyExcel`). The contract's answer depends on
them: without the metering flights it gave the Sonnet 5.5 and GPT-6.2 Sol entries and `Gpt5Slot6` no count
and the Opus 5.5 entry the count of `Opus5`, and without `Microsoft.Office.AugLoop.EnableDayBreakConsumption`
it denied the credit-billed entries with `not_entitled` where the pane's contract had `no_access_policy` (§82
F249). The proxy's session sends the 418 flights that have an `AugLoop` part in their name, so that its turns
count as the pane's turns do.

**What a turn holds** (the needle log, 2026-12-27; o200k tokens). Without the Chat mode, as the proxy sends
them, on a non-premium account: the Sonnet 5.5 and Opus 5.5 entries and `Opus5` answered 1,600,571 characters
(620,975 tokens) and failed 1,700,574; the GPT-6.2 Sol entry, `Gpt5Slot6`, `GPT56` and `GPT55` answered
2,200,625 (854,012) and failed 2,300,665. In the Chat mode the first three answered 1,700,574 and failed
1,800,577, and the first three GPT IDs answered 2,300,665 and failed 2,600,632. `Auto` answered as the first
three did, but for 1,700,574 characters without the Chat mode: a non-premium account's `Auto` answered that
turn, in 13 pieces, and a premium account's `Auto` failed it. Without the Chat mode a premium account's turns
on `Auto`, `GPT56` and `GPT55` had the same limits, and its five IDs with an allowance answered the lengths
above. `/v1/models` gives `context_window` 620,000 for `auto(excel)`, `claude-sonnet-5.5(excel)`,
`claude-opus-5.5(excel)` and `claude-opus-5(excel)`, and 850,000 for the four GPT entries. Replies of 28,892
characters (the integers to 6,000) arrived complete without the Chat mode, on `Auto` and on `GPT56`. A
non-premium account's conversation of dense logs had a summary in place of its first turns once it had passed
a length between 1.50M and 1.60M characters (582k and 621k tokens) on `Auto` and on the Sonnet 5.5 entry, and
`GPT56` still gave a marked line of each of nine logs at 3.38M characters, which doesn't show whether it had
their text (§82 F254).

**Reasoning levels** (a non-premium account). `Gpt5Slot9`, `Gpt5Slot6` and `GPT55` got the
generic failure at `none` in the Chat mode and without it (7 turns of 7) and answered with no level and at
`low`, so the proxy sends their `none` as `low`. `GPT56`, `Auto` and the Sonnet 5.5 and Opus 5.5 entries
answered at `none` in either mode.

**The agent's own script tool.** The agent can run scripts itself, with no request to the client: a turn's
chain of actions then has a step "Ran commands" with an action "Ran a script", or in two turns "Ran a command"
(`actionKind: "tool"`). It was seen only in the Chat mode: in 24 of 32 turns that asked for a sum "without
running any code or using any tools", and in three more turns, against none of 436 turns without
the mode (§82 F253). In the Chat mode a GPT ID wrote a sentence before it ("I'll verify the prime sum."),
which comes as a `thought` entry and which the proxy passes as reasoning. A step "Searched the web" came in
either mode, with the marks for the sources that Word's agent writes.

### PowerPoint

PowerPoint's pane doesn't send its turns to the OfficeAgent workflow. Its agent runs on another workflow,
`AugLoop_PptAgentExperimental_*`, over the same kind of session (observed 2026-12-27 at 05:47Z, one turn on
the Opus 5.5 entry in the pane's Chat mode; the agent was probed on the two days after that on both kinds of
account: where no account is named below, hypotheses §85 says which). The proxy uses it as the backend `ppt`:
`powerpoint-agent.ts` has the workflow, and the shared code of `augloop.ts` and `office-agent.ts` has the
session, a turn's timers, a stop, the model contract and the chats in the history.

**Session.** The pane's init is an `AugLoop_Powerpoint_Session_Protocol_PowerPointSessionInitMessage`, a
`SessionInitMessage` with the open file's `fileUrl` and `downloadUrl`, a `getItemsEndPoint` and
`documentOpenType: 1`. Its `clientMetadata` has `appName: "PowerPoint"`, `isClientTelemetrySampled: true` and
767 flights, and the socket's `Origin` is `https://powerpoint.officeapps.live.com`. The pane activated 37
annotation types, one of them twice, and 14 of them are of the agent's workflow. The proxy sends the plain
`SessionInitMessage` that it sends for Word, with no file, and 754 of the flights: those with an `AugLoop`
part in their name, without two whose values are identifiers. It activates six types:
`PptAgentExperimentalOutputAnnotation` (with apologies), `PptAgentExperimentalOutputAnnotationV1`,
`PptAgentExperimentalUserAllowedAnnotation`, `PptAgentExperimentalForbiddenAnnotation`,
`PptAgentExperimentalGetModelContractAnnotation` and `OfficeAgentModelSelectionAdjustedAnnotation`.

**The signals** have the base type `AugLoop_Signals_Signal`, and the chat signal `AugLoop_Core_TaskSignal`
before it:

| signal | body | answered by |
|---|---|---|
| `PptAgentExperimentalCheckPermissionSignal` | `{}` | `…UserAllowedAnnotation {isWebSearchEnabled, isEnterpriseSearchEnabled, isImageGenEnabledByPolicy}`, or `…ForbiddenAnnotation`, which hasn't been seen. All three were `true` in the sessions that sent the proxy's flights, on both kinds of account; web search and enterprise search were `false`, and the third field was absent, in a premium account's sessions that sent 4 to 8 flights |
| `PptAgentExperimentalGetModelContractSignal` | `{appName: "powerpoint", requestId, models}`, an entry as Excel's pane sends it, without `entryId` | `…GetModelContractAnnotation {appName, requestId, success, selectorEnabled, models}` |
| `PptAgentExperimentalSignal` | the turn (below); its item's ID is the turn's `queryId` | `…OutputAnnotation` items |
| `PptAgentExperimentalUpdateTaskSignal` | `{taskUpdateType: "TaskStatus", conversationId, taskId, taskStatus: "handled", resultId}` | `…TaskUpdateAnnotation {task: {taskId, status, …}, success}` |

The last one goes in an `…Internal_GetAnnotationsRequestMessage`, as a signal that the session doesn't keep
([The session](#the-session)). The pane sent it after its turn's final output (§85 F259), and so does
the proxy after each answered turn: the turn is a task of the session (`AugLoop_Core_TaskInformationAnnotation
{taskStatus: {taskId, state: "working", ttlInS, …}}` comes first for each turn), and this marks it handled.

**The chat signal.**

```jsonc
{
  "clientConfig": {"clientName": "Aurora", "clientUILocale": "en-US"},
  "queryId": "<uuid>",                       // also the signal's item ID
  "query": "<the user's message>",
  "allowResume": false,
  "conversation": {"conversationId": "<the server's ID, empty on a first turn>", "messages": []},
  "featureOverrides": {"WebSearchEnabled": true, "EnterpriseSearchEnabled": true, "SingleLineCOTEnabled": true},
  "agentModelType": "Opus55Med",             // the picker's entry
  "effort": "high",                          // a reasoning level, absent in the pane's turn
  "partData": [{"key": "<CRC-32>;<compressed size>;<size>;<method>", "name": "ppt/presentation.xml"}, …],
  "documentState": {"isDocDirty": false, "isCreateNewFromBlank": false, "isCreateNew": false, "isIrm": false, "slideCount": 1, "hasSection": false, "themeId": "<uuid>"},
  "documentConfig": {"documentId": "", "documentName": "", "documentType": "", "documentUrl": "<the file's URL>", "isReadOnly": false, "sensitivityLabel": {"id", "priority"}, "chatHistoryDocumentId": "<64 hex digits>"},
  "connections": [],
  "capabilities": {"skills": [], "plugins": [<the tenant's plugins>]},
  "imageGenerationConfig": {},
  "taskOperationParams": {"scenario": "PptAgentExperimental", "ttlInS": 172800},
  "isAgentInChatMode": true,                 // the pane's Chat mode
  "clientCapabilities": {"connectorFetchApproval": {…}, "supportsCreditContinuation": true, "deferredSensitivityLabelUpgrade": false}
}
```

The proxy sends this body with these differences. `documentConfig` carries no URL and no sensitivity label,
and `isReadOnly: true` (below). `documentState.themeId` is empty. `capabilities.plugins` is empty, and
`clientCapabilities` has no `connectorFetchApproval`. `EnterpriseSearchEnabled` and
`supportsCreditContinuation` are `false`: the first would let the agent answer from the user's files and mail,
and the second is for a client that can ask its user whether a turn may go on at the cost of Copilot credits.
`WebSearchEnabled` is `true`: the session's option for it (`webSearch`) is one that the proxy doesn't set.
`effort` is the request's reasoning level, where it has one, and `isAgentInChatMode` is `false` on every entry
(the two modes, below).

**The answer** is a series of `PptAgentExperimentalOutputAnnotation` items for the signal, each with the
turn's `queryId` and a `responseStatus`, `partial` until the last:

| after the signal | item |
|---|---|
| 1.7 s | `{taskId, sydneyConversationId}`: the server's ID for the conversation, which the next turn sends |
| 1.9 s | `{agentTelemetry: {toolsTelemetry: [], agentModelTypeUsed}}`: the model ID that the server serves the turn with |
| 2.3 s | `{chunkType: "thoughts_hardcoded", chunkContent: "<\|im_sep\|>**Mapping it out**", taskId, resultId, headerRotation}`: a phrase for the pane to show, from the lists in `headerRotation {beginningPhrases, genericPhrases, beginningDurationMs: 16000, intervalMs: 8000, startIndex}`; another one about every 30 s while nothing else comes, seven at most, the last about 190 s after the signal |
| 6.6 s | `{chunkType: "hook_call", chunkContent: "{\"messageType\":\"AdditionalInputStatus\",\"requestId\",\"conversationId\",\"state\":\"ready\"}"}`, and in some turns one with `"closed"` before the end: whether the agent takes more input for the running turn. It comes after the agent's reading of the presentation, also when that has failed (§85 F268) |
| | `{chunkType: "thoughts_generated", chunkContent: "<\|im_sep\|>**I’m checking the available files before giving clear guidance**"}`: a one-line summary of the model's reasoning (`SingleLineCOTEnabled`) |
| | `{chunkType: "response", chunkContent}`: the next piece of the reply |
| 12.7 s | `{finalResponse: {responseId, thoughts, assistantResponse, agentTelemetry, questionData?}, responseStatus: "complete", sydneyConversationId, modelDecision: {resolvedModel, resolvedEffort, resolvedExperimentalMode?}}` |

The times are medians over the turns that began a conversation and ended `complete` (a premium account,
2026-12-28 and 29, through the probe and the proxy). A turn that names a conversation gets no item of the
table's first kind: its `taskId` comes with the first of the server's phrases, and its final output has the
conversation's ID. Its first output, the one that names the model ID, came after 0.9 s, the `hook_call` after
3.3 s and the final output after 6.3 s (medians too). In 2 turns of 100 the `hook_call` came only after 128.5
and 286.8 s (§85 F268). When none of the agent's own work has come 60 s after a turn's signal, or the turn's
session ends before any has come, the proxy sends a conversation's first turn again on a new session, once
(the first session that closed before the turn's signal was sent doesn't count, as on the OfficeAgent
workflow), and takes the conversation of a later turn as lost (below). The turn that goes again names no
conversation, and the chat of the conversation that the first session's agent had named for it is deleted with
the turn's own chat. On the new session a turn that has had any output isn't given up after 60 s: the proxy
waits 3 hours for its next frame, as it does for a turn that has begun (§85 F264, F268).

`assistantResponse` is the whole reply, and `thoughts` every step again, the server's phrases too, each
after `<|im_sep|>`. The pieces can lack the reply's end: the pieces of 332 replies that ended with a code
fence lacked the fence's three characters (each such reply that was served as `Gpt62Sol`, and on a premium
account each other one that came in more than one piece), and the final text had them. The proxy passes
the pieces on as they come and then what the final text has beyond them, and it passes the generated steps
as reasoning and leaves the server's phrases out. `finalResponse.questionData {questions: [{id, header?,
questionText, options: [{label, description, value, tag?, recommended?}], multiSelect, type}]}` is a
question that the agent asks the user, with an empty `assistantResponse` when it asks in place of a reply
("Create a three-slide presentation about solar power." got "Choose a design style for your deck" with its
options): the proxy gives the question and its options as the reply's text. `agentTelemetry` in the final
output has `toolsTelemetry [{toolName, success, durationMs, …}]`, `resolvedModelConfig {effort,
experimentalMode}`, `baseDocumentCompositionTelemetry {slideCount, totalSizeBytes, …}` and a `scenario`
(`Area_Chat` and `Area_CreatePres` among others).

Without the pane's Chat mode an agent that changes the presentation sends `slide_activity` and `slide_update`
chunks and one or two `PptAgentExperimentalOutputAnnotationV1 {queryId, responseStatus: "streaming",
pptEditsPayload: {editId, basePresentation: {partInfos, …}, updatedPresentation: {partInfos, …}}}` items with
a `workflowExecutionCorrelation`, for the pane to apply the change to the open document and to answer. The
proxy applies no such change and answers none of these items; the turn's reply came 31 to 43 s after the last
of them (four turns), for example "Added “Hello” as slide 2, with no other content. [^1:slide_2^]". The agent
kept nothing of such a change: in the next turn of a conversation, which named the blank presentation's parts
again, it counted one slide (one conversation on the GPT-6.2 Sol entry, §85 H85c).

**The two modes.** `isAgentInChatMode: true` is the pane's "Chat only" mode, and no turn in that mode sent a
change to the presentation; with `false` the agent may change it. In the Chat mode the model is told so: the
Sonnet 5.6 entry, with the presentation sent as editable, began its reply to a request for a
table with "You've got Copilot set to "Chat only," so I can't make changes directly. To edit a
slide, open the "Chat only" menu and select "Allow editing."", and GPT-6.2 Sol declined a client's tools in 4
of 18 bench tasks and pi runs on a non-premium account ("I can’t inspect, fix, or verify your local Python
project from this chat."). Without the mode GPT-6.2 Sol took a message that carried only a tool's output for
one without a request: 20 of 44 of them in the bench got a remark such as "No PowerPoint edit was
specified, so I left the presentation unchanged. Please specify which slide to edit and what to change." The
Sonnet 5.5, Sonnet 5.6 and Opus 5.5 entries, and `Auto` served as `Sonnet55`, wrote no such reply in 189 turns
of the bench and pi without the mode on a premium account, 105 of them replies to a tool's output. The proxy
sends every entry without the mode. It puts a question after the outputs of a message that has only tools'
outputs and after a whole history that ends with a tool's output, and in a request with tools it asks once
more when the reply is that remark (§85 F266).

Other statuses seen: `error_missing_presentation_version` 2 s after a signal without `partData`;
`error_missing_part_datas` (with `missingDataPartInfos`) for parts that the session's store doesn't have (the
proxy then closes the session's connection, and the next turn opens a session whose store gets the parts);
`error_internal_error` 1.3 to 2.1 s after a signal on three IDs billed by Copilot credits;
`error_llm_sdk_auth_failed` 7.8 s after a signal on `Fable5` (a premium account); `error_query_canceled`
0.04 to 0.27 s after the cancel operation above, for a cancel that came after the first output (8 turns on
both kinds of account, six of them cancelled by the proxy after 60 s; in nine more cancelled turns the
connection closed before an answer to the cancel came; on a premium account a cancel sent 0.3 s after the
signal, before the first output, stopped nothing); `error_llm_prompt_too_long` for a turn that the model's
window can't hold (`Auto` and the Sonnet 5.5, Sonnet 5.6 and Opus 5.5 entries at 1.8M characters);
`error_container_session_execution_error` for the GPT-6.2 Sol entry's turns of 2.4M and 2.6M characters, and
for 3 turns of 244 to 6,637 characters, one of which got the remark above when it was sent again in a new
conversation; and `error_all_tools_failed`, with the model's reply in `assistantResponse`, when the agent's
reading of the presentation had failed, after 18 and 123 s (2 turns). The proxy takes that reply as the turn's
answer. A signal of 3.0M characters didn't reach the agent: the session answered its message 0.3 s later with
`AugLoop_Session_Protocol_ErrorResponse {error: "413 payload too large", code: 413}` (§85 F267). The proxy
then ends the turn at once, with the error code `message_too_large` ([The session](#the-session)).

On an Office app's agent the handler answers three of these endings with a 400 `context_length_exceeded` and
doesn't send the turn again: `error_llm_prompt_too_long` whatever the turn's length, `message_too_large`, and
`error_container_session_execution_error` on a turn of a million characters or more. A shorter turn that ends
with the last of these is sent once more, in a new conversation (§85 F267).

The proxy also acts on these, none of which has been seen on this agent: `error_rai_policy`,
`error_llm_content_filter`, `error_llm_usage_policy_block` and a status that begins with `error_dlp_blocked_`,
which are refusals by policy and end the turn `Disengaged`; `keep_alive`, `in_progress` and, outside the items
of a change, `streaming`, after which the turn goes on, as after `partial`; an unknown status that doesn't
begin with `error_`, in an output without a final response, after which the turn goes on too; and chunks of
the type `thoughts`, which it reads as `thoughts_generated` ones. It maps every other failure as it maps those
of the OfficeAgent workflow (`resultOfStatus`).

After its cancel the proxy waits 3 s at most for `error_query_canceled` and then sends the conversation's next
turn at once, where on the OfficeAgent workflow it first waits for `ConversationReady`. A `NetworkError`
apology came once in place of an output: the proxy sent the turn's signal again on the same session, as it
does on the OfficeAgent workflow, and the turn was answered (a non-premium account, 2026-12-29, §85 F268).

**The presentation.** The agent reads the open presentation on every turn (`toolsTelemetry` names
`fetch_presentation`), from the session's store ([The session](#the-session)), by the keys in `partData`.
A part's key is `<CRC-32>;<compressed size>;<size>;<compression method>`, the fields of the part's entry
in the file as decimal numbers. The keys of the pane's parts ended in `;8` (deflated), and those of the
proxy's parts, which aren't compressed, are `<CRC-32>;<size>;<size>;0`. The proxy has its own blank
presentation (11 parts, 7,560 bytes, one slide without shapes, no document properties), puts its parts into
each session's store before the session's first turn, and names them in every turn: no file is created
anywhere, and no document's URL is sent. The uploads that were answered at the first try took a median of
0.4 s, 99% of them 0.1 to 3.8 s and the others 5.4 to 10.6 s (§85 F260). A session whose store doesn't
take all 11 parts, or whose connection closes during the upload, is replaced once. The proxy sends
the presentation as read-only (`documentConfig.isReadOnly: true`), which the agent passes to the model and
doesn't enforce: without the Chat mode the GPT-6.2 Sol entry then wrote a requested table in its reply ("I
can’t insert the table into the read-only presentation, but here it is:"), where with `false` it put the
table on the slide, and `Auto` on a premium account, served as `Sonnet55`, put the table on the
slide nevertheless.

**Models.** A premium account's picker on 2026-12-27, the two other entries that its configuration has, and
what the server said of each ID (§85 F263 to F265, F267). The two sizes of GPT-6.2 Sol are from a
non-premium account, and everything else in the table is from a premium one:

| picker entry | `agentModelType` | proxy model ID | level without `effort` | contract (a premium account) | one turn read |
|---|---|---|---|---|---|
| Auto | `Auto` | `auto(ppt)` | served as `Sonnet55`, at `medium` in 78 turns of 80 and at `high` in 2 | – | 1,700,266 characters (659,942 tokens), and not 1,800,290 |
| Sonnet 5.5 | `Sonnet55` | `claude-sonnet-5.5(ppt)` | `high` | 80 turns a day | the same |
| Sonnet 5.6 | `Sonnet56` | `claude-sonnet-5.6(ppt)` | `low` | `available`, no count | the same |
| Opus 5.5 | `Opus55Med` | `claude-opus-5.5(ppt)` | `medium` | 40 turns a day | the same |
| GPT-6.2 Sol | `Gpt62Sol` | `gpt-6.2-sol(ppt)` | `high` | `available`, no count | 2,200,326 characters (853,846 tokens), and not 2,400,320 |
| none: GPT-6.2 Astra | `Gpt62` | `gpt-6.2-astra(ppt)_credit` | – | `disabled_by_billing`, `isUbb: true` | – |
| none: GPT-6.3 Astra | `Gpt63` | `gpt-6.3-astra(ppt)_credit` | – | `disabled_by_billing`, `isUbb: true` | – |

The server names the ID that it serves a turn with (`agentTelemetry.agentModelTypeUsed`, about 2 s into a
conversation's first turn and 1 s into a later one) and the level that the turn ran at (`modelDecision`). On
a premium account each of the picker's four entries that name a model was served under its own ID, and `Auto`
as `Sonnet55` or, at the levels `low`, `xhigh` and `max`, as `Opus55Med`; a turn on the made-up ID
`NotAModel123` was answered under that ID, at `medium` whatever `effort` said. Nine IDs outside the table were
named as another ID (`Opus5`, `Opus48`, `Opus47` and `Sonnet5` as `Opus55Med`; `Gpt61Sol`, `Gpt6Sol`, `Gpt56`,
`Gpt55` and `Gpt5` as `Gpt62Sol`), and the server knows two more, `Opus55` and `Opus56`: turns on them ran at
`low` without `effort`, and at `low`, `high` and `max` as sent (§85 F263). On a non-premium account each turn
that the agent answered was served as `Gpt62Sol`, whichever ID it named, a made-up one too: the proxy ends a
turn on an entry of its table other than `Auto` that is served with another ID (`Forbidden`,
`model_not_served`). A turn sent at `low`, `xhigh` or `max` ran at that level on each of the five entries, and
one sent at `medium` or `high` on `Auto`, `Sonnet56` and `Gpt62Sol`, on which those two levels were tried; a
turn sent at `none` runs at the entry's own level, so the proxy sends `none` as `low` on `Sonnet55`,
`Sonnet56`, `Opus55Med` and `Gpt62Sol`.

**Allowances.** Only the contract shows the table's two allowances: no account's `throttling.metering` map had
a key for them. Their counts didn't move with the turns of the probe and the proxy: 15 answered turns on each
left both at 0 used, where Excel's contract counted a turn by the next ask. Whether turns in PowerPoint's own
pane count isn't known (§85 H85a). So the proxy, which has the two in `METERED_BUDGETS` as
`powerpoint-sonnet-5.5` and `powerpoint-opus-5.5`, sends no turn to read them (`inMap: false`) and doesn't
subtract its own turns from their counts (`ownTurns: false`). It ends a turn for a used-up allowance
(`OutOfCredits`) when the contract has marked the turn's entry `disabled_by_usage`, or when an
`OfficeAgentModelSelectionAdjustedAnnotation` says so; neither has been seen on this agent. A count with 0
turns left refuses a turn by itself only when the contract has said that the account can't pay with Copilot
credits, and the proxy's ask has an entry billed by credits only when a turn is on one. The agent's turns took
none of a non-premium account's daily turns on the `chat` backend: 16 of the agent's turns changed none of the
35 keys of that account's metering map that the proxy doesn't read as budgets, `TotalTurnUsageDaily` among
them, and the agent answered 3 turns of 3 after that counter was used up (§85 F265).

`/v1/models` gives `context_window` 850,000 for `gpt-6.2-sol(ppt)` and 650,000 for the picker's four other
entries; the two entries billed by credits weren't measured and get 1,000,000. Any other ID before `(ppt)`
goes as the turn's `agentModelType` as it is. The `/v1/chat/completions` responses of `claude-sonnet-5.5(ppt)`
and `claude-opus-5.5(ppt)` carry what is left of the two allowances by the contract's last answer, as
`usage.x_m365_powerpoint_sonnet55_daily_remaining` and `usage.x_m365_powerpoint_opus55_daily_remaining`.

**The conversation is in the session.** A second turn on the session of the first, with the server's
conversation ID, had the first turn's code word. A turn on another session of the same account had nothing of
it, with that conversation ID and the same `chatHistoryDocumentId` (2 turns of 2), with the session flight
`…Copilot.EnableChatHistoryHydration:True`, and with the earlier turns in `conversation.messages` as `{role,
content}` items (7 turns: three under the pane's flights, one with `…EnableServerConversationId:False`, one
with `…EnableContainerHistoryFallbackSeeding:False`, and two on a session without flights; §85 F262). So the
proxy keeps a conversation's session:

- The connection of a session in which the agent keeps the conversation stays open for 60 minutes after its
  last turn, where the connection of a session of Word's agent or of Excel's agent closes after 10. The server
  closes a socket 20 minutes after the client's last message (above), and the proxy then connects to the
  session again at once. While no turn goes on it has three tries for that (above), and the connection closes
  when they fail. Two conversations were answered with the code words of their first turns, one 30 and one 60
  minutes after that turn, each on the session that the probe had kept so. A third session, which was to be
  kept for 120 minutes, was gone after 78: its socket closed 6 minutes after a reconnect, the next connect was
  answered with HTTP 504, and the one after it with another session key. It was one of 13 sessions that the
  service ended between 00:11Z and 01:53Z on 2026-12-29 while a proxy or the probe kept them without a turn,
  on both kinds of account; the 12 others had been without a turn for 1 to 7 minutes (§85 F262, H85b).
- Two sessions that were connected to again, one 20 s and one 5 minutes after its socket had closed, each
  still had its conversation and the presentation's parts. A connect 25 minutes after a socket had closed got
  another session: the answer named a new session key, and the turn ended `error_missing_part_datas`.
- A turn whose socket closes while it runs goes on: a socket was closed 22 s after a turn's signal, before any
  of the reply, and the session connected to again 6 s later. Every piece of the reply (63, the integers to
  600) and the final output came then, at once.
- A conversation is lost when its next turn can only go on another session: when the connection of its session
  has closed (as idle, after `error_missing_part_datas`, because the session was gone at a reconnect, or
  because every try to connect to it again failed, though the service can still have it), when the session's
  anonymous token has less than 10 minutes left or its Entra ID token has run out, when the agent hasn't begun
  the turn 60 s after its signal, or when the session ends before the turn has begun. The proxy's
  handler sends the history in a new conversation, as it does on the `chat` backend. A second such loss in
  one request ends the request with a 502 (`code: conversation_lost`), or, when part of the reply has
  already been streamed, with that reply; the next request then sends the history.

**History.** With the pane's flights (`…PowerPointOnline.Augloop.EnablePptAgentV2ConversationPrefix:True`
and `…EnableServerConversationId:True` among them) a turn's chat is stored with the `copilotReferenceId`
`PPTAgentV2-<the turn's chatHistoryDocumentId>` (3 chats of 3), and with no `documentConfig` as `PPTAgentV2`
alone. Without flights the reference was `PptAgent-<the conversation ID that the turn's signal named>`. The
pane's ID is 64 hex digits that identify the open document, and the pane lists a document's chats by that
reference. The proxy's conversations have no document: each sends its own ID, the SHA-256 of
`m365-copilot-proxy:<the proxy's conversation ID>`, so its chat is in no document's list. `GetChats` takes
`source: "powerpoint"`, `productThreadType: "PowerPoint"` and `threadType: "appchat"`, `DeleteConversation`
takes that `source`, and both take `X-Scenario: PowerPointSidepaneWorkCopilot`. The proxy deletes the chats
of its conversations as it deletes those of its conversations with Word's agent and Excel's agent. A
conversation goes on after the proxy has deleted its chat. In one conversation whose chat the history listed
after the first turn, and no longer after the deletion, the second turn didn't store the chat again (a premium
account, 2026-12-29, §85 F261). The proxy asks for the deletion again after a later turn in any case. Each of
the three turns without parts, which ended `error_missing_presentation_version`, left a chat too (§85 F259).
