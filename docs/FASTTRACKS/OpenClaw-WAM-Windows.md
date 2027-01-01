# FastTrack: Microsoft 365 Copilot in OpenClaw via WAM (Windows)

**This runbook is for Windows.** A local agent (OpenClaw) using Microsoft 365 Copilot as its LLM
backend — through the unofficial `m365-copilot-proxy`. Sign-in is handled by **WAM** (Windows Web
Account Manager): you pick the account in the native Windows dialog, and the proxy stores neither
your password nor a refresh token (the Windows broker manages it).

---

## Before you start — risk

- This is an unofficial, reverse-engineered M365 Copilot client — use at your own risk, within
  your tenant's acceptable-use policy.
- Sign-in happens as you; the sessions are visible in the tenant's monitoring.
- The `full`/`yolo` policy leaves command execution wide open (the model runs any command
  without asking). On a client machine without IT consent this is usually not allowed.

---

## Requirements (one-time)

You need a **work/school (Entra ID)** account with access to M365 Copilot Chat. Everything else
you install below. All commands run in **PowerShell on Windows**.

### Install the tools

In PowerShell (`npm` ships with Node.js):

```powershell
winget install OpenJS.NodeJS.LTS
winget install Git.Git
```

Open a **new** PowerShell window (so PATH is refreshed), then install pnpm and OpenClaw:

```powershell
npm install -g pnpm@10
npm install -g openclaw@latest --allow-scripts=openclaw
```

> Required versions: Node.js 24.16+ or 26.1+, pnpm 10+.
> On npm 11.15 or older, drop `--allow-scripts=openclaw`.

> Paths assume the user `Mariusz.Ferdyn` and the repo directory
> `C:\Users\Mariusz.Ferdyn\m365-copilot-proxy`. If you cloned elsewhere, adjust them.

---

# PART A — Installation (one-time)

## A1. Build the proxy

```powershell
cd C:\Users\Mariusz.Ferdyn
git clone https://github.com/cramt/m365-copilot-proxy
cd m365-copilot-proxy
pnpm install
pnpm approve-builds      # select @azure/msal-node-extensions and keytar (required for WAM)
pnpm build
```

> If WAM later reports a missing native module: `pnpm -r rebuild keytar`, then `pnpm build`.

## A2. Connect OpenClaw in a separate `m365` profile

A separate profile leaves your existing OpenClaw configuration untouched.

```powershell
openclaw --profile m365 onboard --non-interactive --accept-risk --skip-health `
  --auth-choice custom-api-key --custom-provider-id m365 `
  --custom-base-url http://127.0.0.1:4141/v1 --custom-model-id gpt-5.5-think-deeper `
  --custom-no-auth --custom-compatibility openai `
  --skip-channels --skip-search --skip-skills --skip-hooks --no-install-daemon --gateway-port 19789

openclaw --profile m365 config set tools.profile coding
```

## A3. Enable full command execution (once; it is saved)

```powershell
openclaw --profile m365 config set tools.exec.mode full
openclaw --profile m365 exec-policy preset yolo
```

> You run the gateway in the foreground in a window (Part B) — no service at all. If you ever
> installed it as a service, remove it once so it doesn't hold port 19789:
> `openclaw --profile m365 gateway uninstall` (keeps config, sessions, workspace).

---

# PART B — Daily startup

## Step 1 — Proxy (window 1, keep it open)

```powershell
cd C:\Users\Mariusz.Ferdyn\m365-copilot-proxy
$env:M365_AUTH_MODE='wam'; $env:M365_ENABLE_INTERACTIVE_APPROVAL='1'; $env:M365_BACKENDS='chat'; $env:M365_FORCE_AGENT='1'; $env:M365_FRAMING_VARIANT='relay_batch'; $env:M365_AVOID_THROTTLING='1'; node packages\proxy\bin\m365-proxy.mjs 4141
```

`M365_ENABLE_INTERACTIVE_APPROVAL='1'` stays on permanently — when the token is cached, sign-in
is still silent; the account-picker window only opens if the silent refresh fails.

## Step 2 — Gateway (window 2, keep it open)

```powershell
openclaw --profile m365 gateway run --port 19789
```

## Step 3 — Test the proxy and start working (window 3)

First a quick proxy test through PowerShell:

```powershell
Invoke-RestMethod http://127.0.0.1:4141/v1/models | ConvertTo-Json -Depth 4
```

Chat test:

```powershell
$body = '{"model":"m365-copilot","messages":[{"role":"user","content":"Hello"}]}'
Invoke-RestMethod -Method Post -Uri http://127.0.0.1:4141/v1/chat/completions -ContentType "application/json" -Body $body
```

If the model list and a model reply came back — launch the OpenClaw text interface
(TUI, Text User Interface — runs in the terminal window) in the same window:

```powershell
openclaw --profile m365
```

Rules that make the model act instead of "just talking":

1. **Fresh session** — type `/new` at the start. A history of earlier refusals discourages the
   model from trying.
2. **Small steps, separate commands** — say it explicitly in the prompt: "each operation as a
   SEPARATE command, don't combine into one big script".
3. **Split large files** — M365 truncates a single reply at ~11–12k characters; break a larger
   app into files (e.g. `index.html` + a separate `.js`).
4. **Open the browser with `Invoke-Item`**, not `Start-Process` (the latter fails on the
   launcher guard even under yolo).
5. **Trust the disk, not the model** — M365 can confabulate (it invents links and
   "confirmations"). Verify the result yourself: `dir <path>`.

### Example prompt (Tetris in 2 files)

```
Do everything yourself, each operation as a SEPARATE command (do not combine into one big script):
1. Make sure the directory C:\Users\Mariusz.Ferdyn\TETRIS exists.
2. Write to C:\Users\Mariusz.Ferdyn\TETRIS\index.html just the skeleton: HTML with a <canvas>, CSS in <style>, and at the end <script src="tetris.js"></script> — a plain script, NOT type="module".
3. Write to C:\Users\Mariusz.Ferdyn\TETRIS\tetris.js the complete Tetris logic running on the same canvas and the same ids as in index.html: falling pieces, rotate and move with arrow keys, clearing full lines, scoring, game over.
4. Open the game with: Invoke-Item 'C:\Users\Mariusz.Ferdyn\TETRIS\index.html'
At the end, print the full directory path.
```

Verify:

```powershell
dir C:\Users\Mariusz.Ferdyn\TETRIS
```

---

## Stop

Ctrl+C in the proxy window and in the gateway window. Nothing stays in the background — there is
no service.
