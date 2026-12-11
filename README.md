# m365-copilot-proxy

Use Microsoft 365 Copilot as an LLM backend for OpenAI-compatible coding agents like [pi](https://pi.dev/) and [OpenClaw](https://docs.openclaw.ai/). Wraps M365 Copilot's WebSocket/SignalR API in an OpenAI-compatible interface with tool calling support.

> **Want the gory protocol details?** See [docs/m365-copilot-api.md](docs/m365-copilot-api.md) — a full write-up of M365 Copilot's undocumented WebSocket API: auth, SignalR frames, tones/models, throttling, the "Disengaged" filter, and the Copilot Studio agent trick that makes tool calling work.

## How it works

See the full documentation in the repository history for protocol details, packages, and setup.

## Setup

### Prerequisites

- Node.js 24+
- pnpm 10+
- A **work or school (Entra ID) account** with M365 Copilot Chat (personal Microsoft accounts are not supported)

### 1. Install from source

```sh
git clone https://github.com/cramt/m365-copilot-proxy
cd m365-copilot-proxy
pnpm install
pnpm build
```

### 1a. Install with Docker (nightly image)

Multi-arch images (`linux/amd64`, `linux/arm64`) are built by the
[Docker nightly](.github/workflows/docker-nightly.yml) workflow and published to GHCR.

Full instructions: **[DOCKER.md](DOCKER.md)**.

```sh
docker pull ghcr.io/maurerr/m365-copilot-proxy:nightly

mkdir -p ~/.config/opencode-m365
# create secrets.json (see Configure credentials below)

docker run --rm -p 4141:4141 \
  -v "$HOME/.config/opencode-m365:/home/nitro/.config/opencode-m365" \
  ghcr.io/maurerr/m365-copilot-proxy:nightly
```

Point any OpenAI-compatible client at `http://localhost:4141/v1`.

> **Note:** This README on the `docker-support` branch is a focused Docker contribution
> branch. For the complete upstream README (auth, models, environment variables, etc.),
> see [cramt/m365-copilot-proxy](https://github.com/cramt/m365-copilot-proxy).

### 2. Configure credentials

Create `~/.config/opencode-m365/secrets.json`:

```json
{
  "email": "you@company.com",
  "password": "your-password",
  "mfaSecret": "YOUR_TOTP_BASE32_SECRET"
}
```

See the upstream README for TOTP enrollment, interactive approval, Edge login, and related options.

### 3. Use as standalone proxy

```sh
m365-proxy 4141
# or via Docker as above
```

Then point any OpenAI-compatible client at `http://localhost:4141/v1`.

## License

[MIT](LICENSE).
