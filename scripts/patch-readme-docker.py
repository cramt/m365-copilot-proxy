#!/usr/bin/env python3
"""Inject Docker nightly install section into upstream README."""
from pathlib import Path

text = Path("README.md").read_text()
old = """### 1. Install

```sh
git clone https://github.com/cramt/m365-copilot-proxy
cd m365-copilot-proxy
pnpm install
pnpm build
```

### 2. Configure credentials"""

new = """### 1. Install

```sh
git clone https://github.com/cramt/m365-copilot-proxy
cd m365-copilot-proxy
pnpm install
pnpm build
```

### 1a. Install with Docker (nightly image)

Multi-arch images (`linux/amd64`, `linux/arm64`) are built by the
[Docker nightly](.github/workflows/docker-nightly.yml) workflow and published to
GitHub Container Registry:

```text
ghcr.io/<owner>/m365-copilot-proxy:nightly
ghcr.io/<owner>/m365-copilot-proxy:latest
```

On this fork the images are at `ghcr.io/maurerr/m365-copilot-proxy`. Full details: **[DOCKER.md](DOCKER.md)**.

```sh
docker pull ghcr.io/maurerr/m365-copilot-proxy:nightly

mkdir -p ~/.config/opencode-m365
# create secrets.json as documented below

docker run --rm -p 4141:4141 \\
  -v "$HOME/.config/opencode-m365:/home/nitro/.config/opencode-m365" \\
  ghcr.io/maurerr/m365-copilot-proxy:nightly
```

Point any OpenAI-compatible client at `http://localhost:4141/v1`.

The image listens on `0.0.0.0:4141`, runs as a non-root user, and includes a `/health` healthcheck. Rebuilds run on a nightly schedule and when `Dockerfile` / package sources change (`nightly`, `latest`, `sha-<commit>` tags).

### 2. Configure credentials"""

if old not in text:
    raise SystemExit("install anchor not found in upstream README")

Path("README.md").write_text(text.replace(old, new, 1))
print("patched", Path("README.md").stat().st_size)
