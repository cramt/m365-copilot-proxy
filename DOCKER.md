# Docker

Multi-arch images (`linux/amd64`, `linux/arm64`) are built by the
[Docker nightly](.github/workflows/docker-nightly.yml) workflow and published to
GitHub Container Registry:

```text
ghcr.io/<owner>/m365-copilot-proxy:nightly
ghcr.io/<owner>/m365-copilot-proxy:latest
```

On this fork the images are at `ghcr.io/maurerr/m365-copilot-proxy`.

## Pull and run

Credentials still go in `~/.config/opencode-m365/secrets.json` (see the main
[README](README.md#2-configure-credentials)). Mount that directory into the
container:

```sh
docker pull ghcr.io/maurerr/m365-copilot-proxy:nightly

mkdir -p ~/.config/opencode-m365
# create secrets.json as documented in the README

docker run --rm -p 4141:4141 \
  -v "$HOME/.config/opencode-m365:/home/nitro/.config/opencode-m365" \
  ghcr.io/maurerr/m365-copilot-proxy:nightly
```

Point any OpenAI-compatible client at `http://localhost:4141/v1`.

## Image details

- Base: `node:24-alpine` runtime; app runs as non-root user `nitro`
- Listens on `0.0.0.0:4141` (`HOST` / `PORT`)
- Healthcheck hits `/health`
- Tags: `nightly` (schedule / manual / this branch), `latest` (default branch),
  `sha-<commit>`, and `YYYYMMDD` on scheduled runs
- Rebuilds nightly at 02:00 UTC and on changes to `Dockerfile` / package sources
