# Docker

Multi-arch images (`linux/amd64`, `linux/arm64`) are published to
`ghcr.io/cramt/m365-copilot-proxy`.

## Run

```sh
mkdir -p ~/.config/opencode-m365
# create secrets.json as described under "Configure credentials" in the README

docker run --rm --init -p 127.0.0.1:4141:4141 \
  --user "$(id -u):$(id -g)" \
  -v "$HOME/.config/opencode-m365:/home/nitro/.config/opencode-m365" \
  ghcr.io/cramt/m365-copilot-proxy:latest
```

Point any OpenAI-compatible client at `http://localhost:4141/v1`.

## Sign-in

The image ships Chromium for the automated (email + password + TOTP) sign-in
(`secrets.json`). There is no display, so interactive approval does not work
inside the container. For push-only MFA or FIDO2, sign in on a desktop first and
mount the resulting `msal-cache.json`.

## Network exposure

Anyone who can reach the port spends your M365 account. The example publishes it
on loopback only. To expose it further, set `M365_PROXY_KEY`.

## Tags

- `latest`: newest build from the default branch
- `nightly`, `YYYYMMDD`: scheduled builds (02:00 UTC)
- `sha-<commit>`: a specific commit
