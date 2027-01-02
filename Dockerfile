# syntax=docker/dockerfile:1

# Build natively: the pruned output is plain JS, so one build fits every arch
FROM --platform=$BUILDPLATFORM node:24-bookworm-slim AS build

ENV PNPM_HOME=/pnpm PATH=/pnpm:$PATH PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD=1
RUN corepack enable
WORKDIR /app

COPY package.json pnpm-lock.yaml pnpm-workspace.yaml ./
COPY packages/core/package.json packages/core/
COPY packages/proxy-lib/package.json packages/proxy-lib/
COPY packages/proxy/package.json packages/proxy/
COPY packages/openclaw-plugin/package.json packages/openclaw-plugin/

RUN --mount=type=cache,id=pnpm,target=/pnpm/store \
    pnpm install --frozen-lockfile \
      --filter m365-copilot-proxy --filter '@m365-copilot/proxy...'

COPY . .
# Drop the Windows-only WAM broker (and its native binaries) and sourcemaps
RUN pnpm --filter '@m365-copilot/proxy...' build \
 && cd packages/proxy/.output \
 && rm -rf server/node_modules/@azure/msal-node-extensions \
           server/node_modules/@azure/msal-node-runtime \
           server/node_modules/keytar \
 && find . -name '*.map' -delete \
 && test -z "$(find . -name '*.node')"

FROM node:24-alpine AS runtime
WORKDIR /app

# The automated (email + password + TOTP) sign-in drives a real browser
RUN apk add --no-cache chromium

RUN addgroup -S -g 1001 nodejs \
 && adduser -S -u 1001 -G nodejs -h /home/nitro nitro \
 && install -d -o nitro -g nodejs /home/nitro/.config /home/nitro/.config/opencode-m365

# Left root-owned, so the app user can't modify its own code
COPY --link --from=build /app/packages/proxy/.output ./.output
COPY --link --from=build /app/packages/proxy/bin ./bin

# HOME is pinned so `--user` keeps finding the mounted config; XDG dirs give
# Chromium somewhere writable under any UID
ENV NODE_ENV=production HOST=0.0.0.0 PORT=4141 \
    HOME=/home/nitro CHROMIUM_PATH=/usr/bin/chromium-browser \
    XDG_CONFIG_HOME=/tmp/.config XDG_CACHE_HOME=/tmp/.cache
USER nitro
EXPOSE 4141

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s \
  CMD ["node", "-e", "fetch('http://127.0.0.1:'+process.env.PORT+'/health').then(r=>process.exit(r.ok?0:1),()=>process.exit(1))"]

CMD ["node", "bin/m365-proxy.mjs"]
