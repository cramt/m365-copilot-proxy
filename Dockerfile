# syntax=docker/dockerfile:1

# Build stage
FROM node:24-bookworm-slim AS build

ENV PNPM_HOME="/pnpm"
ENV PATH="$PNPM_HOME:$PATH"
# Playwright is an optional browser-auth path; skip downloading browsers in CI/image builds
ENV PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD=1
RUN corepack enable

WORKDIR /app

# Copy workspace manifests first for better layer caching
COPY package.json pnpm-lock.yaml pnpm-workspace.yaml ./
COPY packages/core/package.json packages/core/
COPY packages/proxy-lib/package.json packages/proxy-lib/
COPY packages/proxy/package.json packages/proxy/
COPY packages/openclaw-plugin/package.json packages/openclaw-plugin/

RUN --mount=type=cache,id=pnpm,target=/pnpm/store \
    pnpm install --frozen-lockfile

# Copy sources and build
COPY . .
RUN pnpm -r build

# Runtime stage — Nitro node-server output is mostly self-contained
FROM node:24-bookworm-slim AS runtime

WORKDIR /app

# Non-root user
RUN groupadd --system --gid 1001 nodejs \
 && useradd --system --uid 1001 --gid nodejs nitro

# Nitro output + launcher
COPY --from=build --chown=nitro:nodejs /app/packages/proxy/.output ./.output
COPY --from=build --chown=nitro:nodejs /app/packages/proxy/bin ./bin

ENV NODE_ENV=production
# Listen on all interfaces inside the container (launcher defaults to 127.0.0.1)
ENV HOST=0.0.0.0
ENV NITRO_HOST=0.0.0.0
ENV PORT=4141
ENV NITRO_PORT=4141

USER nitro
EXPOSE 4141

CMD ["node", "bin/m365-proxy.mjs"]
