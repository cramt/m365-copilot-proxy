import { modelsPayloadFor } from "@m365-copilot/proxy-lib";

// Codex gets its model catalog, an Anthropic client the Anthropic list (modelsPayloadFor).
export default defineEventHandler(async (event) => await modelsPayloadFor({
  url: getRequestURL(event),
  userAgent: getRequestHeader(event, "user-agent") ?? null,
  anthropicVersion: getRequestHeader(event, "anthropic-version") ?? null,
}));
