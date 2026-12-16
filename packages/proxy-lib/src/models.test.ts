import { afterEach, describe, expect, it, vi } from "vitest";

vi.mock("@m365-copilot/core", async (importOriginal) => ({
  ...await importOriginal<typeof import("@m365-copilot/core")>(),
  runtimeCatalog: vi.fn(async () => ["gpt-6.2-astra", "gpt-6.2-sol-substrate"]),
}));

import { buildModelsPayload, modelsPayloadFor } from "./index.js";

afterEach(() => vi.unstubAllEnvs());

describe("model input capabilities", () => {
  it("advertises images for Chat aliases and backend-labelled models", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,cowork,code");
    vi.stubEnv("M365_DEFAULT_BACKEND", "chat");
    const { data } = await buildModelsPayload();
    for (const id of ["gpt-6.2-astra", "claude-sonnet-5.5", "gpt-6.2-astra(chat)_272k_credit"]) {
      expect(data.find((m) => m.id === id)?.input_modalities).toEqual(["text", "image"]);
    }
  });

  it("keeps Cowork and Code models text-only without changing their windows", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,cowork,code");
    vi.stubEnv("M365_DEFAULT_BACKEND", "chat");
    const { data } = await buildModelsPayload();
    for (const backend of ["cowork", "code"]) {
      expect(data.find((m) => m.id === `gpt-6.2-astra(${backend})_885k_credit`)).toMatchObject({
        input_modalities: ["text"],
        context_window: 885_000,
      });
    }
  });

  it("uses the resolved backend when an alias defaults to Cowork", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,cowork,code");
    vi.stubEnv("M365_DEFAULT_BACKEND", "cowork");
    const { data } = await buildModelsPayload();
    expect(data.find((m) => m.id === "gpt-6.2-astra")?.input_modalities).toEqual(["text"]);
    expect(data.find((m) => m.id === "claude-sonnet-5")?.input_modalities).toEqual(["text", "image"]);
    expect(data.find((m) => m.id === "gpt-6.2-astra(chat)_272k_credit")?.input_modalities).toEqual(["text", "image"]);
  });

  it("gives Codex's catalog entries the same capabilities", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,cowork,code");
    vi.stubEnv("M365_DEFAULT_BACKEND", "cowork");
    const { models } = await modelsPayloadFor({ url: new URL("http://localhost/v1/models?client_version=0.178.0"), userAgent: "codex_cli_rs/0.178.0" }) as unknown as { models: Array<Record<string, unknown>> };
    const modalities = (slug: string) => models.find((m) => m.slug === slug)?.input_modalities;
    expect(modalities("gpt-6.2-astra")).toEqual(["text"]);
    expect(modalities("claude-sonnet-5")).toEqual(["text", "image"]);
    expect(modalities("gpt-6.2-astra(cowork)_885k_credit")).toEqual(["text"]);
    expect(modalities("gpt-6.2-astra(chat)_272k_credit")).toEqual(["text", "image"]);
  });
});
