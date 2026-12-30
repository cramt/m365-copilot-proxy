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

  it("lists Word's models text-only with the ID their turns send, and reads the runtime's catalog only for Cowork or Code", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,word");
    const { runtimeCatalog } = await import("@m365-copilot/core");
    vi.mocked(runtimeCatalog).mockClear();
    const { data } = await buildModelsPayload();
    expect(data.find((m) => m.id === "claude-opus-5.5(word)")).toMatchObject({
      context_window: 620_000,
      x_m365_measured_window: 620_000,
      input_modalities: ["text"],
      x_m365_backend: "word",
      x_m365_model: "claude-opus-5.5",
      x_m365_office_model: "Opus55",
      x_m365_uses_credits: false,
    });
    expect(data.find((m) => m.id === "auto(word)")).toMatchObject({ context_window: 620_000, x_m365_office_model: "Auto" });
    expect(data.find((m) => m.id === "claude-fable-5.2(word)_credit")).toMatchObject({ x_m365_uses_credits: true });
    expect(data.some((m) => /\((cowork|code)\)/.test(m.id))).toBe(false);
    expect(runtimeCatalog).not.toHaveBeenCalled();
  });

  it("lists Excel's models text-only with the ID their turns send and the window measured without the pane's Chat mode", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,excel");
    const { data } = await buildModelsPayload();
    expect(data.find((m) => m.id === "claude-opus-5.5(excel)")).toMatchObject({
      context_window: 620_000,
      x_m365_measured_window: 620_000,
      input_modalities: ["text"],
      x_m365_backend: "excel",
      x_m365_model: "claude-opus-5.5",
      x_m365_office_model: "ClaudeSlot6",
      x_m365_uses_credits: false,
    });
    expect(data.find((m) => m.id === "gpt-6.2-sol(excel)")).toMatchObject({ context_window: 850_000, x_m365_office_model: "Gpt5Slot9" });
    expect(data.find((m) => m.id === "auto(excel)")).toMatchObject({ context_window: 620_000, x_m365_office_model: "Auto" });
    expect(data.find((m) => m.id === "claude-fable-5.1(excel)_credit")).toMatchObject({ x_m365_uses_credits: true, x_m365_office_model: "ClaudeSlot8" });
    expect(data.some((m) => /\(word\)/.test(m.id))).toBe(false);
  });

  it("lists PowerPoint's models text-only with the ID their turns send and the measured window, and the two that M365 bills by credits as such", async () => {
    vi.stubEnv("M365_BACKENDS", "chat,ppt");
    const { data } = await buildModelsPayload();
    expect(data.filter((m) => m.id.includes("(ppt)")).map((m) => m.id)).toEqual([
      "claude-sonnet-5.5(ppt)",
      "claude-sonnet-5.6(ppt)",
      "claude-opus-5.5(ppt)",
      "gpt-6.2-sol(ppt)",
      "auto(ppt)",
      "gpt-6.2-astra(ppt)_credit",
      "gpt-6.3-astra(ppt)_credit",
    ]);
    expect(data.find((m) => m.id === "claude-opus-5.5(ppt)")).toMatchObject({
      context_window: 650_000,
      x_m365_measured_window: 650_000,
      input_modalities: ["text"],
      x_m365_backend: "ppt",
      x_m365_model: "claude-opus-5.5",
      x_m365_office_model: "Opus55Med",
      x_m365_uses_credits: false,
    });
    expect(data.find((m) => m.id === "gpt-6.2-sol(ppt)")).toMatchObject({ context_window: 850_000, x_m365_office_model: "Gpt62Sol" });
    expect(data.find((m) => m.id === "auto(ppt)")).toMatchObject({ context_window: 650_000, x_m365_office_model: "Auto", x_m365_uses_credits: false });
    const credit = data.find((m) => m.id === "gpt-6.2-astra(ppt)_credit");
    expect(credit).toMatchObject({ x_m365_uses_credits: true, x_m365_office_model: "Gpt62" });
    expect(credit).not.toHaveProperty("x_m365_measured_window");
    expect(data.some((m) => /\((word|excel)\)/.test(m.id))).toBe(false);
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
