import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

const getToken = vi.hoisted(() => vi.fn<() => Promise<string>>());
const enabledBackends = vi.hoisted(() => vi.fn(() => ["chat"]));
const trackRuntimeConversations = vi.hoisted(() => vi.fn(async () => 0));

vi.mock("@m365-copilot/core", () => ({
  getToken,
  enabledBackends,
  trackRuntimeConversations,
}));

describe("proxy startup auth plugin", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    enabledBackends.mockReturnValue(["chat"]);
    (globalThis as { defineNitroPlugin?: (fn: () => Promise<void>) => () => Promise<void> }).defineNitroPlugin =
      (fn) => fn;
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("prints Authentication succeeded after getToken resolves", async () => {
    const events: string[] = [];
    getToken.mockImplementation(async () => {
      events.push("getToken");
      return "tok";
    });
    const logSpy = vi.spyOn(console, "log").mockImplementation((msg?: unknown) => {
      events.push(`log:${String(msg)}`);
    });

    const { default: plugin } = await import("./plugins/auth");
    await plugin();

    expect(events).toEqual([
      "log:Authenticating...",
      "getToken",
      "log:Authentication succeeded",
    ]);
    expect(logSpy).toHaveBeenCalledWith("Authentication succeeded");
  });

  it("does not print Authentication succeeded when getToken fails", async () => {
    getToken.mockRejectedValue(new Error("boom"));
    const logSpy = vi.spyOn(console, "log").mockImplementation(() => {});
    const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});

    const { default: plugin } = await import("./plugins/auth");
    await expect(plugin()).rejects.toThrow("boom");

    expect(logSpy).toHaveBeenCalledWith("Authenticating...");
    expect(logSpy).not.toHaveBeenCalledWith("Authentication succeeded");
    expect(errSpy).toHaveBeenCalledWith("Auth failed: boom");
  });

  it("logs cleanup failures from trackRuntimeConversations without an unhandled rejection", async () => {
    enabledBackends.mockReturnValue(["chat", "cowork"]);
    getToken.mockResolvedValue("tok");
    trackRuntimeConversations.mockRejectedValue(new Error("ledger failed"));
    const logSpy = vi.spyOn(console, "log").mockImplementation(() => {});
    const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});

    const { default: plugin } = await import("./plugins/auth");
    await plugin();
    await vi.waitFor(() => expect(errSpy).toHaveBeenCalledWith("Failed to clean up Cowork/Code conversations: ledger failed"));
    expect(logSpy).toHaveBeenCalledWith("Authentication succeeded");
  });
});
