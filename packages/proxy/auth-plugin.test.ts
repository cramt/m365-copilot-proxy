import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

const getToken = vi.hoisted(() => vi.fn<() => Promise<string>>());
const enabledBackends = vi.hoisted(() => vi.fn(() => ["chat"]));
const trackRuntimeConversations = vi.hoisted(() => vi.fn(async () => 0));
const trackOfficeAgentChats = vi.hoisted(() => vi.fn(async (_apps: unknown[]) => 0));
const enabledOfficeAgents = vi.hoisted(() => vi.fn((): unknown[] => []));

vi.mock("@m365-copilot/core", () => ({
  getToken,
  enabledBackends,
  enabledOfficeAgents,
  trackRuntimeConversations,
  trackOfficeAgentChats,
}));

describe("proxy startup auth plugin", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    enabledBackends.mockReturnValue(["chat"]);
    enabledOfficeAgents.mockReturnValue([]);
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

  it("deletes what earlier proxies left only for the backends that are enabled, once the token is there", async () => {
    getToken.mockResolvedValue("tok");
    const logSpy = vi.spyOn(console, "log").mockImplementation(() => {});
    const { default: plugin } = await import("./plugins/auth");
    await plugin();
    expect(trackRuntimeConversations).not.toHaveBeenCalled();
    expect(trackOfficeAgentChats).not.toHaveBeenCalled();

    const word = { backend: "word" };
    enabledBackends.mockReturnValue(["chat", "word"]);
    enabledOfficeAgents.mockReturnValue([word]);
    trackOfficeAgentChats.mockResolvedValue(2);
    await plugin();
    await Promise.resolve();
    expect(trackRuntimeConversations).not.toHaveBeenCalled();
    expect(trackOfficeAgentChats).toHaveBeenCalledTimes(1);
    expect(trackOfficeAgentChats).toHaveBeenCalledWith([word]);
    expect(logSpy).toHaveBeenCalledWith("Deleted 2 chat(s) of the Office apps' agents an earlier proxy left in Copilot history");

    enabledBackends.mockReturnValue(["chat", "code"]);
    enabledOfficeAgents.mockReturnValue([]);
    await plugin();
    expect(trackRuntimeConversations).toHaveBeenCalledTimes(1);
    expect(trackOfficeAgentChats).toHaveBeenCalledTimes(1);
  });

  it("does not print Authentication succeeded when getToken fails", async () => {
    getToken.mockRejectedValue(new Error("boom"));
    enabledOfficeAgents.mockReturnValue([{ backend: "word" }]);
    const logSpy = vi.spyOn(console, "log").mockImplementation(() => {});
    const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});

    const { default: plugin } = await import("./plugins/auth");
    await expect(plugin()).rejects.toThrow("boom");
    expect(trackOfficeAgentChats).not.toHaveBeenCalled();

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

  it("logs cleanup failures from trackOfficeAgentChats without an unhandled rejection", async () => {
    enabledBackends.mockReturnValue(["chat", "word"]);
    enabledOfficeAgents.mockReturnValue([{ backend: "word" }]);
    getToken.mockResolvedValue("tok");
    trackOfficeAgentChats.mockRejectedValue(new Error("ledger failed"));
    const logSpy = vi.spyOn(console, "log").mockImplementation(() => {});
    const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});

    const { default: plugin } = await import("./plugins/auth");
    await plugin();
    await vi.waitFor(() => expect(errSpy).toHaveBeenCalledWith("Failed to clean up the chats of the Office apps' agents in Copilot history: ledger failed"));
    expect(logSpy).toHaveBeenCalledWith("Authentication succeeded");
    // The start doesn't wait for the cleanup, which can take five minutes.
    trackOfficeAgentChats.mockReturnValue(new Promise(() => {}));
    await plugin();
  });
});
