import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { deleteChatConversationWhenStored, deleteChatConversations, deleteCopilotChats, listCopilotChats, readCopilotHistory, type HistoryList } from "./copilot-history.js";
import { EXCEL_AGENT } from "./excel-agent.js";
import { listOfficeAgentChats } from "./office-agent.js";

/** A token with the claims that the history's headers name; nothing reads its signature. */
const token = `x.${Buffer.from(JSON.stringify({ oid: "user-oid", tid: "tenant-id", aud: "test", iss: "test", exp: 9_999_999_999 })).toString("base64url")}.y`;
const LIST: HistoryList = { source: "officeweb", threadType: "appchat", scenario: "OfficeWebIncludedCopilot" };

/** Every request sent to the history: its path, the list request of a GET, the body of a POST, and its headers. */
let calls: Array<{ path: string; method: string; request: Record<string, any>; headers: Record<string, string>; timed: boolean }>;
/** What the history answers, one per request; past them, a list without chats. */
let answers: Array<() => Response>;

beforeEach(() => {
  calls = [];
  answers = [];
  vi.stubGlobal("fetch", vi.fn(async (url: string, init: RequestInit = {}) => {
    const u = new URL(url);
    const request = init.method === "POST" ? JSON.parse(String(init.body)) : JSON.parse(u.searchParams.get("request") ?? "{}");
    calls.push({ path: u.origin + u.pathname, method: init.method ?? "GET", request, headers: init.headers as Record<string, string>, timed: init.signal instanceof AbortSignal });
    return (answers.shift() ?? (() => Response.json({ chats: [], result: { value: "Success" } })))();
  }));
});
afterEach(() => { vi.unstubAllGlobals(); });

/** A page of a list: chats with these IDs, and the state to send for the next page. */
const page = (ids: string[], syncState?: string, more: Record<string, unknown> = {}) => () =>
  Response.json({ chats: ids.map((conversationId) => ({ conversationId, tone: "Magic", ...more })), ...(syncState ? { syncState } : {}), result: { value: "Success" } });

describe("listCopilotChats", () => {
  it("asks for 1,000 chats a page with the list's values, and for the next page with the state that the last one brought, until a page names no state", async () => {
    answers = [page(["a", "b"], "state-1"), page(["c"], "state-2")];
    const chats = await listCopilotChats(token, LIST);
    expect(chats.map((c) => c.conversationId)).toEqual(["a", "b", "c"]);
    expect(calls.map((c) => c.path)).toEqual(Array(3).fill("https://substrate.office.com/m365Copilot/GetChats"));
    expect(calls[0]!.request).toEqual({ source: "officeweb", traceId: expect.stringMatching(/^[0-9a-f-]{36}$/), threadType: "appchat", MaxReturnedChatsCount: 1000 });
    expect(calls.map((c) => c.request.syncState)).toEqual([undefined, "state-1", "state-2"]);
    // The server answers 403 without a scenario, and each request has a time limit.
    expect(calls[0]!.headers).toMatchObject({ Authorization: `Bearer ${token}`, "X-Scenario": "OfficeWebIncludedCopilot", "X-AnchorMailbox": "Oid:user-oid@tenant-id", "X-RoutingParameter-SessionKey": "user-oid" });
    expect(calls.every((c) => c.timed)).toBe(true);
  });

  it("goes on after a page that is shorter than the one before it: the server leaves chats out of a page after it has read them", async () => {
    answers = [page(["a", "b", "c"], "s1"), page(["d"], "s2"), page(["e", "f"], "s3")];
    expect((await listCopilotChats(token, LIST)).map((c) => c.conversationId)).toEqual(["a", "b", "c", "d", "e", "f"]);
    expect(calls).toHaveLength(4);
  });

  it("ends at a page without a state, and at one that names the state that it was asked with", async () => {
    answers = [page(["a"])];
    expect(await listCopilotChats(token, LIST)).toHaveLength(1);
    expect(calls).toHaveLength(1);
    calls = [];
    answers = [page(["a", "b"], "same"), page(["b", "a"], "same"), page(["z"], "never asked for")];
    expect((await listCopilotChats(token, LIST)).map((c) => c.conversationId)).toEqual(["a", "b"]);
    expect(calls).toHaveLength(2);
  });

  it("goes on after a page without a new chat that names a next page, since the server can leave every chat of a batch out, and for three such pages in a row at most", async () => {
    answers = [page(["a"], "s1"), page([], "s2"), page(["b"], "s3"), page([])];
    expect((await listCopilotChats(token, LIST)).map((c) => c.conversationId)).toEqual(["a", "b"]);
    expect(calls.map((c) => c.request.syncState)).toEqual([undefined, "s1", "s2", "s3"]);
    calls = [];
    answers = [page(["a"], "s1"), page([], "s2"), page(["a"], "s3"), page([], "s4"), page(["never read"], "s5")];
    expect((await listCopilotChats(token, LIST)).map((c) => c.conversationId)).toEqual(["a"]);
    expect(calls).toHaveLength(4);
  });

  it("names the product for an app's list, and sends the list's other fields in place of the ones it has by default", async () => {
    await listCopilotChats(token, { ...LIST, source: "word", productThreadType: "Word", fields: { traceId: "", mergeWorkWebChats: true, MaxReturnedChatsCount: undefined } });
    expect(calls[0]!.request).toEqual({ source: "word", traceId: "", productThreadType: "Word", threadType: "appchat", mergeWorkWebChats: true });
  });

  it("rejects when the history answers with an error, or with a result that isn't a success: a list that wasn't read is not an empty one", async () => {
    answers = [page(["a"], "s1"), () => new Response("", { status: 403 })];
    await expect(listCopilotChats(token, LIST)).rejects.toThrow("GetChats answered HTTP 403");
    answers = [page(["a"], "s1"), () => Response.json({ chats: [], result: { value: "InternalError", message: "" } })];
    await expect(listCopilotChats(token, LIST)).rejects.toThrow("GetChats answered InternalError");
    // An answer that names no result is read as a list.
    answers = [() => Response.json({ chats: [{ conversationId: "a" }] })];
    expect(await listCopilotChats(token, LIST)).toHaveLength(1);
  });
});

describe("an app's list (listOfficeAgentChats)", () => {
  it("is asked for as the app's history pane asks, without a number of chats, and page after page", async () => {
    answers = [page(["x1", "x2"], "state-1", { tone: undefined, copilotReferenceId: "ExcelAgentV2" }), page(["x3"], "state-2", { tone: undefined, copilotReferenceId: "ExcelAgentV2" })];
    const chats = await listOfficeAgentChats(EXCEL_AGENT, token);
    expect(chats.map((c) => c.conversationId)).toEqual(["x1", "x2", "x3"]);
    expect(calls[0]!.request).toEqual({ source: "excel", traceId: "", productThreadType: "Excel", threadType: "appchat", mergeWorkWebChats: true });
    expect(calls[0]!.headers["X-Scenario"]).toBe("ExcelSidepaneWorkCopilot");
    expect(calls.map((c) => c.request.syncState)).toEqual([undefined, "state-1", "state-2"]);
  });
});

describe("readCopilotHistory", () => {
  it("has M365 Copilot Chat's conversations, each app's chats and the other clients' chats apart, each chat once, and takes only a chat that names a tone for a conversation of M365 Copilot Chat", async () => {
    answers = [
      // The list of every client's chats: the proxy's temporary chats, the chats of the Office apps' agents
      // and the chats of other clients.
      () => Response.json({
        chats: [
          { conversationId: "temporary-1", tone: "Magic" },
          { conversationId: "word-1", copilotReferenceId: "WordAgentV2" },
          { conversationId: "excel-1", copilotReferenceId: "ExcelAgentV2" },
          { conversationId: "with-an-agent", tone: "Gpt_5_5_Chat", copilotReferenceId: "0f".repeat(32) },
          { conversationId: "outlook-1", copilotReferenceId: "OutlookAuditLog", chatName: "" },
          { conversationId: "powerpoint-1", copilotReferenceId: `PPTAgentV2-${"0f".repeat(32)}` },
          { conversationId: "temporary-2", tone: "Grok_Auto", turnState: "Failed" },
        ],
        syncState: "s1",
      }),
      page([]),
      // The saved chats, for work and then for the web: one that the first list had too, and one without a tone,
      // which counts with the other clients' chats: a caller deletes the chats that it takes for
      // conversations of M365 Copilot Chat.
      page(["saved-1", "temporary-1"], "s2"),
      page([]),
      () => Response.json({ chats: [{ conversationId: "saved-2" }] }),
      // Word's list, with a conversation that names a tone too, then Excel's list, with a chat of Word's list too.
      () => Response.json({ chats: [{ conversationId: "word-1", copilotReferenceId: "WordAgentV2" }, { conversationId: "with-an-agent", tone: "Gpt_5_5_Chat" }] }),
      () => Response.json({ chats: [{ conversationId: "excel-1", copilotReferenceId: "ExcelAgentV2" }, { conversationId: "word-1", copilotReferenceId: "WordAgentV2" }, { conversationId: "excel-2", copilotReferenceId: "ExcelAgentV2" }] }),
    ];
    const history = await readCopilotHistory(token, {
      word: { source: "word", productThreadType: "Word", threadType: "appchat", scenario: "WordSidepaneWorkCopilot" },
      excel: { source: "excel", productThreadType: "Excel", threadType: "appchat", scenario: "ExcelSidepaneWorkCopilot" },
    });
    const ids = (chats: Array<Record<string, any>>) => chats.map((c) => c.conversationId);
    expect(ids(history.chat)).toEqual(["temporary-1", "with-an-agent", "temporary-2", "saved-1"]);
    expect({ word: ids(history.apps.word!), excel: ids(history.apps.excel!) }).toEqual({ word: ["word-1"], excel: ["excel-1", "excel-2"] });
    expect(ids(history.others)).toEqual(["outlook-1", "powerpoint-1", "saved-2"]);
    expect(calls.map((c) => [c.request.source, c.request.threadType, c.request.productThreadType, c.headers["X-Scenario"]])).toEqual([
      ["officeweb", "appchat", undefined, "OfficeWebIncludedCopilot"],
      ["officeweb", "appchat", undefined, "OfficeWebIncludedCopilot"],
      ["officeweb", "bizchat", undefined, "OfficeWebIncludedCopilot"],
      ["officeweb", "bizchat", undefined, "OfficeWebIncludedCopilot"],
      ["officeweb", "webchat", undefined, "OfficeWebIncludedCopilot"],
      ["word", "appchat", "Word", "WordSidepaneWorkCopilot"],
      ["excel", "appchat", "Excel", "ExcelSidepaneWorkCopilot"],
    ]);
  });

  it("has no app's chats without a list of an app, and counts them with the chats of the other clients", async () => {
    answers = [() => Response.json({ chats: [{ conversationId: "word-1", copilotReferenceId: "WordAgentV2" }, { conversationId: "a", tone: "Magic" }] })];
    const history = await readCopilotHistory(token);
    expect(history).toEqual({ chat: [{ conversationId: "a", tone: "Magic" }], apps: {}, others: [{ conversationId: "word-1", copilotReferenceId: "WordAgentV2" }] });
  });
});

describe("deleteCopilotChats and deleteChatConversations", () => {
  it("names the conversations and the client, and resolves to the ones that the history says it deleted", async () => {
    answers = [() => Response.json({ conversationIdsDeleted: ["a", "c"], result: { value: "Success", message: "2 conversation(s) and their chat data deleted." } })];
    expect(await deleteChatConversations(token, ["a", "b", "c"])).toEqual(["a", "c"]);
    expect(calls).toEqual([expect.objectContaining({ path: "https://substrate.office.com/m365Copilot/DeleteConversation", method: "POST", timed: true })]);
    expect(calls[0]!.request).toEqual({ conversationIdsToDelete: ["a", "b", "c"], source: "officeweb", traceId: expect.stringMatching(/^[0-9a-f-]{36}$/) });
    expect(calls[0]!.headers["X-Scenario"]).toBe("OfficeWebIncludedCopilot");
  });

  it("rejects after an HTTP error, an answer that isn't a success, and one without the list of what was deleted", async () => {
    answers = [() => new Response("", { status: 500 }), () => Response.json({ conversationIdsDeleted: [], result: { value: "InternalError" } }), () => Response.json({ result: { value: "Success" } })];
    await expect(deleteCopilotChats(token, LIST, ["a"])).rejects.toThrow("HTTP 500");
    await expect(deleteCopilotChats(token, LIST, ["a"])).rejects.toThrow("InternalError");
    await expect(deleteCopilotChats(token, LIST, ["a"])).rejects.toThrow("without conversationIdsDeleted");
  });

  it("sends nothing once its signal has aborted", async () => {
    vi.mocked(fetch).mockImplementationOnce(async (_url, init) => { init?.signal?.throwIfAborted(); return Response.json({ conversationIdsDeleted: [] }); });
    const stop = new AbortController();
    stop.abort();
    await expect(deleteChatConversations(token, ["a"], stop.signal)).rejects.toThrow();
  });
});

describe("deleteChatConversationWhenStored", () => {
  const none = () => Response.json({ conversationIdsDeleted: [], result: { value: "Success" } });
  const named = () => Response.json({ conversationIdsDeleted: ["turn-1"], result: { value: "Success" } });
  const tokens = () => vi.fn(async () => token);

  it("asks again until the history names the conversation as deleted", async () => {
    answers = [none, named, named];
    const getToken = tokens();
    expect(await deleteChatConversationWhenStored(getToken, "turn-1", [0, 0, 0])).toBe(true);
    expect(calls.map((c) => c.request.conversationIdsToDelete)).toEqual([["turn-1"], ["turn-1"]]);
    expect(getToken).toHaveBeenCalledTimes(2);
  });

  it("gives up after its last delay, and goes on after a request that failed", async () => {
    answers = [none, () => new Response("", { status: 500 }), none];
    expect(await deleteChatConversationWhenStored(tokens(), "turn-1", [0, 0, 0])).toBe(false);
    expect(calls).toHaveLength(3);
    calls = [];
    answers = [() => new Response("", { status: 500 }), named];
    expect(await deleteChatConversationWhenStored(tokens(), "turn-1", [0, 0])).toBe(true);
    // No token: nothing is sent, and it doesn't reject.
    calls = [];
    expect(await deleteChatConversationWhenStored(async () => { throw new Error("offline"); }, "turn-1", [0])).toBe(false);
    expect(calls).toHaveLength(0);
  });

  it("lets the process end during a wait, and keeps it running for a caller that awaits the result", async () => {
    const timeouts = vi.spyOn(globalThis, "setTimeout");
    /** The timer of the wait that was started with this delay. */
    const waitOf = (ms: number) => timeouts.mock.results[timeouts.mock.calls.findIndex(([, delay]) => delay === ms)]!.value as NodeJS.Timeout;
    answers = [named, named];
    const background = deleteChatConversationWhenStored(tokens(), "turn-1", [7]);
    expect(waitOf(7).hasRef()).toBe(false);
    const awaited = deleteChatConversationWhenStored(tokens(), "turn-1", [9], { keepAlive: true });
    expect(waitOf(9).hasRef()).toBe(true);
    expect(await Promise.all([background, awaited])).toEqual([true, true]);
    timeouts.mockRestore();
  });
});
