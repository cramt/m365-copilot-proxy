// The offline parts of delete-conversations.mjs: its options, what of a history it selects, the lines it
// prints before it deletes, how it sends the deletions, and its whole run on a history that the test gives.
// It sends no request to M365.
import { PassThrough } from "node:stream";
import { describe, expect, it, vi } from "vitest";
import { AT_ONCE, BATCH, SURFACES, askOn, batches, datedAt, deleteAll, formatSummary, otherClients, parseOptions, run, selectConversations } from "./delete-conversations.mjs";

const at = (iso) => Date.parse(iso);
/** A history as core's readCopilotHistory gives it. */
const history = {
  chat: [
    { conversationId: "c1", tone: "Magic", createTimeUtc: at("2026-12-27T09:30:15.500Z") },
    { conversationId: "c2", tone: "Grok_Auto", createTimeUtc: at("2026-12-20T00:00:00.000Z") },
    { conversationId: "c3", tone: "Mai_Pro", createTimeUtc: at("2026-12-18T08:15:10.250Z") },
  ],
  apps: {
    word: [{ conversationId: "w1", createTimeUtc: at("2026-12-27T05:10:00.000Z") }, { conversationId: "w2", createTimeUtc: "2026-12-27T05:20:30Z" }, { conversationId: "w3", createTimeUtc: at("2026-12-26T21:45:00.000Z") }],
    excel: [{ conversationId: "x1" }],
    ppt: [{ conversationId: "p1", createTimeUtc: at("2026-12-27T08:05:40.000Z") }, { conversationId: "p2", createTimeUtc: at("2026-12-26T19:00:00.000Z") }],
  },
  others: [
    // A client that the script has no surface for, under a made-up name: its reference names the client, then a hyphen, then an ID for the one chat.
    { conversationId: "a1", copilotReferenceId: `OtherAgentV1-${"0f".repeat(32)}` },
    { conversationId: "a2", copilotReferenceId: `OtherAgentV1-${"1e".repeat(32)}` },
    { conversationId: "o1", copilotReferenceId: "OutlookAuditLog" },
    { conversationId: "o2", copilotReferenceId: "OutlookAuditLog" },
    { conversationId: "u1" },
  ],
};

describe("parseOptions", () => {
  it("deletes from every surface by default, asks first, and has no time", () => {
    expect(SURFACES).toEqual(["chat", "word", "excel", "ppt"]);
    expect(parseOptions([])).toEqual({ only: ["chat", "word", "excel", "ppt"], since: null, dryRun: false, yes: false });
  });

  it("takes the surfaces of --only in the script's own order, whatever their case", () => {
    expect(parseOptions(["--only", "Excel, chat"]).only).toEqual(["chat", "excel"]);
    expect(parseOptions(["--only", "PPT,word"]).only).toEqual(["word", "ppt"]);
    expect(parseOptions(["--only=word", "--dry-run", "--yes"])).toMatchObject({ only: ["word"], dryRun: true, yes: true });
  });

  it("refuses a surface that it doesn't know, and an empty list", () => {
    for (const only of ["outlook", "chat,cowork", "", ","]) expect(() => parseOptions(["--only", only]), only).toThrow(/--only takes chat, word, excel, ppt, not /);
  });

  it("reads --since as a date from 00:00 UTC, or as a time with its zone", () => {
    expect(parseOptions(["--since", "2026-12-27"]).since).toBe(at("2026-12-27T00:00:00.000Z"));
    expect(parseOptions(["--since", "2026-12-27T10:00:00Z"]).since).toBe(at("2026-12-27T10:00:00.000Z"));
    expect(parseOptions(["--since", "2026-12-27T10:00:00.250+02:00"]).since).toBe(at("2026-12-27T08:00:00.250Z"));
  });

  it("refuses a time without a zone, which would be the machine's local time, and anything that is no time", () => {
    for (const since of ["2026-12-27T10:00:00", "yesterday", "2h", "12/27/2026", "2026-13-45", "2026-02-30", "2026-04-31T10:00:00Z"]) expect(() => parseOptions(["--since", since]), since).toThrow(/--since takes a date/);
  });

  it("refuses an option that it doesn't have, with the usage", () => {
    expect(() => parseOptions(["--all"])).toThrow(/Usage: node scripts\/delete-conversations\.mjs/);
  });
});

describe("selectConversations", () => {
  it("has every conversation of the surfaces named, in the order named", () => {
    const selected = selectConversations(history, { only: ["chat", "word", "excel", "ppt"], since: null });
    expect(selected.map(({ name, chats }) => [name, chats.map((c) => c.conversationId)])).toEqual([["chat", ["c1", "c2", "c3"]], ["word", ["w1", "w2", "w3"]], ["excel", ["x1"]], ["ppt", ["p1", "p2"]]]);
    expect(selectConversations(history, { only: ["excel"], since: null })).toEqual([{ name: "excel", chats: history.apps.excel }]);
  });

  it("with a time, has the ones that the history dates at that time or later, and none without a date", () => {
    const selected = selectConversations(history, { only: ["chat", "word", "excel", "ppt"], since: at("2026-12-27T05:20:30.000Z") });
    expect(selected.map(({ chats }) => chats.map((c) => c.conversationId))).toEqual([["c1"], ["w2"], [], ["p1"]]);
  });

  it("has nothing for a surface that the history has no list of", () => {
    expect(selectConversations({ chat: [], apps: {}, others: [] }, { only: ["word"], since: null })).toEqual([{ name: "word", chats: [] }]);
  });

  it("reads the history's date of a chat, a number of milliseconds or a time in text with its zone", () => {
    expect(datedAt({ createTimeUtc: 1_800_000_000_000 })).toBe(1_800_000_000_000);
    expect(datedAt({ createTimeUtc: "2026-12-27T05:20:30Z" })).toBe(at("2026-12-27T05:20:30.000Z"));
    expect(datedAt({ createTimeUtc: "2026-12-27T07:20:30+02:00" })).toBe(at("2026-12-27T05:20:30.000Z"));
    expect(datedAt({ createTimeUtc: "2026-12-27T05:20:30" })).toBeNaN();
    expect(datedAt({})).toBeNaN();
  });
});

describe("formatSummary", () => {
  const selected = selectConversations(history, { only: ["chat", "word", "excel", "ppt"], since: null });
  const COUNTED = [
    "The script doesn't distinguish the conversations that you had yourself (in",
    "the Copilot app, on the web or in an Office app's pane) from the ones that a",
    "proxy or a probe opened: the table counts both.",
  ];

  it("names the account and the time of the reading, then each surface's count and its oldest and newest conversation, the total, whose conversations are counted, and what is not deleted", () => {
    expect(formatSummary({ account: "user@contoso.com", readAt: "2026-12-27T10:40:00.000Z", since: null, selected, others: history.others }).split("\n")).toEqual([
      "Copilot history of user@contoso.com, read 2026-12-27T10:40:00.000Z",
      "Surface  Conversations  Oldest dated              Newest dated",
      "chat                 3  2026-12-18T08:15:10.250Z  2026-12-27T09:30:15.500Z",
      "word                 3  2026-12-26T21:45:00.000Z  2026-12-27T05:20:30.000Z",
      "excel                1  -                         -",
      "ppt                  2  2026-12-26T19:00:00.000Z  2026-12-27T08:05:40.000Z",
      "Total                9",
      ...COUNTED,
      "Not deleted: 5 chats of other clients (OtherAgentV1 2, OutlookAuditLog 2, unnamed 1)",
    ]);
  });

  it("says from which time on, and has no line for other clients' chats when there are none", () => {
    const since = at("2026-12-27T00:00:00.000Z");
    const lines = formatSummary({ account: "user@contoso.com", readAt: "2026-12-27T10:40:00.000Z", since, selected: selectConversations(history, { only: ["chat"], since }), others: [] }).split("\n");
    expect(lines).toEqual([
      "Copilot history of user@contoso.com, read 2026-12-27T10:40:00.000Z: the conversations that it dates at 2026-12-27T00:00:00.000Z or later",
      "Surface  Conversations  Oldest dated              Newest dated",
      "chat                 1  2026-12-27T09:30:15.500Z  2026-12-27T09:30:15.500Z",
      "Total                1",
      ...COUNTED,
    ]);
  });

  it("says nothing of whose conversations are counted when it counts none", () => {
    const none = selectConversations(history, { only: ["chat"], since: at("2027-01-01T00:00:00.000Z") });
    expect(formatSummary({ account: "user@contoso.com", readAt: "t", since: null, selected: none, others: history.others }).split("\n")).toEqual([
      "Copilot history of user@contoso.com, read t",
      "Surface  Conversations  Oldest dated  Newest dated",
      "chat                 0  -             -",
      "Total                0",
      "Not deleted: 5 chats of other clients (OtherAgentV1 2, OutlookAuditLog 2, unnamed 1)",
    ]);
  });

  it("counts one chat of another client in the singular", () => {
    expect(formatSummary({ account: "a", readAt: "t", since: null, selected: [], others: [history.others[2]] }).split("\n").at(-1)).toBe("Not deleted: 1 chat of other clients (OutlookAuditLog 1)");
    expect(otherClients([])).toBe("");
  });
});

describe("deleteAll", () => {
  const ids = (n) => Array.from({ length: n }, (_, i) => `id-${i}`);

  it("names 10 conversations a request, has at most 8 requests going at once, and counts what the history says it deleted", async () => {
    expect([BATCH, AT_ONCE]).toEqual([10, 8]);
    expect(batches(ids(25)).map((group) => group.length)).toEqual([10, 10, 5]);
    let running = 0;
    let most = 0;
    const send = vi.fn(async (group) => {
      most = Math.max(most, ++running);
      await new Promise((resolve) => setTimeout(resolve, 2));
      running--;
      return group.filter((id) => id !== "id-7"); // one that the history doesn't have
    });
    const progress = [];
    expect(await deleteAll(ids(205), send, { onProgress: (p) => progress.push(p) })).toEqual({ deleted: 204, errors: [] });
    expect(send).toHaveBeenCalledTimes(21);
    expect(send.mock.calls.map(([group]) => group.length).sort((a, b) => a - b)).toEqual([5, ...Array(20).fill(10)]);
    expect(new Set(send.mock.calls.flatMap(([group]) => group)).size).toBe(205);
    expect(most).toBe(8);
    expect(progress).toHaveLength(21);
    expect(progress.at(-1)).toEqual({ asked: 205, deleted: 204, of: 205 });
  });

  it("goes one request at a time when told to", async () => {
    let running = 0;
    const send = vi.fn(async (group) => {
      expect(++running).toBe(1);
      await new Promise((resolve) => setTimeout(resolve, 1));
      running--;
      return group;
    });
    expect(await deleteAll(ids(30), send, { atOnce: 1 })).toEqual({ deleted: 30, errors: [] });
    expect(send.mock.calls.map(([group]) => group[0])).toEqual(["id-0", "id-10", "id-20"]);
  });

  it("sends a request that failed once more, and goes on with the other conversations when that fails too", async () => {
    const send = vi.fn()
      .mockRejectedValueOnce(new Error("HTTP 500")).mockResolvedValueOnce(ids(10)) // the first group: again, and answered
      .mockRejectedValueOnce(new Error("HTTP 503")).mockRejectedValueOnce(new Error("HTTP 503 again")) // the second: failed twice
      .mockImplementation(async (group) => group);
    expect(await deleteAll(ids(26), send, { retryAfterMs: 0, atOnce: 1 })).toEqual({ deleted: 16, errors: ["HTTP 503 again"] });
    expect(send).toHaveBeenCalledTimes(5);
  });

  it("sends nothing for no conversation", async () => {
    const send = vi.fn();
    expect(await deleteAll([], send)).toEqual({ deleted: 0, errors: [] });
    expect(send).not.toHaveBeenCalled();
  });
});

describe("run", () => {
  /** What a run reads, deletes, prints and asks with: a history that loses what `send` deletes. */
  const world = ({ canAsk = false, answer = "", sendFails = () => false, failsAfterDeleting = () => false, keeps = [] } = {}) => {
    const now = structuredClone(history);
    const io = {
      sent: [], out: [], err: [], questions: [], reads: 0,
      read: async () => { io.reads++; return { account: "user@contoso.com", history: structuredClone(now) }; },
      send: async (surface, ids) => {
        io.sent.push({ surface, ids });
        if (sendFails(surface, ids)) throw new Error("HTTP 500");
        const gone = ids.filter((id) => !keeps.includes(id));
        now.chat = now.chat.filter((c) => !gone.includes(c.conversationId));
        for (const name of Object.keys(now.apps)) now.apps[name] = now.apps[name].filter((c) => !gone.includes(c.conversationId));
        if (failsAfterDeleting(surface, ids)) throw new Error("HTTP 500");
        return gone;
      },
      canAsk,
      ask: async (question) => { io.questions.push(question); return answer; },
      now: () => new Date("2026-12-27T10:40:00.000Z"),
      retryAfterMs: 0,
    };
    io.out = Object.assign((line) => io.out.lines.push(line), { lines: [] });
    io.err = Object.assign((line) => io.err.lines.push(line), { lines: [] });
    return io;
  };
  const sentIds = (io) => io.sent.flatMap(({ ids }) => ids).sort();
  const others = history.others.map((c) => c.conversationId);

  it("lists and deletes nothing with --dry-run, also with --yes", async () => {
    const io = world({ canAsk: true, answer: "yes" });
    expect(await run(["--dry-run", "--yes"], io)).toBe(0);
    expect(io.sent).toEqual([]);
    expect(io.questions).toEqual([]);
    expect(io.reads).toBe(1);
    expect(io.out.lines.at(-1)).toBe("Nothing deleted (--dry-run).");
    expect(io.out.lines[0]).toContain("chat                 3");
    expect(io.out.lines[0]).toContain("ppt                  2");
    expect(io.out.lines[0]).toContain("the table counts both.");
  });

  it("deletes nothing and exits 2 without --yes when there is no terminal to ask on", async () => {
    const io = world();
    expect(await run([], io)).toBe(2);
    expect(io.sent).toEqual([]);
    expect(io.questions).toEqual([]);
    expect(io.err.lines).toEqual([expect.stringContaining("Nothing deleted: there is no terminal to ask on")]);
  });

  it("asks once with the count and the account, and deletes nothing after any answer but yes", async () => {
    for (const answer of ["", "y", "no", "yes please"]) {
      const io = world({ canAsk: true, answer });
      expect(await run([], io)).toBe(2);
      expect(io.sent).toEqual([]);
      expect(io.questions).toEqual([expect.stringMatching(/^Delete these 9 conversations from the Copilot history of user@contoso\.com\? This can't be undone\./)]);
      expect(io.out.lines.at(-1)).toBe("Nothing deleted.");
    }
  });

  it("asks about one conversation in the singular, and deletes it only after the answer yes", async () => {
    for (const [answer, status, sent] of [["no", 2, []], ["yes", 0, [{ surface: "excel", ids: ["x1"] }]]]) {
      const io = world({ canAsk: true, answer });
      expect(await run(["--only", "excel"], io)).toBe(status);
      expect(io.questions).toEqual(["Delete this conversation from the Copilot history of user@contoso.com? This can't be undone. Type yes to delete it: "]);
      expect(io.sent).toEqual(sent);
    }
  });

  it("rejects, and deletes nothing, when the input ends at the question, also behind a yes that no Enter followed", async () => {
    for (const typed of ["", "yes"]) {
      const io = world({ canAsk: true });
      const input = new PassThrough();
      io.ask = (question) => askOn(input, new PassThrough(), question);
      input.end(typed);
      await expect(run([], io)).rejects.toThrow("Nothing deleted: the question got no answer.");
      expect(io.sent).toEqual([]);
    }
  });

  it("deletes after the line that was typed at the question, when it is yes", async () => {
    for (const [typed, status, deletions] of [["no\n", 2, 0], ["yes\n", 0, 4]]) {
      const io = world({ canAsk: true });
      const input = new PassThrough();
      io.ask = (question) => askOn(input, new PassThrough(), question);
      input.write(typed);
      expect(await run([], io)).toBe(status);
      expect(io.sent).toHaveLength(deletions);
    }
  });

  it("deletes what was listed after the answer yes, each surface by its own name, and never a chat of another client", async () => {
    const io = world({ canAsk: true, answer: " Yes " });
    expect(await run([], io)).toBe(0);
    expect(io.sent).toEqual([{ surface: "chat", ids: ["c1", "c2", "c3"] }, { surface: "word", ids: ["w1", "w2", "w3"] }, { surface: "excel", ids: ["x1"] }, { surface: "ppt", ids: ["p1", "p2"] }]);
    expect(sentIds(io).some((id) => others.includes(id))).toBe(false);
    expect(io.out.lines.slice(-5)).toEqual([
      "chat: the history says it deleted 3 of 3",
      "word: the history says it deleted 3 of 3",
      "excel: the history says it deleted 1 of 1",
      "ppt: the history says it deleted 2 of 2",
      "Left of them in the history, read again: chat 0, word 0, excel 0, ppt 0",
    ]);
  });

  it("with --yes doesn't ask, and deletes only the surfaces of --only and what the history dates at --since or later", async () => {
    const io = world({ canAsk: true, answer: "no" });
    expect(await run(["--yes", "--only", "word,chat", "--since", "2026-12-27"], io)).toBe(0);
    expect(io.questions).toEqual([]);
    expect(io.sent).toEqual([{ surface: "chat", ids: ["c1"] }, { surface: "word", ids: ["w1", "w2"] }]);
    expect(io.out.lines.at(-1)).toBe("Left of them in the history, read again: chat 0, word 0");
  });

  it("sends nothing and exits 0 when nothing is selected", async () => {
    const io = world();
    expect(await run(["--yes", "--since", "2027-01-01"], io)).toBe(0);
    expect(io.sent).toEqual([]);
    expect(io.out.lines.at(-1)).toBe("Nothing to delete.");
  });

  it("exits 1 when a request failed twice, and when the history still lists a conversation that it was to delete", async () => {
    const failing = world({ sendFails: (surface) => surface === "word" });
    expect(await run(["--yes"], failing)).toBe(1);
    expect(failing.sent.filter(({ surface }) => surface === "word")).toHaveLength(2);
    expect(failing.err.lines).toContain("word: a request failed twice: HTTP 500");
    expect(failing.out.lines.at(-1)).toBe("Left of them in the history, read again: chat 0, word 3, excel 0, ppt 0");
    // A request that failed twice though the history had deleted its conversations: nothing is left, and the status is 1.
    const late = world({ failsAfterDeleting: (surface) => surface === "excel" });
    expect(await run(["--yes"], late)).toBe(1);
    expect(late.err.lines).toContain("excel: a request failed twice: HTTP 500");
    expect(late.out.lines.at(-1)).toBe("Left of them in the history, read again: chat 0, word 0, excel 0, ppt 0");
    const kept = world({ keeps: ["c2"] });
    expect(await run(["--yes"], kept)).toBe(1);
    expect(kept.out.lines).toContain("chat: the history says it deleted 2 of 3");
    expect(kept.out.lines.at(-1)).toBe("Left of them in the history, read again: chat 1, word 0, excel 0, ppt 0");
  });

  it("rejects an option that it doesn't know before it reads anything", async () => {
    const io = world();
    await expect(run(["--all"], io)).rejects.toThrow("Usage:");
    expect(io.reads).toBe(0);
  });
});
