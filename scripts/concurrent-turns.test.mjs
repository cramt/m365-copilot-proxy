// The offline parts of concurrent-turns.mjs: the clients that its arguments name, what it reads of a
// proxy's debug log, how many of a round's turns ran at the same moment, the lines it prints of both,
// and what it takes from a request's answer. It sends no request: `ask` gets a `fetch` of the test.
// The log lines below are invented, in the form that the proxy writes with M365_DEBUG=1 unless a test
// says that the proxy doesn't write such a line.
import { describe, expect, it } from "vitest";
import { ask, byModel, expandModels, formatLogReading, turnEvents, turnsRunning } from "./concurrent-turns.mjs";

const at = (seconds) => Date.parse("2026-01-05T10:00:00.000Z") + Math.round(seconds * 1000);
const line = (seconds, source, text, level = "INFO") => `[${new Date(at(seconds)).toISOString()}] [${level}] [${source}] ${text}`;
const chatBegins = (seconds, transport = "chathub") => [
  line(seconds, "session", 'Chat turn 0: model=gpt-5.5, isFirst=true, text="<user>\\nRouting: tone=x, transport=streamhub\\n</user>"'),
  line(seconds, "session", `Routing: tone=Gpt_5_5_Chat, scenario=OfficeWebIncludedCopilot, licenseType=Starter, transport=${transport}`),
];
const chatEnds = (seconds, status = "Success", turn = 0) => line(seconds, "session", `Turn ${turn} ended: ${status}, 4 chars`);
const socketCloses = (seconds) => line(seconds, "session", "WS closed, answer length: 4");
const officeBegins = (seconds, app, turn = 0) => line(seconds, "office-agent", `${app} turn ${turn}: selectedModel=Auto, cid=new, text="<user>\\nhello\\n</user>" (21 chars)`);
const officeEnds = (seconds, app, status = "Success", turn = 0) => line(seconds, "office-agent", `${app} turn ${turn} ended: ${status}, 4 chars`);
const begin = (seconds, kind) => ({ t: at(seconds), kind, delta: 1 });
const end = (seconds, kind) => ({ t: at(seconds), kind, delta: -1 });

describe("expandModels", () => {
  it("gives one client for each model, and n clients for `<model>*<n>`", () => {
    expect(expandModels(["gpt-5.5*32"])).toEqual(Array(32).fill("gpt-5.5"));
    expect(expandModels(["gpt-5.5*3", "auto(word)", "gpt-6.2-sol(ppt)*2", "auto(word)"])).toEqual(
      ["gpt-5.5", "gpt-5.5", "gpt-5.5", "auto(word)", "gpt-6.2-sol(ppt)", "gpt-6.2-sol(ppt)", "auto(word)"]);
  });

  it("names no client for `<model>*0`, and leaves a name without a count as it is", () => {
    expect(expandModels(["gpt-5.5*0", "a*b"])).toEqual(["a*b"]);
  });
});

describe("turnEvents", () => {
  const log = [
    ...chatBegins(0.1),
    ...chatBegins(0.2, "streamhub"),
    line(0.3, "session", "Routing: tone=Gpt_5_5_Reasoning, thinkingLevel=high, scenario=OfficeWebIncludedCopilot, licenseType=Starter, transport=chathub"),
    line(0.4, "augloop", "AugLoop session ready (Word, 55 flights): key 0a1b, token for 22 min"),
    officeBegins(0.5, "Word"),
    line(0.6, "augloop", "AugLoop session ready (PowerPoint, 40 flights): key 2c3d, token for 22 min"),
    // A logged prompt of several lines: the lines after its first one have no time.
    line(0.7, "handler", "Formatted prompt: <user>", "DEBUG"),
    "Routing: tone=x, transport=chathub",
    "Word turn 7: selectedModel=Auto",
    "</user>",
    line(1.0, "office-agent", "Word turn 0: sent again on a new session"),
    line(1.5, "session", "WS error: connect ECONNREFUSED 192.0.2.1:443", "ERROR"),
    socketCloses(1.5),
    line(2.0, "session", "Turn result: Throttled (PerUserThrottled)"),
    socketCloses(2.1),
    socketCloses(3.0),
    officeBegins(3.5, "PowerPoint"),
    officeBegins(3.6, "Excel"),
    officeBegins(3.7, "Excel", 1),
    officeEnds(6.0, "Word"),
    line(7.0, "office-agent", "Excel turn 0 ended: error: the connection closed, before the turn's end, 0 chars"),
    line(8.0, "office-agent", "Excel turn 1 ended: no result, 0 chars, reasoning 12 chars"),
    line(9.0, "office-agent", "PowerPoint turn 0 ended: Disengaged (error_rai_policy_violation), 0 chars"),
    officeBegins(20, "Excel"),
  ].join("\n");

  it("ends a `chat` turn at its `Turn <n> ended` line, and reads from those lines each status that is another one than Success", () => {
    const reading = turnEvents([
      ...chatBegins(0.1), ...chatBegins(0.2), ...chatBegins(0.3), ...chatBegins(0.4),
      chatEnds(1.0),
      socketCloses(1.4), // the close of that turn's socket
      line(2.0, "session", "Turn result: Disengaged (SomeCode)"),
      chatEnds(2.0, "Disengaged (SomeCode)", 1),
      line(2.5, "session", "WS error: socket hang up", "ERROR"),
      chatEnds(2.5, "error: WebSocket error: socket hang up, and more", 2),
      socketCloses(2.5),
      chatEnds(2.6, "no result", 3),
      socketCloses(32.0), // a close 30 s after its turn's end
      // A line that a line break ends before the reply's length. The proxy writes the status of a `chat`
      // turn without line breaks, so it writes no such line. The script still reads the status of one.
      ...chatBegins(3.0),
      line(3.5, "session", "Turn 4 ended: error: Server close: first line"),
      "second line, 0 chars",
    ].join("\n"));
    expect(reading.chatEnds).toBe("turn");
    expect(reading.events).toEqual([
      begin(0.1, "chathub"), begin(0.2, "chathub"), begin(0.3, "chathub"), begin(0.4, "chathub"),
      end(1.0, "chat"), end(2.0, "chat"), end(2.5, "chat"), end(2.6, "chat"),
      begin(3.0, "chathub"), end(3.5, "chat"),
    ]);
    expect(reading.notSuccess).toEqual([
      { t: at(2.0), text: "chat: Disengaged (SomeCode)" },
      { t: at(2.5), text: "chat: error: WebSocket error: socket hang up, and more" },
      { t: at(2.6), text: "chat: no result" },
      { t: at(3.5), text: "chat: error: Server close: first line" },
    ]);
    // A turn's number can have more than one digit.
    expect(turnEvents([officeBegins(0.1, "Word", 10), officeEnds(0.9, "Word", "Success", 10), ...chatBegins(1.0), chatEnds(1.5, "Success", 12)].join("\n")).events)
      .toEqual([begin(0.1, "Word"), end(0.9, "Word"), begin(1.0, "chathub"), end(1.5, "chat")]);
    // A `Routing:` line is a turn's beginning only as a line of the session, and an agent's line is a turn's
    // beginning or end only for one of the three apps.
    expect(turnEvents(line(1, "handler", "Routing: tone=x, transport=chathub")).events).toEqual([]);
    expect(turnEvents(officeBegins(1, "Outlook")).events).toEqual([]);
    expect(turnEvents(officeEnds(1, "Outlook", "Disengaged")).events).toEqual([]);
    expect(turnEvents(officeEnds(1, "Outlook", "Disengaged")).notSuccess).toEqual([]);
  });

  it("reads a `chat` turn's end from its socket's close in a log without a `Turn <n> ended` line, with each turn's beginning, the sessions that became ready, and the statuses that its `Turn result:` and `WS error:` lines and the agents' lines name", () => {
    const reading = turnEvents(log, at(0), at(10));
    expect(reading.chatEnds).toBe("close");
    // Neither of the two lines: a log without a `chat` turn that ended, which says nothing of its proxy.
    expect(turnEvents([...chatBegins(0.1), officeBegins(0.5, "Word"), officeEnds(6.0, "Word")].join("\n")).chatEnds).toBeUndefined();
    // A `Turn result:` line is no close of a socket.
    expect(turnEvents([...chatBegins(0.1), line(2.0, "session", "Turn result: Throttled (PerUserThrottled)")].join("\n")).chatEnds).toBeUndefined();
    expect(reading.events).toEqual([
      begin(0.1, "chathub"), begin(0.2, "streamhub"), begin(0.3, "chathub"), begin(0.5, "Word"),
      end(1.5, "chat"), end(2.1, "chat"), end(3.0, "chat"),
      begin(3.5, "PowerPoint"), begin(3.6, "Excel"), begin(3.7, "Excel"),
      end(6.0, "Word"), end(7.0, "Excel"), end(8.0, "Excel"), end(9.0, "PowerPoint"),
    ]);
    expect(reading.ready).toEqual([{ t: at(0.4), app: "Word" }, { t: at(0.6), app: "PowerPoint" }]);
    expect(reading.notSuccess).toEqual([
      { t: at(1.5), text: "chat: socket error: connect ECONNREFUSED 192.0.2.1:443" },
      { t: at(2.0), text: "chat: Throttled (PerUserThrottled)" },
      { t: at(7.0), text: "Excel: error: the connection closed, before the turn's end" },
      { t: at(8.0), text: "Excel: no result" },
      { t: at(9.0), text: "PowerPoint: Disengaged (error_rai_policy_violation)" },
    ]);
  });

  it("reads the end of a turn whose error message has a line break, and a log whose lines end with CR LF", () => {
    // An error's message can end with a line break: the reply's length is then on a line of its own.
    const agents = turnEvents([
      officeBegins(0.1, "Word"), officeBegins(0.2, "Excel"),
      line(5.0, "office-agent", "Word turn 0 ended: error: AugLoop WebSocket error: tlsv1 alert, SSL alert number 70"),
      ", 0 chars",
      officeEnds(9.0, "Excel"),
    ].join("\r\n"));
    expect(agents.events).toEqual([begin(0.1, "Word"), begin(0.2, "Excel"), end(5.0, "Word"), end(9.0, "Excel")]);
    expect(agents.notSuccess).toEqual([{ t: at(5.0), text: "Word: error: AugLoop WebSocket error: tlsv1 alert, SSL alert number 70" }]);
    // Both turns ran from 0.2 s to the end of Word's turn.
    expect(turnsRunning(agents.events).allFor).toBe(4800);
    const chat = turnEvents([...chatBegins(10.0), chatEnds(12.0, "error: WebSocket error: reset")].join("\r\n"));
    expect(chat.events).toEqual([begin(10.0, "chathub"), end(12.0, "chat")]);
    expect(chat.notSuccess).toEqual([{ t: at(12.0), text: "chat: error: WebSocket error: reset" }]);
  });

  it("leaves out the lines before and after the times it is given, and takes every line without them", () => {
    expect(turnEvents(log, at(3.2), at(6.5)).events).toEqual([begin(3.5, "PowerPoint"), begin(3.6, "Excel"), begin(3.7, "Excel"), end(6.0, "Word")]);
    expect(turnEvents(log).events).toHaveLength(15);
  });
});

describe("turnsRunning", () => {
  it("counts the turns that ran at one moment, and how long all of them did", () => {
    const events = [begin(0.1, "chathub"), begin(0.2, "chathub"), begin(0.5, "Word"), begin(0.9, "Excel"), end(3.0, "chat"), end(3.4, "chat"), end(6.0, "Word"), end(8.0, "Excel")];
    expect(turnsRunning(events)).toEqual({
      began: { chathub: 2, Word: 1, Excel: 1 }, total: 4, carried: 0, most: { all: 4, at: { chat: 2, office: 2 }, chat: 2, office: 2 },
      beganWithin: 800, allFor: 2100, allRunning: false, stillRunning: 0,
    });
  });

  it("has the two groups as they were at the moment of the most turns, and the most of each by itself", () => {
    // Three turns of the `chat` backend end before three of the Office apps' agents begin.
    const events = [begin(0.1, "chathub"), begin(0.2, "chathub"), begin(0.3, "chathub"), end(2.0, "chat"), end(2.1, "chat"), end(2.2, "chat"),
      begin(4.0, "Word"), begin(4.1, "Excel"), begin(4.2, "PowerPoint"), end(9.0, "Word")];
    const run = turnsRunning(events);
    expect(run.most).toEqual({ all: 3, at: { chat: 3, office: 0 }, chat: 3, office: 3 });
    expect(run).toMatchObject({ total: 6, allFor: 0, allRunning: false, stillRunning: 2 });
  });

  it("counts a turn that began before the round and still runs among the turns at a moment, and not among those that began", () => {
    // One `chat` turn of the round before ends 0.4 s into this round, after two of this round's turns began.
    const events = [begin(0.1, "chathub"), begin(5.1, "chathub"), begin(5.2, "Word"), end(5.4, "chat"), begin(5.5, "chathub"), end(8.0, "chat"), end(8.5, "chat"), end(9.0, "Word")];
    expect(turnsRunning(events, at(5))).toEqual({
      began: { chathub: 2, Word: 1 }, total: 3, carried: 1, most: { all: 3, at: { chat: 2, office: 1 }, chat: 2, office: 1 },
      beganWithin: 400, allFor: 0, allRunning: false, stillRunning: 0,
    });
    // Without the events that came before the round, that end would lower the count of this round's turns.
    expect(turnsRunning(events.slice(1), at(5)).most.all).toBe(2);
  });

  it("says that all were running when none had ended, and gives no duration then", () => {
    const run = turnsRunning([begin(0.1, "chathub"), begin(0.5, "Word")]);
    expect(run).toMatchObject({ total: 2, allFor: 0, allRunning: true, stillRunning: 2 });
  });

  it("has all turns run together until the first end after the last one began, and counts the events of one millisecond in the log's order", () => {
    expect(turnsRunning([begin(0.1, "chathub"), begin(0.5, "Word"), begin(0.5, "Excel"), end(2.0, "chat"), end(4.0, "Word")])).toMatchObject({ most: { all: 3 }, allFor: 1500 });
    // The log has the end before the beginning of the same millisecond: the two never ran together.
    expect(turnsRunning([begin(0.1, "chathub"), end(0.5, "chat"), begin(0.5, "Word"), end(4.0, "Word")])).toMatchObject({ most: { all: 1 }, allFor: 0, allRunning: false, stillRunning: 0 });
    expect(turnsRunning([begin(0.1, "chathub"), end(2.0, "chat"), begin(2.0, "chathub"), end(4.0, "chat")]).most.all).toBe(1);
    // The log has the beginning first: the proxy began the second turn before it ended the first.
    expect(turnsRunning([begin(0.1, "chathub"), begin(0.5, "Word"), end(0.5, "chat"), end(4.0, "Word")])).toMatchObject({ most: { all: 2 }, allFor: 0, allRunning: false, stillRunning: 0 });
  });

  it("leaves the count as it was after a turn that began and ended in one millisecond", () => {
    const run = turnsRunning([begin(0.1, "chathub"), begin(1.0, "Word"), end(1.0, "Word"), begin(2.0, "chathub"), end(2.0, "chat"), end(3.0, "chat")]);
    expect(run).toMatchObject({ total: 3, most: { all: 2, chat: 2, office: 1 }, stillRunning: 0 });
    // Also where the events are not in the order of their times, as those of two proxies in one file can be.
    expect(turnsRunning([begin(1.0, "Word"), end(1.0, "Word"), begin(0.1, "chathub"), end(3.0, "chat")])).toMatchObject({ most: { all: 2 }, stillRunning: 0 });
  });

  it("lowers no count for an end without a beginning while no turn of its group runs", () => {
    const run = turnsRunning([end(0.2, "chat"), end(0.3, "Word"), begin(0.5, "chathub"), begin(0.6, "chathub"), begin(0.7, "Word"), end(3.0, "chat")]);
    expect(run.most).toEqual({ all: 3, at: { chat: 2, office: 1 }, chat: 2, office: 1 });
    expect(run.allFor).toBe(2300);
  });

  it("has nothing for no events, and the turns that run for a round without an event", () => {
    expect(turnsRunning([])).toEqual({ began: {}, total: 0, carried: 0, most: { all: 0, at: { chat: 0, office: 0 }, chat: 0, office: 0 }, beganWithin: 0, allFor: 0, allRunning: false, stillRunning: 0 });
    expect(turnsRunning([begin(0.1, "Word")], at(5))).toMatchObject({ total: 0, carried: 1, most: { all: 1, at: { chat: 0, office: 1 } }, stillRunning: 1 });
  });

  it("has the turns that ran as the round began in the most at one moment, also when they end before a turn begins", () => {
    // Three turns that began before the round end, and then two begin.
    const events = [begin(0.1, "chathub"), begin(0.2, "chathub"), begin(0.3, "Word"), end(5.1, "chat"), end(5.2, "chat"), end(5.3, "Word"), begin(6.0, "chathub"), begin(6.1, "Excel"), end(9.0, "chat")];
    expect(turnsRunning(events, at(5))).toMatchObject({ total: 2, carried: 3, most: { all: 3, at: { chat: 2, office: 1 }, chat: 2, office: 1 }, allFor: 0, stillRunning: 1 });
  });

  it("reads an end without a beginning as the end of a turn of its group that runs", () => {
    // The script can't know that the end at 3 s is of a turn that began before the log's first line.
    const run = turnsRunning([begin(1, "chathub"), begin(2, "chathub"), end(3, "chat"), end(5, "chat"), end(6, "chat")]);
    expect(run).toMatchObject({ most: { all: 2 }, allFor: 1000, stillRunning: 0 });
  });

  it("has all turns run together past an end without a beginning that lowers no count", () => {
    // No turn of an Office app's agent runs at 3 s, so that end is of none of the two turns.
    const run = turnsRunning([begin(1, "chathub"), begin(2, "chathub"), end(3, "Word"), end(6, "chat"), end(7, "chat")]);
    expect(run).toMatchObject({ most: { all: 2 }, allFor: 4000, stillRunning: 0 });
  });

  it("counts an event at the round's first millisecond as one of the round", () => {
    expect(turnsRunning([begin(5, "chathub"), end(6, "chat")], at(5))).toMatchObject({ total: 1, carried: 0, most: { all: 1 } });
  });
});

describe("formatLogReading", () => {
  it("says what began, how many turns ran at one moment and which turns ended with another status than Success", () => {
    const reading = turnEvents([
      ...chatBegins(0.1), ...chatBegins(0.2), line(0.3, "augloop", "AugLoop session ready (Word, 55 flights): key 0a1b, token for 22 min"),
      line(0.35, "augloop", "AugLoop session ready (Word, 55 flights): key 4e5f, token for 22 min"),
      officeBegins(0.5, "Word"), chatEnds(3.0), socketCloses(3.05), line(3.4, "session", "Turn result: Throttled (PerUserThrottled)"),
      chatEnds(3.4, "Throttled (PerUserThrottled)"), socketCloses(3.45),
    ].join("\n"));
    expect(formatLogReading(reading)).toEqual([
      "  the proxy's log: 3 turns began within 0.4 s (2 over Chathub, 1 on Word's agent)",
      "  running at one moment: at most 3 turns, 2 of the `chat` backend and 1 of the Office apps' agents; all 3 for 2.5 s",
      "  AugLoop sessions that became ready: 2 of Word",
      "  1 turn had no end in the log when it was read",
      "  ended with another status than Success: chat: Throttled (PerUserThrottled)",
    ]);
  });

  it("says that a `chat` turn counts until its socket closed where the log has no `Turn <n> ended` line", () => {
    const closes = turnEvents([...chatBegins(0.1), officeBegins(0.5, "Word"), socketCloses(3.4), officeEnds(6.0, "Word")].join("\n"));
    expect(formatLogReading(closes)).toEqual([
      "  the log has no `Turn <n> ended` line: a `chat` turn counts until its socket closed, which is later than its end",
      "  the proxy's log: 2 turns began within 0.4 s (1 over Chathub, 1 on Word's agent)",
      "  running at one moment: at most 2 turns, 1 of the `chat` backend and 1 of the Office apps' agents; all 2 for 2.9 s",
    ]);
    // Nothing of that in a round in which no turn of the `chat` backend began: the close of a socket of an
    // earlier run, which the log has after the script began, says nothing of the proxy.
    expect(formatLogReading(turnEvents([socketCloses(0.1), officeBegins(0.5, "Word"), officeEnds(6.0, "Word")].join("\n")))).toEqual([
      "  the proxy's log: 1 turn began within 0.0 s (1 on Word's agent)",
      "  running at one moment: at most 1 turn, 0 of the `chat` backend and 1 of the Office apps' agents",
    ]);
  });

  it("names the most of a group where that was at another moment than the most turns in all, and only of that group", () => {
    const events = [begin(0.1, "chathub"), begin(0.2, "chathub"), end(2.0, "chat"), end(2.1, "chat"), begin(4.0, "Word"), begin(4.1, "Excel"), end(9.0, "Word"), end(9.5, "Excel")];
    expect(formatLogReading({ events, notSuccess: [], ready: [] })).toEqual([
      "  the proxy's log: 4 turns began within 4.0 s (2 over Chathub, 1 on Word's agent, 1 on Excel's agent)",
      "  running at one moment: at most 2 turns, 2 of the `chat` backend and 0 of the Office apps' agents; at another moment 2 of the Office apps' agents",
    ]);
    // Three turns of each group, and the three of the `chat` backend never with more than one of the agents.
    const both = [begin(0.1, "chathub"), begin(0.2, "Word"), begin(0.3, "chathub"), begin(0.4, "chathub"), end(2.0, "chat"), end(2.1, "chat"), end(2.2, "chat"),
      begin(3.0, "Excel"), begin(3.1, "PowerPoint"), begin(3.2, "chathub"), begin(3.3, "chathub"), end(9.0, "chat")];
    expect(formatLogReading({ events: both, notSuccess: [], ready: [] })[1]).toBe(
      "  running at one moment: at most 5 turns, 2 of the `chat` backend and 3 of the Office apps' agents; at another moment 3 of the `chat` backend");
  });

  it("reads a round from its beginning on: a turn that began earlier counts only as one that was running then, and an earlier session or status is left out", () => {
    const reading = {
      events: [begin(0.1, "chathub"), begin(5.1, "chathub"), begin(5.2, "Word"), end(5.4, "chat"), end(8.0, "chat")],
      notSuccess: [{ t: at(0.5), text: "chat: Throttled (PerUserThrottled)" }],
      ready: [{ t: at(0.2), app: "Excel" }, { t: at(5.15), app: "Word" }],
    };
    expect(formatLogReading(reading, at(5))).toEqual([
      "  the proxy's log: 2 turns began within 0.1 s (1 over Chathub, 1 on Word's agent)",
      "  running at one moment: at most 3 turns, 2 of the `chat` backend and 1 of the Office apps' agents",
      "  1 turn that began before the round was running when it began",
      "  AugLoop sessions that became ready: 1 of Word",
      "  1 turn had no end in the log when it was read",
    ]);
    // Two turns that began earlier.
    expect(formatLogReading({ events: [begin(0.1, "chathub"), begin(0.2, "Word"), begin(5.1, "Excel"), end(8.0, "Excel")], notSuccess: [], ready: [] }, at(5))).toEqual([
      "  the proxy's log: 1 turn began within 0.0 s (1 on Excel's agent)",
      "  running at one moment: at most 3 turns, 1 of the `chat` backend and 2 of the Office apps' agents",
      "  2 turns that began before the round were running when it began",
      "  2 turns had no end in the log when it was read",
    ]);
  });

  it("writes one turn without a plural, and no time for which all ran when none had an end in the log", () => {
    expect(formatLogReading({ events: [begin(0.1, "Word"), end(3.0, "Word")], notSuccess: [], ready: [] })).toEqual([
      "  the proxy's log: 1 turn began within 0.0 s (1 on Word's agent)",
      "  running at one moment: at most 1 turn, 0 of the `chat` backend and 1 of the Office apps' agents",
    ]);
    expect(formatLogReading({ events: [begin(0.1, "Word"), begin(0.3, "streamhub")], notSuccess: [], ready: [] })).toEqual([
      "  the proxy's log: 2 turns began within 0.2 s (1 on Word's agent, 1 over StreamHub)",
      "  running at one moment: at most 2 turns, 1 of the `chat` backend and 1 of the Office apps' agents",
      "  2 turns had no end in the log when it was read",
    ]);
  });

  it("has the sessions and the failures of a round in which no turn began", () => {
    const reading = { events: [], notSuccess: [{ t: at(1), text: "chat: socket error: connect ETIMEDOUT" }], ready: [{ t: at(0.5), app: "PowerPoint" }] };
    expect(formatLogReading(reading)).toEqual([
      "  the proxy's log has no turn of the `chat` backend or of an Office app's agent that began in this round's time",
      "  AugLoop sessions that became ready: 1 of PowerPoint",
      "  ended with another status than Success: chat: socket error: connect ETIMEDOUT",
    ]);
  });
});

describe("byModel", () => {
  it("has for each model the right replies, the times and the failures by their code", () => {
    const request = (model, ms, ok = true, code = "", text = "") => ({ model, ok, code, text, status: 200, start: 1000, end: 1000 + ms });
    expect(byModel([
      request("gpt-5.5", 3000), request("gpt-5.5", 5000), request("gpt-5.5", 4000, false, "m365_throttled"), request("gpt-5.5", 9000, false, "m365_throttled"),
      request("auto(word)", 7000), request("auto(word)", 2000, false, "", "1007"), request("auto(word)", 3000, false),
      request("auto(excel)", 12000), request("auto(excel)", 9000),
    ])).toEqual([
      "  gpt-5.5: 2 of 4 right, 3.0 to 9.0 s (median 4.5 s), not right: 2 m365_throttled",
      "  auto(word): 1 of 3 right, 2.0 to 7.0 s (median 3.0 s), not right: 1 another reply, 1 no text",
      // Sorted as numbers: as texts, 12000 comes before 9000.
      "  auto(excel): 2 of 2 right, 9.0 to 12.0 s (median 10.5 s)",
    ]);
  });
});

describe("ask", () => {
  const client = () => ({ model: "gpt-5.5", start: 1040, messages: [] });
  const options = (fetch) => ({ url: "http://127.0.0.1:1/v1/chat/completions", timeoutMs: 5000, fetch });
  const encoder = new TextEncoder();
  /** A streamed answer of status 200 whose body comes in these pieces. */
  const streamed = (...pieces) => async () => ({
    ok: true, status: 200,
    body: (async function* () { for (const piece of pieces) { if (piece instanceof Error) throw piece; yield encoder.encode(piece); } })(),
  });
  const delta = (content) => `data: ${JSON.stringify({ choices: [{ delta: { content } }] })}\n\n`;
  const refused = (status, body) => async () => ({ ok: false, status, text: async () => body });

  it("reads a streamed reply whose lines come in pieces, and asks for the next step after it", async () => {
    const c = client();
    const sent = [];
    const whole = delta("10") + delta("40") + "data: [DONE]\n\n";
    const first = await ask(c, options(async (url, init) => { sent.push(JSON.parse(init.body)); return streamed(whole.slice(0, 25), whole.slice(25))(); }));
    expect(first).toMatchObject({ ok: true, status: 200, code: "", text: "1040", expected: "1040", error: "" });
    expect(sent[0]).toMatchObject({ model: "gpt-5.5", stream: true, messages: [{ role: "user", content: expect.stringContaining("It starts at 1040.") }] });
    const second = await ask(c, options(streamed(delta("1,047."))));
    expect(second).toMatchObject({ ok: true, expected: "1047", text: "1,047." });
    expect(c.messages.map((m) => m.role)).toEqual(["user", "assistant", "user", "assistant"]);
    expect(c.messages[2].content).toContain("Add 7");
    // The time of the first text is that of the first piece with text: later than a first piece that has only
    // the role, with which the proxy's stream begins, and earlier than the reply's end.
    const slow = async () => ({
      ok: true, status: 200,
      body: (async function* () {
        yield encoder.encode('data: {"choices":[{"delta":{"role":"assistant"}}]}\n\n');
        await new Promise((resolve) => setTimeout(resolve, 30));
        yield encoder.encode(delta("10"));
        await new Promise((resolve) => setTimeout(resolve, 30));
        yield encoder.encode(delta("40"));
      })(),
    });
    const timed = await ask(client(), options(slow));
    expect(timed.first - timed.start).toBeGreaterThanOrEqual(25);
    expect(timed.end - timed.first).toBeGreaterThanOrEqual(25);
    // A record has the first 80 characters of a reply.
    expect((await ask(client(), options(streamed(delta("x".repeat(80) + "y"))))).text).toBe("x".repeat(80));
  });

  it("takes the proxy's error code, and leaves the conversation as it was", async () => {
    const c = client();
    const r = await ask(c, options(refused(429, JSON.stringify({ error: { code: "m365_throttled", message: "M365 Copilot throttled the turn", param: "PerUserThrottled" } }))));
    expect(r).toMatchObject({ ok: false, status: 429, code: "m365_throttled", error: "M365 Copilot throttled the turn", text: "" });
    expect(c.messages).toEqual([]);
    // The same step again: the total starts anew.
    expect((await ask(c, options(streamed(delta("1040"))))).ok).toBe(true);
  });

  it("takes the type of an error of the proxy that has no code, and the code of one that has both", async () => {
    const typed = await ask(client(), options(refused(502, JSON.stringify({ error: { message: "boom", type: "upstream_error" } }))));
    expect(typed).toMatchObject({ ok: false, status: 502, code: "upstream_error", error: "boom" });
    const both = await ask(client(), options(refused(429, JSON.stringify({ error: { message: "slow down", type: "rate_limit_error", code: "m365_throttled" } }))));
    expect(both).toMatchObject({ ok: false, status: 429, code: "m365_throttled", error: "slow down" });
  });

  it("ends a request that takes longer than its time limit, and names that `script_timeout`", async () => {
    // A server that never answers: the request ends only when the script's signal ends it.
    const waits = (url, init) => new Promise((resolve, reject) => init.signal.addEventListener("abort", () => reject(init.signal.reason)));
    const c = client();
    const r = await ask(c, { ...options(waits), timeoutMs: 30 });
    expect(r).toMatchObject({ ok: false, status: 0, code: "script_timeout", text: "" });
    expect(r.end - r.start).toBeGreaterThanOrEqual(25);
    expect(c.messages).toEqual([]);
  });

  it("names the status for an answer that has no error of the proxy's form", async () => {
    const page = JSON.stringify({ error: true, statusCode: 500, message: "Server Error" });
    expect(await ask(client(), options(refused(500, page)))).toMatchObject({ ok: false, code: "http_500", error: page });
    expect(await ask(client(), options(refused(502, "<html>Bad Gateway</html>")))).toMatchObject({ ok: false, code: "http_502", error: "<html>Bad Gateway</html>" });
    // A record has the first 300 characters of an error's message.
    expect((await ask(client(), options(refused(502, "x".repeat(300) + "y")))).error).toBe("x".repeat(300));
  });

  it("doesn't count a reply as right when its stream has an error, whatever text came before", async () => {
    const r = await ask(client(), options(streamed(delta("1040"), `data: ${JSON.stringify({ error: { code: "m365_throttled", message: "throttled" } })}\n\n`)));
    expect(r).toMatchObject({ ok: false, status: 200, code: "m365_throttled", text: "1040" });
    // Also for an error that has no code, no type and no message.
    expect((await ask(client(), options(streamed(delta("1040"), 'data: {"error":{}}\n\n')))).ok).toBe(false);
  });

  it("names a request that the script ended, a reply that ended early and a request without an answer differently", async () => {
    const timeout = Object.assign(new Error("The operation was aborted due to timeout"), { name: "TimeoutError" });
    expect(await ask(client(), options(async () => { throw timeout; }))).toMatchObject({ ok: false, status: 0, code: "script_timeout" });
    expect(await ask(client(), options(streamed(delta("10"), new Error("terminated"))))).toMatchObject({ ok: false, status: 200, code: "stream_cut", error: "terminated", text: "10" });
    expect(await ask(client(), options(async () => { throw new TypeError("fetch failed"); }))).toMatchObject({ ok: false, status: 0, code: "no_response", error: "fetch failed" });
  });
});
