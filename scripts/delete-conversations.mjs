// Deletes the conversations of the signed-in account from its Copilot history: those of M365 Copilot
// Chat, which the `chat` backend opens over Chathub or StreamHub, and those of the Copilot agents of
// Word, Excel and PowerPoint.
//
// M365 stores every conversation of M365 Copilot Chat as one of the user's chats. A temporary chat,
// which is what the proxy opens on the `chat` backend unless M365_SAVE_HISTORY=1 is set, is stored
// too: the web client's sidebar doesn't show it, and the history's list has it (hypotheses §83
// F258). The proxy deletes the chats that it opens with the three apps' agents, and none of the
// chats of its conversations on the `chat` backend. This script lists what the history has and
// deletes it:
//
// - `chat`: every chat that names a `tone`, in the list of every client's chats or in a list of saved
//   chats. That is every conversation of M365 Copilot Chat: the conversations of the proxy and of the
//   probes, temporary and saved, and the ones that the user had in the Copilot app or on the web. A
//   chat that names no tone and is in no app's list is not taken for one, and is not deleted.
// - `word`, `excel`, `ppt`: the chats of the app's Copilot agent: the proxy's chats that are left, and
//   the ones that the user had in the app's pane. For Word and Excel those are the chats that the
//   app's history pane lists. PowerPoint's pane lists only the chats of the open presentation
//   (hypotheses §85 F261): `ppt` takes the chats of every presentation, and the proxy's chats, which
//   that pane lists for no presentation.
//
// It leaves the chats of every other client (Outlook), and the tasks of the Cowork and Code tabs,
// which the agent runtime keeps. Of those tasks the proxy deletes the ones that it opened itself.
//
// It prints whose history it is and when it was read, then a table: for each surface the number of
// conversations, and the oldest and the newest `createTimeUtc` among them. Below a table that counts
// any, it says that it doesn't distinguish the user's own conversations from those of a proxy or a
// probe. Then a line for the chats that it leaves, by what they name as their client:
//
//      Copilot history of user@contoso.com, read 2026-12-27T10:40:00.000Z
//      Surface  Conversations  Oldest dated              Newest dated
//      chat               120  2026-12-18T08:15:10.250Z  2026-12-27T09:30:15.000Z
//      word                 3  2026-12-20T14:02:11.000Z  2026-12-26T16:45:30.000Z
//      excel                5  2026-12-21T09:20:40.000Z  2026-12-26T17:01:05.000Z
//      ppt                  4  2026-12-22T11:15:20.000Z  2026-12-25T18:40:05.000Z
//      Total              132
//      The script doesn't distinguish the conversations that you had yourself (in
//      the Copilot app, on the web or in an Office app's pane) from the ones that a
//      proxy or a probe opened: the table counts both.
//      Not deleted: 5 chats of other clients (OutlookAuditLog 5)
//
// With --dry-run it stops there. Otherwise it asks once, and deletes after the answer `yes`; with
// --yes it doesn't ask. Without --yes and without a terminal to ask on it deletes nothing and exits
// 2. It names 10 conversations a request and has 8 requests running at once: the history deletes the
// conversations of one request one after another, about 0.4 s each, and several requests at the same
// time, which deletes about 17 conversations a second (hypotheses §83 F258). It prints on stderr how
// many conversations it has asked for and how many were deleted, reads the history again, and prints
// what is left of what it was to delete.
//
// Usage (inside `nix develop`, from the repository root):
//   node scripts/delete-conversations.mjs [--only <surfaces>] [--since <time>] [--dry-run] [--yes]
//
//   --only <surfaces>  the surfaces to delete from, with commas between them: chat, word, excel, ppt
//                      (default: all four)
//   --since <time>     only the conversations that the history dates at this time or later, whoever
//                      opened them, the user included: a date (2026-12-27, from 00:00 UTC) or a time
//                      with its zone (2026-12-27T10:00:00Z). On a premium account a conversation
//                      opened since about 2026-12-18 had the time of its latest answered turn as its
//                      date (`createTimeUtc`), so one that was opened before the time and answered
//                      after it is taken too. One opened until 2026-12-16 had the time of its first
//                      request (hypotheses §83 F258)
//   --dry-run          list and count, and delete nothing
//   --yes              delete without the question
//
// Exit status: 0 when nothing of what it was to delete is left and no deletion request failed twice
// (or, with --dry-run, when the history was read); 1 when some of it is left, a deletion request
// failed twice, the history couldn't be read, the question got no answer (Ctrl+D, or Ctrl+C with the
// output on the terminal: nothing is deleted then), or an option was refused, which is before anything
// is read; 2 when it deleted nothing because it had no terminal to ask on, or the answer wasn't `yes`.
//
// What it costs: no turn. A deletion can't be undone. A proxy that is running goes on (hypotheses
// §83 F258): the server no longer has a conversation of the `chat` backend whose chat is deleted, so
// at that conversation's next turn the proxy sends its whole history again, in a new conversation.
// That is one turn more for a history that fits into one turn (400,000 bytes, M365_TURN_CHUNK_BYTES),
// and one for each part of a longer one, which may take 12 turns at most (M365_MAX_TURN_PARTS). The
// proxy handles the loss as that of an opening too long for M365 to keep: when the conversation had
// opened with a turn of 200,000 characters or more, it sends that model's histories in smaller parts
// for 24 hours. The server keeps a conversation with an Office app's agent whose chat is deleted, and
// its later turns are answered as before (§78 F232, §83 F258, §85).

import { realpathSync } from "node:fs";
import { createInterface } from "node:readline/promises";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import {
  BACKENDS, decodeJwt, deleteChatConversations, deleteOfficeAgentChats, getToken, officeAgentFor, officeAgentHistoryList, readCopilotHistory,
} from "../packages/core/dist/index.mjs";

const USAGE = "Usage: node scripts/delete-conversations.mjs [--only chat,word,excel,ppt] [--since <time>] [--dry-run] [--yes]";

/**
 * How many conversations one request names, and how many requests go at once. One request at a time
 * that named many deleted 2.5 to 3.0 conversations a second, and one that named a single conversation
 * took 1.1 s; 8 requests at the same time deleted 17 a second, and 16 deleted 28 (2026-12-27,
 * hypotheses §83 F258).
 */
export const BATCH = 10;
export const AT_ONCE = 8;
/** How long one request may take: 25 times what a request of BATCH conversations took. */
const REQUEST_MS = 100_000;

/** The Office apps that the proxy has as backends. */
const APPS = BACKENDS.map(officeAgentFor).filter(Boolean);
/** The surfaces that --only can name: M365 Copilot Chat, then each app. */
export const SURFACES = ["chat", ...APPS.map((app) => app.backend)];

/** The options, checked: the surfaces to delete from, the time from which on (ms, or null), and the two switches. */
export function parseOptions(argv, surfaces = SURFACES) {
  let values;
  try {
    values = parseArgs({
      args: argv,
      options: { only: { type: "string" }, since: { type: "string" }, "dry-run": { type: "boolean", default: false }, yes: { type: "boolean", default: false } },
    }).values;
  } catch (error) {
    throw new Error(`${error.message}\n${USAGE}`);
  }
  const only = values.only === undefined ? [...surfaces] : values.only.split(",").map((name) => name.trim().toLowerCase()).filter(Boolean);
  const unknown = only.filter((name) => !surfaces.includes(name));
  if (unknown.length || only.length === 0) throw new Error(`--only takes ${surfaces.join(", ")}, not ${JSON.stringify(values.only)}\n${USAGE}`);
  let since = null;
  if (values.since !== undefined) {
    // A date alone is its 00:00 UTC, as Date.parse reads it. A time without a zone would be the machine's local time.
    const dated = /^\d{4}-\d\d-\d\d(?:T\d\d:\d\d(?::\d\d(?:\.\d+)?)?(?:Z|[+-]\d\d:\d\d))?$/.test(values.since);
    // Date.parse reads a day that its month doesn't have (2026-02-30) as a day of the next month: such a date is refused.
    const day = values.since.slice(0, 10);
    const utc = dated ? Date.parse(day) : NaN;
    since = Number.isFinite(utc) && new Date(utc).toISOString().startsWith(day) ? Date.parse(values.since) : NaN;
    if (!Number.isFinite(since)) throw new Error(`--since takes a date (2026-12-27, from 00:00 UTC) or a time with its zone (2026-12-27T10:00:00Z), not ${JSON.stringify(values.since)}\n${USAGE}`);
  }
  return { only: surfaces.filter((name) => only.includes(name)), since, dryRun: values["dry-run"], yes: values.yes };
}

/**
 * The time that the history dates a chat at (`createTimeUtc`), in ms; NaN when it names none. On a
 * premium account that was, for a conversation opened since about 2026-12-18, the time of its latest
 * answered turn, and for one opened until 2026-12-16 the time of its first request (hypotheses §83
 * F258). The history gave a number of milliseconds. A time in text counts only with its zone: without
 * one Date.parse would read it as the machine's local time.
 */
export function datedAt(chat) {
  const t = chat?.createTimeUtc;
  return typeof t === "number" ? t : typeof t === "string" && /(?:Z|[+-]\d\d:\d\d)$/.test(t) ? Date.parse(t) : NaN;
}

/**
 * What of a history (core's readCopilotHistory) is to delete: for each surface of `only`, in that
 * order, its conversations that the history dates at `since` or later (all of them without `since`;
 * one without a date only without it).
 */
export function selectConversations(history, { only, since }) {
  const chatsOf = (name) => (name === "chat" ? history.chat : history.apps[name] ?? []);
  return only.map((name) => ({ name, chats: chatsOf(name).filter((chat) => since === null || datedAt(chat) >= since) }));
}

/** Rows of cells as lines: columns two spaces apart, each as wide as its widest cell, the marked ones right-aligned. No line ends in spaces. */
function columnLines(rows, rightAligned) {
  const widths = rows[0].map((_, i) => Math.max(...rows.map((cells) => cells[i].length)));
  return rows.map((cells) => cells.map((text, i) => (rightAligned[i] ? text.padStart(widths[i]) : text.padEnd(widths[i]))).join("  ").trimEnd());
}

/** What the chats of other clients name as their client, each with its number, most first: `<client> <number>, <client> <number>`. A reference's own ID after a hyphen is left out. */
export function otherClients(others) {
  const counts = new Map();
  for (const chat of others) {
    const client = typeof chat?.copilotReferenceId === "string" && chat.copilotReferenceId ? chat.copilotReferenceId.replace(/-[0-9a-f]{16,}$/i, "") : "unnamed";
    counts.set(client, (counts.get(client) ?? 0) + 1);
  }
  return [...counts].sort(([a, n], [b, m]) => m - n || (a < b ? -1 : 1)).map(([client, n]) => `${client} ${n}`).join(", ");
}

/** What the script prints below a table that counts any conversation. */
const COUNTED = [
  "The script doesn't distinguish the conversations that you had yourself (in",
  "the Copilot app, on the web or in an Office app's pane) from the ones that a",
  "proxy or a probe opened: the table counts both.",
];

/** The lines above the question: whose history it is, the table of what is to delete, whose conversations it counts, and what is not deleted. */
export function formatSummary({ account, readAt, since, selected, others }) {
  const iso = (t) => (Number.isFinite(t) ? new Date(t).toISOString() : "-");
  const times = (chats) => chats.map(datedAt).filter(Number.isFinite);
  const rows = selected.map(({ name, chats }) => {
    const dated = times(chats);
    return [name, String(chats.length), dated.length ? iso(Math.min(...dated)) : "-", dated.length ? iso(Math.max(...dated)) : "-"];
  });
  const total = selected.reduce((n, { chats }) => n + chats.length, 0);
  return [
    `Copilot history of ${account}, read ${readAt}${since === null ? "" : `: the conversations that it dates at ${iso(since)} or later`}`,
    ...columnLines([["Surface", "Conversations", "Oldest dated", "Newest dated"], ...rows, ["Total", String(total), "", ""]], [false, true, false, false]),
    ...(total > 0 ? COUNTED : []),
    ...(others.length ? [`Not deleted: ${others.length} chat${others.length === 1 ? "" : "s"} of other clients (${otherClients(others)})`] : []),
  ].join("\n");
}

/** `ids` in groups of `size`. */
export function batches(ids, size = BATCH) {
  const out = [];
  for (let i = 0; i < ids.length; i += size) out.push(ids.slice(i, i + size));
  return out;
}

/**
 * Delete a surface's conversations, `BATCH` a request and `AT_ONCE` requests at a time. `send` deletes
 * one group and resolves to the IDs that the history says it deleted. A request that fails is sent
 * once more, 2 s later; after that its conversations count as not deleted, and the others go on.
 * Resolves to how many the history said it deleted, and what the requests that failed twice said.
 */
export async function deleteAll(ids, send, { onProgress = () => {}, retryAfterMs = 2000, atOnce = AT_ONCE } = {}) {
  let deleted = 0;
  let asked = 0;
  const errors = [];
  const groups = batches(ids);
  const next = async () => {
    for (let group = groups.shift(); group; group = groups.shift()) {
      let gone = null;
      for (let attempt = 0; attempt < 2 && gone === null; attempt++) {
        if (attempt > 0) await new Promise((resolve) => setTimeout(resolve, retryAfterMs));
        try {
          gone = await send(group);
        } catch (error) {
          if (attempt > 0) errors.push(String(error?.message ?? error));
        }
      }
      asked += group.length;
      deleted += gone?.length ?? 0;
      onProgress({ asked, deleted, of: ids.length });
    }
  };
  await Promise.all(Array.from({ length: Math.min(atOnce, groups.length) }, next));
  return { deleted, errors };
}

/**
 * Ask a question on a terminal. Resolves to the line that was typed. Rejects when there is none: the
 * input ended (Ctrl+D), or the question was cancelled (Ctrl+C). Without the second promise the first
 * stays pending when the input ends and the output is a pipe, and Node ends the script with exit
 * status 13.
 */
export async function askOn(input, output, question) {
  const asking = createInterface({ input, output });
  try {
    const noAnswer = new Promise((_, reject) => { asking.once("close", () => reject(new Error("Nothing deleted: the question got no answer."))); });
    return await Promise.race([asking.question(question), noAnswer]);
  } finally {
    asking.close();
  }
}

/**
 * The script's whole run, with what it reads, deletes, prints and asks through given as `io`, so that a
 * test can give its own `io`. Resolves to the exit status. Nothing is deleted before the question is
 * answered with `yes` (or `--yes` was given), and only the conversations of `selectConversations` are
 * named in a deletion: never a chat of another client.
 *
 * `io`: `read()` resolves to `{ account, history }` (core's readCopilotHistory, with the apps' lists);
 * `send(surface, ids)` deletes one group of a surface's conversations and resolves to the IDs that the
 * history says it deleted; `out` and `err` print a line; `canAsk` says whether there is a terminal,
 * and `ask(question)` resolves to its answer, or rejects without one, which ends the run before anything
 * is deleted; `now()` is the time of the reading.
 */
export async function run(argv, io) {
  const options = parseOptions(argv);
  const { account, history } = await io.read();
  const selected = selectConversations(history, options);
  io.out(formatSummary({ account, readAt: io.now().toISOString(), since: options.since, selected, others: history.others }));
  const total = selected.reduce((n, { chats }) => n + chats.length, 0);
  if (options.dryRun) {
    io.out("Nothing deleted (--dry-run).");
    return 0;
  }
  if (total === 0) {
    io.out("Nothing to delete.");
    return 0;
  }
  if (!options.yes) {
    if (!io.canAsk) {
      io.err("Nothing deleted: there is no terminal to ask on. Pass --yes to delete without the question, or --dry-run to list only.");
      return 2;
    }
    const one = total === 1;
    const answer = await io.ask(`Delete ${one ? "this conversation" : `these ${total} conversations`} from the Copilot history of ${account}? This can't be undone. Type yes to delete ${one ? "it" : "them"}: `);
    if (String(answer).trim().toLowerCase() !== "yes") {
      io.out("Nothing deleted.");
      return 2;
    }
  }
  let failed = false;
  for (const { name, chats } of selected) {
    if (chats.length === 0) continue;
    // One line of progress every 100 conversations, and at the end.
    let said = 0;
    const onProgress = ({ asked, deleted: gone, of }) => {
      if (asked < of && asked - said < 100) return;
      said = asked;
      io.err(`${name}: asked for ${asked} of ${of}, ${gone} deleted`);
    };
    const { deleted, errors } = await deleteAll(chats.map((chat) => chat.conversationId), (ids) => io.send(name, ids), { onProgress, retryAfterMs: io.retryAfterMs });
    io.out(`${name}: the history says it deleted ${deleted} of ${chats.length}`);
    for (const error of new Set(errors)) io.err(`${name}: a request failed twice: ${error}`);
    failed ||= errors.length > 0;
  }
  // What the history has now, of what was to delete.
  const wanted = new Set(selected.flatMap(({ chats }) => chats.map((chat) => chat.conversationId)));
  const after = selectConversations((await io.read()).history, { ...options, since: null });
  const left = after.map(({ name, chats }) => ({ name, n: chats.filter((chat) => wanted.has(chat.conversationId)).length }));
  io.out(`Left of them in the history, read again: ${left.map(({ name, n }) => `${name} ${n}`).join(", ")}`);
  return failed || left.some(({ n }) => n > 0) ? 1 : 0;
}

/** The run on the signed-in account's history, on this process's terminal. */
async function main() {
  process.exitCode = await run(process.argv.slice(2), {
    // The token is asked for again for each request: a long run can outlast one.
    read: async () => {
      const token = await getToken();
      const claims = decodeJwt(token);
      const history = await readCopilotHistory(token, Object.fromEntries(APPS.map((app) => [app.backend, officeAgentHistoryList(app)])));
      return { account: claims.upn ?? claims.unique_name ?? claims.oid, history };
    },
    send: async (surface, ids) => {
      const limit = AbortSignal.timeout(REQUEST_MS);
      const app = officeAgentFor(surface);
      return app ? deleteOfficeAgentChats(app, await getToken(), ids, limit) : deleteChatConversations(await getToken(), ids, limit);
    },
    out: (line) => console.log(line),
    err: (line) => console.error(line),
    canAsk: Boolean(process.stdin.isTTY),
    ask: (question) => askOn(process.stdin, process.stdout, question),
    now: () => new Date(),
  });
}

/** Whether Node runs this file as its main script, also when started through a symlink. */
function runAsMain() {
  if (!process.argv[1]) return false;
  try {
    return realpathSync(process.argv[1]) === fileURLToPath(import.meta.url);
  } catch {
    return false;
  }
}

if (runAsMain()) {
  try {
    await main();
  } catch (error) {
    console.error(error?.message ?? error);
    process.exitCode = 1;
  }
}
