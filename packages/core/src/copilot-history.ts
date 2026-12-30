import { randomUUID } from "node:crypto";
import { INCLUDED_SCENARIO, decodeJwt } from "./copilot.js";

// --- The user's Copilot history ----------------------------------------------------------
//
// M365 stores each conversation with Copilot as one of the user's chats: those of M365
// Copilot Chat, which the `chat` backend opens over Chathub or StreamHub, and those of
// the Office apps' Copilot agents. A temporary chat (`disableMemory=1`, session.ts) is
// stored too: the web client's sidebar doesn't show it (docs/hypotheses.md §16 F29), and
// the list below has it (§83 F258). `substrate.office.com/m365Copilot/` lists the chats
// (`GetChats`) and deletes them (`DeleteConversation`), with Chathub's token (auth.ts
// `getToken`). An app's history pane does both, and the proxy deletes the chats of the
// apps' agents that it opened (office-agent.ts).

type Json = Record<string, any>;

const HISTORY_URL = "https://substrate.office.com/m365Copilot/";
/** How long one request to the history may take. A full page took 1.7 to 1.8 s (docs/hypotheses.md §83 F258). */
export const HISTORY_TIMEOUT_MS = 15_000;
/** The chats asked for in one page. The server returns up to 1,000 for this, and up to 200 for a request that names no number. */
const PAGE_SIZE = 1000;
/** Pages read of one list at most: a list that never ends is the server's error. */
const MAX_PAGES = 1000;
/** Pages in a row that bring no new chat and still name a next page, after which a list counts as read. */
const EMPTY_PAGES = 3;

/** A list of the history: what `GetChats` is asked for, and the scenario the request names. */
export interface HistoryList {
  /** The client that the request names (`source`): `officeweb` for M365 Copilot Chat, the app's own name for an app's pane. */
  source: string;
  /** `appchat`, `bizchat` or `webchat`. */
  threadType: string;
  /** The app whose chats to list (`Word`); without it the list has the chats of every client. */
  productThreadType?: string;
  /** Other fields of the request, as a client sends them (`mergeWorkWebChats`, `traceId`). */
  fields?: Json;
  /** `X-Scenario`: the server answers 403 without one. */
  scenario: string;
}

/** The headers of a request to the history. `signal` ends it; by default it ends after HISTORY_TIMEOUT_MS. */
function historyRequest(token: string, scenario: string, signal = AbortSignal.timeout(HISTORY_TIMEOUT_MS)): RequestInit {
  const { oid, tid } = decodeJwt(token);
  return {
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
      "X-ClientRequestId": randomUUID(),
      "X-Scenario": scenario,
      "X-AnchorMailbox": `Oid:${oid}@${tid}`,
      "X-RoutingParameter-SessionKey": oid,
    },
    signal,
  };
}

/**
 * The chats of one list of the user's Copilot history, newest first. `token` is
 * Chathub's token (getToken). The server answers a page at a time, with a
 * `syncState` to send for the next one. It reads a batch of chats and then
 * removes some from it, so a page can be shorter than what was asked for and
 * not be the last: the pages are read until one names no `syncState` (the last
 * page seen of every list had no chat and none), names the one it was asked
 * with, or is the third in a row without a chat that an earlier page didn't
 * have. Rejects when a request fails or the server's answer says that it did.
 * Each request has its own time limit.
 */
export async function listCopilotChats(token: string, list: HistoryList): Promise<Json[]> {
  const chats: Json[] = [];
  const seen = new Set<string>();
  let syncState: string | undefined;
  let empty = 0;
  for (let page = 0; page < MAX_PAGES; page++) {
    const request = {
      source: list.source,
      traceId: randomUUID(),
      ...(list.productThreadType ? { productThreadType: list.productThreadType } : {}),
      threadType: list.threadType,
      MaxReturnedChatsCount: PAGE_SIZE,
      ...list.fields,
      ...(syncState ? { syncState } : {}),
    };
    const res = await fetch(`${HISTORY_URL}GetChats?request=${encodeURIComponent(JSON.stringify(request))}`, historyRequest(token, list.scenario));
    if (!res.ok) throw new Error(`GetChats answered HTTP ${res.status}`);
    const body = (await res.json()) as { chats?: Json[]; syncState?: unknown; result?: { value?: unknown } } | null;
    // `Success` in every answer seen. Another value is a list that wasn't read: it must not count as an empty one.
    const value = body?.result?.value;
    if (typeof value === "string" && value !== "Success") throw new Error(`GetChats answered ${value}`);
    const got = Array.isArray(body?.chats) ? body.chats : [];
    let fresh = 0;
    for (const chat of got) {
      const id = typeof chat?.conversationId === "string" ? chat.conversationId : "";
      if (id && seen.has(id)) continue;
      if (id) seen.add(id);
      chats.push(chat);
      fresh++;
    }
    empty = fresh === 0 ? empty + 1 : 0;
    const next = typeof body?.syncState === "string" ? body.syncState : "";
    if (!next || next === syncState || empty >= EMPTY_PAGES) break;
    syncState = next;
  }
  return chats;
}

/**
 * Delete chats from the user's Copilot history, as a history pane's Delete does.
 * Resolves to the IDs the server says it deleted: it answers `Success` and names
 * none for a conversation its history doesn't have, and names one again whose
 * chat it has deleted before. `signal` ends the request, and once it has aborted
 * none is sent.
 */
export async function deleteCopilotChats(token: string, from: Pick<HistoryList, "source" | "scenario">, conversationIds: string[], signal?: AbortSignal): Promise<string[]> {
  const res = await fetch(`${HISTORY_URL}DeleteConversation`, {
    ...historyRequest(token, from.scenario, signal),
    method: "POST",
    body: JSON.stringify({ conversationIdsToDelete: conversationIds, source: from.source, traceId: randomUUID() }),
  });
  if (!res.ok) throw new Error(`DeleteConversation answered HTTP ${res.status}`);
  const body = (await res.json()) as { conversationIdsDeleted?: unknown[]; result?: { value?: string } } | null;
  const deleted = body?.conversationIdsDeleted;
  const value = body?.result?.value ?? "Success";
  if (value !== "Success") throw new Error(`DeleteConversation answered ${value}`);
  if (!Array.isArray(deleted)) throw new Error("DeleteConversation answered without conversationIdsDeleted");
  return conversationIds.filter((id) => deleted.includes(id));
}

// --- The history's lists, by client -------------------------------------------------------

/** What the proxy names in a request to the history for M365 Copilot Chat: the `source` and the scenario of the web client's chat connection. */
const CHAT_HISTORY = { source: "officeweb", scenario: INCLUDED_SCENARIO } as const;
/**
 * The list that has the chats of every client but the ones that M365 Copilot Chat
 * saved: its temporary chats, which is what the proxy opens, and the chats of the
 * Office apps' agents (docs/hypotheses.md §83 F258).
 */
const EVERY_CLIENTS_LIST: HistoryList = { ...CHAT_HISTORY, threadType: "appchat" };
/**
 * The lists of the chats that M365 Copilot Chat saved. A conversation that the
 * proxy opened without `disableMemory=1` was in the `webchat` one, with its tone,
 * and not in the list above; none that the proxy opened was in the `bizchat` one.
 */
const SAVED_CHAT_LISTS: readonly HistoryList[] = ["bizchat", "webchat"].map((threadType) => ({ ...CHAT_HISTORY, threadType }));

/** The user's Copilot history, by the client that each chat is of. */
export interface CopilotHistory {
  /**
   * The conversations of M365 Copilot Chat: the ones that the `chat` backend opens
   * over Chathub or StreamHub, temporary or saved, and the user's own
   * conversations. A chat of that kind names a `tone`, and only a chat that names
   * one is here, whichever list had it.
   */
  chat: Json[];
  /** The chats of each Office app's agent, by the name its list was given under. */
  apps: Record<string, Json[]>;
  /**
   * The chats of every other client: they name no tone and are in none of the
   * app lists that were given (`OutlookAuditLog`, an app whose list wasn't
   * given), in the list of every client's chats or in a list of saved chats.
   */
  others: Json[];
}

/**
 * Read the user's Copilot history: the list of every client's chats (`appchat`),
 * the lists of M365 Copilot Chat's saved chats (`bizchat`, `webchat`), and each
 * list of `appLists` (an Office app's list, office-agent.ts
 * `officeAgentHistoryList`), one request at a time. The server also has a
 * `coworkchat` list, which isn't read: it had no conversation that the `chat`
 * backend had opened (docs/hypotheses.md §83 F258). `token` is Chathub's token
 * (getToken). Rejects when a request fails.
 */
export async function readCopilotHistory(token: string, appLists: Readonly<Record<string, HistoryList>> = {}): Promise<CopilotHistory> {
  // Every chat of the three lists, once.
  const listed = new Map<string, Json>();
  for (const list of [EVERY_CLIENTS_LIST, ...SAVED_CHAT_LISTS]) {
    for (const c of await listCopilotChats(token, list)) if (typeof c?.conversationId === "string" && !listed.has(c.conversationId)) listed.set(c.conversationId, c);
  }
  // A saved list's chat without a tone is not taken for a conversation of M365 Copilot Chat: none was seen,
  // and a caller deletes by this.
  const chat = new Map([...listed].filter(([, c]) => typeof c.tone === "string" && c.tone !== ""));
  const apps: Record<string, Json[]> = {};
  const ofApps = new Set<string>();
  for (const [name, list] of Object.entries(appLists)) {
    apps[name] = (await listCopilotChats(token, list)).filter((c) => typeof c?.conversationId === "string" && !chat.has(c.conversationId) && !ofApps.has(c.conversationId));
    for (const c of apps[name]) ofApps.add(c.conversationId);
  }
  const others = [...listed.values()].filter((c) => !chat.has(c.conversationId) && !ofApps.has(c.conversationId));
  return { chat: [...chat.values()], apps, others };
}

/** Delete conversations of M365 Copilot Chat from the user's history. Resolves to the IDs the server says it deleted. */
export function deleteChatConversations(token: string, conversationIds: string[], signal?: AbortSignal): Promise<string[]> {
  return deleteCopilotChats(token, CHAT_HISTORY, conversationIds, signal);
}

/**
 * Delete the chat that one conversation of M365 Copilot Chat left in the user's
 * history, for a turn that was sent for something else than its reply (a
 * metering map). The history names no conversation for an ID that it doesn't
 * have, so the deletion is asked for `delaysMs` after one another until it names
 * this one. How soon after a turn the history has its chat wasn't measured: a
 * request 4 s after one found it (docs/hypotheses.md §83 F258).
 * Resolves to whether it did. Never rejects. The waits don't keep the process
 * running, so that a proxy can end during one; a script that awaits the result
 * passes `keepAlive`, without which Node ends it at the first wait (exit status
 * 13) when nothing else is running.
 */
export async function deleteChatConversationWhenStored(
  getToken: () => Promise<string>,
  conversationId: string,
  delaysMs: readonly number[] = [5_000, 10_000, 20_000],
  { keepAlive = false }: { keepAlive?: boolean } = {},
): Promise<boolean> {
  for (const delay of delaysMs) {
    await new Promise<void>((resolve) => {
      const timer = setTimeout(resolve, delay);
      if (!keepAlive) timer.unref?.();
    });
    try {
      if ((await deleteChatConversations(await getToken(), [conversationId])).length > 0) return true;
    } catch {
      // Asked for again after the next delay.
    }
  }
  return false;
}
