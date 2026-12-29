import { randomUUID } from "node:crypto";
import { mkdirSync, readdirSync, readFileSync, readlinkSync, renameSync, rmSync, unlinkSync, writeFileSync } from "node:fs";
import { homedir, hostname } from "node:os";
import { join } from "node:path";
import { createLogger } from "./log.js";

const log = createLogger("aether");

/** Where each proxy process lists the agent runtime's conversations it has open, one file per process. */
export const DEFAULT_LEDGER_DIR = join(homedir(), ".config", "opencode-m365", "runtime-conversations");
/** How often a process writes its file again while it has conversations open. */
const REWRITE_MS = 60_000;
/** A process counts as ended when its file misses this many of those writes in a row. */
const MISSED_REWRITES = 5;
/** Sentinel for a `<pid>-<uuid>.json` file lacking a finite `written` timestamp (real timestamps are >= 1). */
const INVALID_WRITTEN = -1;
/** Where this process's pid is valid. */
const HERE = pidSpace();

/** A conversation a proxy opened on the agent runtime (Cowork or Code), or one with an Office app's agent (`mode` is the app's backend, for example `word`). */
export interface LedgerEntry<M extends string = "cowork" | "code"> {
  /** The runtime's session key: a UUID (Cowork) or `code-<uuid>` (Code). For an Office app's agent, the server's conversation ID. */
  session: string;
  mode: M;
  /** When the proxy opened it (ms). */
  at: number;
}

/** What a process's file holds. */
interface LedgerFile<M extends string> {
  /** Where the process's pid is valid. */
  where?: string;
  /** When the process last wrote the file (ms). */
  written?: number;
  conversations: LedgerEntry<M>[];
}

interface Candidate<M extends string> {
  /** Omitted when the file's process is already confirmed dead by pid. */
  written?: number;
  /** True for `<pid>-<uuid>.json`, false for legacy `<pid>.json`. */
  hasUuid: boolean;
  conversations: LedgerEntry<M>[];
}

/**
 * The agent runtime's conversations this process has open, kept in a file of its
 * own (`<dir>/<pid>-<uuid>.json`). The runtime lists every conversation in the
 * user's Copilot sidebar until it's deleted, and a proxy deletes the ones it
 * leaves (AetherSession.discard); a proxy that's stopped or restarted can't, so
 * the next one deletes them from its files (aether.ts `trackRuntimeConversations`).
 * office-agent.ts's `trackOfficeAgentChats` keeps a list of the same kind, in a
 * directory of its own, of the conversations with the Office apps' agents whose
 * chats are in the user's Copilot history until the process deletes them: `modes`
 * names the entries a list holds, and `what` names them in the log.
 *
 * The pid shows whether a file's process still runs only where that pid is valid.
 * It shows nothing for a proxy in another container, nor for one that had this
 * process's own pid, as the proxies of a container have one after the other. So a
 * process writes its file again every minute while it has conversations open, and
 * such a file is a leftover once nobody has written it for five minutes.
 */
export class RuntimeLedger<M extends string = "cowork" | "code"> {
  private readonly file: string;
  private readonly open = new Map<string, LedgerEntry<M>>();
  private rewrite: ReturnType<typeof setTimeout> | undefined;
  private written = 0;
  private stopped = false;
  private readonly cancelWaits = new Set<() => void>();

  constructor(
    readonly dir: string = DEFAULT_LEDGER_DIR,
    private readonly pid: number = process.pid,
    /** The modes of the entries that a list holds; null for every mode, one that this process doesn't know included. */
    private readonly modes: readonly string[] | null = ["cowork", "code"],
    private readonly what: string = "agent runtime conversations",
  ) {
    this.file = join(dir, `${pid}-${randomUUID()}.json`);
  }

  add(entry: LedgerEntry<M>): void {
    if (this.open.has(entry.session)) return;
    this.open.set(entry.session, entry);
    this.save();
  }

  remove(session: string): void {
    if (this.open.delete(session)) this.save();
  }

  /** Stop the periodic rewrite timer and any pending leftover wait, leaving the file on disk. */
  stop(): void {
    this.stopped = true;
    clearTimeout(this.rewrite);
    this.rewrite = undefined;
    for (const cancel of [...this.cancelWaits]) cancel();
  }

  /**
   * The conversations of processes confirmed dead by pid right now; their files are removed.
   * Does not wait for files from other PID namespaces or with this process's own pid.
   */
  takeImmediateLeftovers(): LedgerEntry<M>[] {
    if (this.stopped) return [];
    const out: LedgerEntry<M>[] = [];
    for (const [file, { written, conversations }] of this.others()) {
      if (written !== undefined) continue;
      if (claim(file, this.what)) out.push(...conversations);
    }
    return out;
  }

  /**
   * The conversations of processes no longer running; their files are removed.
   * Takes five minutes when there's a file whose pid shows nothing.
   */
  async takeLeftovers(): Promise<LedgerEntry<M>[]> {
    if (this.stopped) return [];
    const before = this.others();
    if ([...before.values()].some(({ written }) => written !== undefined)) {
      // One pause per write: a suspend of the machine can end one early, and a running process writes in the others.
      for (let i = 0; i < MISSED_REWRITES; i++) {
        if (this.stopped) return [];
        await this.pause(REWRITE_MS);
      }
      if (this.stopped) return [];
    }
    const after = this.others();
    const out: LedgerEntry<M>[] = [];
    const seen = new Set<string>();
    for (const [file, { written, conversations }] of after) {
      if (before.get(file)?.written !== written) continue;
      seen.add(file);
      if (claim(file, this.what)) out.push(...conversations);
    }
    // A `<pid>-<uuid>.json` file already confirmed dead by pid in `before` stays dead even if its pid was reused during the wait.
    for (const [file, { written, hasUuid, conversations }] of before) {
      if (written !== undefined || !hasUuid || seen.has(file)) continue;
      if (claim(file, this.what)) out.push(...conversations);
    }
    return out;
  }

  /**
   * The files of other processes, except those whose pid shows that the process
   * runs. `written` is left out where the pid shows that it has ended.
   */
  private others(): Map<string, Candidate<M>> {
    const out = new Map<string, Candidate<M>>();
    let names: string[];
    try {
      names = readdirSync(this.dir);
    } catch {
      return out;
    }
    for (const name of names) {
      const file = join(this.dir, name);
      const [, pidStr, uuid] = /^(\d+)(-.+)?\.json$/.exec(name) ?? [];
      if (!pidStr || file === this.file) continue;
      const pid = Number(pidStr);
      const hasUuid = Boolean(uuid);
      const list = this.read(file, hasUuid);
      if (!list) continue;
      // `<pid>.json` is an earlier version's: it doesn't say where its pid is valid, and it's written only when a
      // conversation is opened or deleted. Only its pid can be used, and one with this process's own pid is left: a
      // proxy in another container may be using it.
      const byPid = pid !== this.pid && (!hasUuid || list.where === HERE);
      if (byPid ? processAlive(pid) : !hasUuid) continue;
      out.set(file, byPid
        ? { hasUuid, conversations: list.conversations }
        : { written: list.written, hasUuid, conversations: list.conversations });
    }
    return out;
  }

  /**
   * Read a ledger file. Returns null on I/O errors (including ENOENT when a concurrent process removed it) so transient
   * read failures never delete a live file; corrupt JSON in `<pid>-<uuid>.json` uses INVALID_WRITTEN so it waits five
   * minutes before removal.
   */
  private read(file: string, hasUuid: boolean): LedgerFile<M> | null {
    let raw: string;
    try {
      raw = readFileSync(file, "utf8");
    } catch (err: any) {
      if (err?.code !== "ENOENT") {
        log.info(`Unreadable list of ${this.what} ${file}: ${err?.message ?? err}`);
      }
      return null;
    }
    try {
      const parsed = JSON.parse(raw);
      if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
        throw new Error("not a JSON object");
      }
      const where = typeof parsed.where === "string" ? parsed.where : undefined;
      const written = typeof parsed.written === "number" && Number.isFinite(parsed.written) ? parsed.written : undefined;
      const conversations = Array.isArray(parsed.conversations) ? parsed.conversations.filter((e: unknown): e is LedgerEntry<M> => isEntry(e, this.modes)) : [];
      return { where, written: written ?? (hasUuid ? INVALID_WRITTEN : undefined), conversations };
    } catch (err: any) {
      log.info(`Unreadable list of ${this.what} ${file}: ${err?.message ?? err}`);
      return hasUuid ? { written: INVALID_WRITTEN, conversations: [] } : { where: HERE, conversations: [] };
    }
  }

  private save(): void {
    clearTimeout(this.rewrite);
    this.rewrite = undefined;
    if (!this.stopped && this.open.size > 0) {
      this.rewrite = setTimeout(() => this.save(), REWRITE_MS);
      this.rewrite.unref?.();
    }
    try {
      if (this.open.size === 0) {
        rmSync(this.file, { force: true });
        return;
      }
      mkdirSync(this.dir, { recursive: true });
      const tmp = `${this.file}.tmp`;
      this.written = Math.max(Date.now(), this.written + 1);
      try {
        writeFileSync(tmp, JSON.stringify({ pid: this.pid, where: HERE, written: this.written, conversations: [...this.open.values()] }));
        renameSync(tmp, this.file);
      } catch (err) {
        try { rmSync(tmp, { force: true }); } catch {}
        throw err;
      }
    } catch (err: any) {
      log.info(`Couldn't record the ${this.what} in ${this.file}: ${err?.message ?? err}`);
    }
  }

  /** Resolves after `ms`, or early on `stop()`, and doesn't keep the process running until then. */
  private pause(ms: number): Promise<void> {
    return new Promise((resolve) => {
      const done = () => {
        clearTimeout(timer);
        this.cancelWaits.delete(done);
        resolve();
      };
      const timer = setTimeout(done, ms);
      timer.unref?.();
      this.cancelWaits.add(done);
    });
  }
}

function isEntry(value: unknown, modes: readonly string[] | null): boolean {
  const e = value as LedgerEntry<string>;
  return !!e && typeof e.session === "string" && (modes ? modes.includes(e.mode) : typeof e.mode === "string" && e.mode !== "") && typeof e.at === "number";
}

/** Remove a leftover file to claim it; false if another process already removed it or removal fails. */
function claim(file: string, what: string): boolean {
  try {
    unlinkSync(file);
    return true;
  } catch (err: any) {
    if (err?.code !== "ENOENT") {
      log.info(`Couldn't remove leftover list of ${what} ${file}: ${err?.message ?? err}`);
    }
    return false;
  }
}

/** Signal 0 only checks that the process exists; EPERM means it does, under another user. */
function processAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0 || pid > 2147483647) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err: any) {
    return err?.code === "EPERM";
  }
}

/** Where this process's pid is valid: on Linux this kernel boot and PID namespace; elsewhere the host name. */
function pidSpace(): string {
  try {
    const ns = readlinkSync("/proc/self/ns/pid");
    try {
      const boot = readFileSync("/proc/sys/kernel/random/boot_id", "utf8").trim();
      if (boot) return `${boot} ${ns}`;
    } catch {
      // Fall back to the host name when /proc/sys is unavailable.
    }
    return `${hostname()} ${ns}`;
  } catch {
    return hostname();
  }
}
