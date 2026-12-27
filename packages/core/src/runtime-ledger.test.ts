import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { RuntimeLedger, type LedgerEntry } from "./runtime-ledger.js";

describe("RuntimeLedger", () => {
  const NO_PROCESS = 2147483647;
  let dir: string;

  beforeEach(() => {
    vi.useFakeTimers();
    dir = mkdtempSync(join(tmpdir(), "runtime-ledger-"));
  });
  afterEach(() => {
    vi.restoreAllMocks();
    vi.useRealTimers();
    rmSync(dir, { recursive: true, force: true });
  });

  const entry = (session: string): LedgerEntry => ({ session, mode: "cowork", at: Date.now() });
  const sessions = (entries: LedgerEntry[]) => entries.map((e) => e.session).sort();
  /** The conversations in all the ledger files (ignoring directories or corrupt files). */
  const listed = () =>
    sessions(
      readdirSync(dir).flatMap((name) => {
        try {
          const parsed = JSON.parse(readFileSync(join(dir, name), "utf8"));
          return Array.isArray(parsed?.conversations) ? parsed.conversations : [];
        } catch {
          return [];
        }
      }),
    );
  /** A process opened a conversation and has ended: its rewrite timer no longer runs. */
  const ended = (session: string, pid?: number) => {
    const ledger = new RuntimeLedger(dir, pid);
    ledger.add(entry(session));
    ledger.stop();
  };

  it("takes what an ended process with the same pid left, not what a running one has open, nor its own", async () => {
    ended("left"); // the proxy before this one in a container
    const running = new RuntimeLedger(dir);
    running.add(entry("theirs")); // a proxy in another container, or another ledger in this process
    const own = new RuntimeLedger(dir);
    own.add(entry("own"));
    const leftovers = own.takeLeftovers();
    own.add(entry("own, opened meanwhile"));
    await vi.advanceTimersByTimeAsync(5 * 60_000);
    expect(sessions(await leftovers)).toEqual(["left"]);
    expect(listed()).toEqual(["own", "own, opened meanwhile", "theirs"]);
  });

  it("doesn't use the pid of a file from another container", async () => {
    const write = (pid: number, session: string) =>
      writeFileSync(join(dir, `${pid}-${session}.json`), JSON.stringify({ pid, where: "another container", written: Date.now(), conversations: [entry(session)] }));
    write(NO_PROCESS, "theirs");
    setTimeout(() => write(NO_PROCESS, "theirs"), 4 * 60_000); // its process runs there, and missed three writes
    write(process.ppid, "left"); // its process has ended there; the one that has the pid here is another
    const leftovers = new RuntimeLedger(dir).takeLeftovers();
    await vi.advanceTimersByTimeAsync(5 * 60_000);
    expect(sessions(await leftovers)).toEqual(["left"]);
    expect(listed()).toEqual(["theirs"]);
  });

  it("takes a file from here at once when no process has its pid, and leaves it when one has", async () => {
    ended("left", NO_PROCESS);
    ended("theirs", process.ppid);
    expect(sessions(await new RuntimeLedger(dir).takeLeftovers())).toEqual(["left"]);
    expect(listed()).toEqual(["theirs"]);
  });

  it("does the same with an earlier version's file, and leaves one with its own pid", async () => {
    for (const [pid, session] of [[NO_PROCESS, "left"], [process.ppid, "theirs"], [process.pid, "unknown"]] as const) {
      writeFileSync(join(dir, `${pid}.json`), JSON.stringify({ pid, conversations: [entry(session)] }));
    }
    expect(sessions(await new RuntimeLedger(dir).takeLeftovers())).toEqual(["left"]);
    expect(listed()).toEqual(["theirs", "unknown"]);
  });

  it("has a file, and writes it again, only while it has conversations open", () => {
    const ledger = new RuntimeLedger(dir);
    ledger.add(entry("one"));
    ledger.add(entry("two"));
    ledger.remove("one");
    expect([listed(), vi.getTimerCount()]).toEqual([["two"], 1]);
    ledger.remove("two");
    expect([listed(), vi.getTimerCount()]).toEqual([[], 0]);
  });

  it("takes immediate same-namespace leftovers at once even while a file from another container is present", async () => {
    ended("host-dead", NO_PROCESS);
    writeFileSync(
      join(dir, `${process.pid}-container.json`),
      JSON.stringify({ pid: process.pid, where: "another container", written: Date.now(), conversations: [entry("container-open")] }),
    );
    const ledger = new RuntimeLedger(dir);
    expect(sessions(ledger.takeImmediateLeftovers())).toEqual(["host-dead"]);
    expect(listed()).toEqual(["container-open"]);
  });

  it("claims each leftover file at most once when two ledgers race on it", async () => {
    ended("shared-leftover");
    const first = new RuntimeLedger(dir);
    const second = new RuntimeLedger(dir);
    const p1 = first.takeLeftovers();
    const p2 = second.takeLeftovers();
    await vi.advanceTimersByTimeAsync(5 * 60_000);
    const [r1, r2] = await Promise.all([p1, p2]);
    expect(sessions([...r1, ...r2])).toEqual(["shared-leftover"]);
    expect([r1.length, r2.length].sort()).toEqual([0, 1]);
  });

  it("still takes a dead UUID file if the OS reuses its pid during the wait, but leaves a legacy file", async () => {
    const reusedPid = 424242;
    ended("uuid-dead", reusedPid);
    writeFileSync(join(dir, `${reusedPid}.json`), JSON.stringify({ pid: reusedPid, conversations: [entry("legacy-reused")] }));
    writeFileSync(
      join(dir, `${process.pid}-wait.json`),
      JSON.stringify({ pid: process.pid, where: "another container", written: Date.now(), conversations: [entry("other-dead")] }),
    );
    let reused = false;
    const origKill = process.kill.bind(process);
    vi.spyOn(process, "kill").mockImplementation(((pid: number, signal?: string | number) => {
      if (pid === reusedPid) {
        if (reused) return true;
        const err: NodeJS.ErrnoException = new Error("ESRCH");
        err.code = "ESRCH";
        throw err;
      }
      return origKill(pid, signal as any);
    }) as typeof process.kill);

    const leftovers = new RuntimeLedger(dir).takeLeftovers();
    reused = true;
    await vi.advanceTimersByTimeAsync(5 * 60_000);
    expect(sessions(await leftovers)).toEqual(["other-dead", "uuid-dead"]);
    expect(listed()).toEqual(["legacy-reused"]);
  });

  it("waits five minutes on corrupt or malformed UUID files and keeps them if overwritten by a live process", async () => {
    const corruptDead = join(dir, `${NO_PROCESS}-corrupt-dead.json`);
    const badWrittenDead = join(dir, `${NO_PROCESS}-bad-written.json`);
    const corruptLive = join(dir, `${NO_PROCESS}-corrupt-live.json`);
    writeFileSync(corruptDead, "{truncated");
    writeFileSync(badWrittenDead, JSON.stringify({ pid: NO_PROCESS, where: "another container", written: {}, conversations: [entry("salvaged")] }));
    writeFileSync(corruptLive, "{briefly-corrupt");
    setTimeout(() => {
      writeFileSync(corruptLive, JSON.stringify({ pid: NO_PROCESS, where: "another container", written: Date.now(), conversations: [entry("recovered")] }));
    }, 60_000);

    const ledger = new RuntimeLedger(dir);
    expect(ledger.takeImmediateLeftovers()).toEqual([]);
    const leftovers = ledger.takeLeftovers();
    await vi.advanceTimersByTimeAsync(5 * 60_000);
    expect(sessions(await leftovers)).toEqual(["salvaged"]);
    expect(readdirSync(dir)).toEqual([`${NO_PROCESS}-corrupt-live.json`]);
    expect(listed()).toEqual(["recovered"]);
  });

  it("ignores unreadable entries such as directories without throwing", async () => {
    mkdirSync(join(dir, `${NO_PROCESS}-dir.json`));
    ended("valid-dead", NO_PROCESS);
    const ledger = new RuntimeLedger(dir);
    expect(sessions(await ledger.takeLeftovers())).toEqual(["valid-dead"]);
    expect(readdirSync(dir)).toEqual([`${NO_PROCESS}-dir.json`]);
  });

  it("does not treat pid 0 or out-of-range pids as alive", async () => {
    const killSpy = vi.spyOn(process, "kill");
    ended("zero-pid", 0);
    writeFileSync(join(dir, "0.json"), JSON.stringify({ pid: 0, conversations: [entry("legacy-zero")] }));
    writeFileSync(join(dir, "99999999999999.json"), JSON.stringify({ pid: 99999999999999, conversations: [entry("huge-pid")] }));

    const ledger = new RuntimeLedger(dir);
    expect(sessions(await ledger.takeLeftovers())).toEqual(["huge-pid", "legacy-zero", "zero-pid"]);
    expect(killSpy).not.toHaveBeenCalled();
  });

  it("advances written monotonically even if the system clock steps backward", async () => {
    const running = new RuntimeLedger(dir);
    running.add(entry("live"));
    const [file] = readdirSync(dir);
    const firstWritten = JSON.parse(readFileSync(join(dir, file), "utf8")).written;

    const watcher = new RuntimeLedger(dir);
    const leftovers = watcher.takeLeftovers();
    // Freeze Date.now() to the exact initial timestamp across all rewrites (simulates clock step-back).
    vi.spyOn(Date, "now").mockReturnValue(firstWritten);
    await vi.advanceTimersByTimeAsync(5 * 60_000);

    const latestWritten = JSON.parse(readFileSync(join(dir, file), "utf8")).written;
    expect(latestWritten).toBeGreaterThan(firstWritten);
    expect(await leftovers).toEqual([]);
    expect(listed()).toEqual(["live"]);
  });

  it("stops periodic rewrites and cancels pending leftover waits on stop()", async () => {
    ended("left");
    const ledger = new RuntimeLedger(dir);
    ledger.add(entry("own"));
    const pending = ledger.takeLeftovers();
    expect(vi.getTimerCount()).toBe(2); // rewrite timer + pause timer
    ledger.stop();
    expect(vi.getTimerCount()).toBe(0);
    expect(await pending).toEqual([]);
    expect(listed()).toEqual(["left", "own"]);
  });
});
