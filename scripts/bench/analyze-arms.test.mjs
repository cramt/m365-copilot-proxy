import { describe, expect, it } from "vitest";
import { mkdirSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { analyzeArm, conversations, discoverArms, frameFlags, select, stratifiedPermutation, turnsOf } from "./analyze-arms.mjs";

const rows = (task, ...turns) => turns.map((t, i) => ({ task: `${task}#${i + 1}`, turns: t }));

describe("analyze-arms", () => {
  it("finds a shift that holds within every task", () => {
    const xs = [...rows("fix-bug", 6, 5, 6, 5, 6), ...rows("multi", 8, 7, 8, 9, 8)];
    const ys = [...rows("fix-bug", 4, 3, 3, 4, 3), ...rows("multi", 5, 4, 5, 5, 4)];
    expect(stratifiedPermutation(xs, ys, { iters: 20_000 })).toBeLessThan(0.001);
  });

  it("doesn't credit a selection for running the short task more often", () => {
    // Same turns per task in both; only the mix differs.
    const xs = [...rows("short", 2, 2, 2), ...rows("long", 8, 8, 8, 8, 8, 8, 8)];
    const ys = [...rows("short", 2, 2, 2, 2, 2, 2, 2), ...rows("long", 8, 8, 8)];
    expect(stratifiedPermutation(xs, ys, { iters: 2_000 })).toBe(1);
  });

  it("is reproducible for a seed", () => {
    const xs = rows("t", 3, 4, 2, 5, 3, 3), ys = rows("t", 2, 3, 3, 2, 4, 2);
    expect(stratifiedPermutation(xs, ys, { seed: 7, iters: 5_000 })).toBe(stratifiedPermutation(xs, ys, { seed: 7, iters: 5_000 }));
  });

  it("counts a sandbox turn by its Code progress frame, whatever the model calls it", () => {
    const dir = mkdtempSync(join(tmpdir(), "frames-"));
    const progress = (text) => JSON.stringify({ type: 1, arguments: [{ messages: [{ text, author: "bot", messageType: "Progress", contentType: "Code" }] }] });
    const chat = JSON.stringify({ type: 1, arguments: [{ messages: [{ text: "```bash\nls\n```", author: "bot", contentOrigin: "DeepLeo" }] }] });
    writeFileSync(join(dir, "s46.ndjson"), [progress("Analysing"), chat].join("\n")); // Sonnet 4.6's code interpreter
    writeFileSync(join(dir, "g6s.ndjson"), [progress("Coding and executing"), chat].join("\n")); // GPT-6 Sol, Sonnet 5
    writeFileSync(join(dir, "plain.ndjson"), chat);
    const flags = frameFlags(dir);
    expect(flags.get("s46").sandbox).toBe(true);
    expect(flags.get("g6s").sandbox).toBe(true);
    expect(flags.get("plain").sandbox).toBe(false);
  });

  it("opens a conversation at each new full request, whatever the handler logs between mode= and cid=", () => {
    // The handler's lines as it writes them: a full request carries chars= and, sent in parts, parts=.
    const at = (s) => `[2026-12-14T08:03:${s}.000Z] [INFO]`;
    const log = [
      `${at(24)} [handler] Chat completion: model=gpt-6.3-astra, stream=false, messages=2, turn=0, mode=full, chars=1851, cid=aa01`,
      `${at(24)} [model] run: model=gpt-6.3-astra, agent=T_x.gpt.default, turn=0, sid=s1, cid=aa01`,
      `${at(42)} [handler] Chat completion: model=gpt-6.3-astra, stream=false, messages=4, new=2, turn=1, mode=delta, cid=aa01`,
      `${at(42)} [model] run: model=gpt-6.3-astra, agent=T_x.gpt.default, turn=1, sid=s1, cid=aa01`,
      `${at(54)} [handler] Chat completion: model=gpt-6.3-astra, stream=false, messages=2, turn=0, mode=full, chars=900000, parts=3, cid=bb02`,
      `${at(54)} [model] run: model=gpt-6.3-astra, agent=none, turn=0, sid=s2, cid=bb02`,
      `${at(58)} [handler] Chat completion: model=gpt-6.3-astra, stream=false, messages=4, new=2, turn=1, mode=delta, parts=2, cid=bb02`,
      `${at(58)} [model] run: model=gpt-6.3-astra, agent=none, turn=1, sid=s2, cid=bb02`,
    ].join("\n");
    const convs = conversations(log);
    expect(convs.map((c) => c.runs)).toEqual([[true, true], [false, false]]);
    expect(convs.map((c) => [...c.cids])).toEqual([["aa01"], ["bb02"]]);
  });

  it("keeps a full request that re-sends the task's whole history in the task's conversation", () => {
    // The handler logs why it re-sends, then the full request with the fresh conversation's cid.
    const at = (s) => `[2026-12-14T08:03:${s}.000Z] [INFO] [handler]`;
    const log = [
      `${at(10)} Chat completion: model=gpt-6.3-astra, stream=false, messages=2, turn=0, mode=full, chars=1851, cid=aa01`,
      `${at(20)} M365 lost this conversation's history last turn: replaying the whole history in a fresh conversation`,
      `${at(20)} Chat completion: model=gpt-6.3-astra, stream=false, messages=4, turn=0, mode=full, chars=2400, cid=bb02`,
      `${at(30)} Chat completion: model=gpt-6.3-astra, stream=false, messages=2, turn=0, mode=full, chars=412000, parts=4, cid=cc03`,
      `${at(40)} This conversation opened with 412000 chars, too long for M365 to keep (380000 wasn't kept): replaying the whole history in a fresh conversation`,
      `${at(40)} Chat completion: model=gpt-6.3-astra, stream=false, messages=4, turn=0, mode=full, chars=413200, parts=4, cid=dd04`,
      `${at(50)} Chat completion: model=claude-opus-5.5, stream=false, messages=2, turn=0, mode=full, chars=1795, cid=ee05`,
      `${at(55)} Conversation switches model claude-opus-5.5 → claude-opus-4.8: fresh conversation, full history`,
      `${at(55)} Chat completion: model=claude-opus-4.8, stream=false, messages=4, turn=0, mode=full, chars=2310, cid=ff06`,
      // A prompt that quotes the message is not a re-send.
      `[2026-12-14T08:03:55.000Z] [DEBUG] [handler] Formatted prompt: <tool_response tool="bash" command="grep -n &quot;Conversation switches model&quot; handler.ts">`,
      `${at(59)} Chat completion: model=claude-opus-4.8, stream=false, messages=2, turn=0, mode=full, chars=1795, cid=0a07`,
    ].join("\n");
    expect(conversations(log).map((c) => [...c.cids])).toEqual([["aa01", "bb02"], ["cc03", "dd04"], ["ee05", "ff06"], ["0a07"]]);
  });

  it("counts a throttled turn once, not once per log line", () => {
    // One throttled turn writes three lines: the session's Turn result and Turn <n> ended, and the handler's
    // Upstream Throttled.
    const at = (s) => `[2026-10-04T07:56:${s}.000Z] [INFO]`;
    const throttledTurn = (cid, s) => [
      `${at(s)} [handler] Chat completion: model=gpt-6, stream=false, messages=2, turn=0, mode=full, chars=1851, cid=${cid}`,
      `${at(s)} [model] run: model=gpt-6, agent=none, turn=0, sid=s1, cid=${cid}`,
      `${at(s)} [session] Turn result: Throttled (PerUserThrottled)`,
      `${at(s)} [session] Turn 0 ended: Throttled (PerUserThrottled), 0 chars`,
      `${at(s)} [handler] Upstream Throttled (PerUserThrottled) — 429, no retry`,
    ];
    const log = [...throttledTurn("aa01", "07"), ...throttledTurn("bb02", "50")].join("\n");
    expect(conversations(log).map((c) => c.throttled)).toEqual([1, 1]);
  });

  it("takes a Code-backend cid whole", () => {
    // On the Code backend the cid is `code-<uuid>`, and ` (code)` follows the model.
    const line = (cid) => `[2026-12-01T21:28:15.684Z] [INFO] [handler] Chat completion: model=claude-opus-5.5 (code), stream=true, messages=2, turn=0, mode=full, chars=6345, cid=${cid}`;
    const convs = conversations([line("code-0a"), line("code-0b")].join("\n"));
    expect(convs.map((c) => [...c.cids])).toEqual([["code-0a"], ["code-0b"]]);
  });

  it("counts Code retries and Cowork turns as agent-less and keeps the new session", () => {
    const log = [
      "[handler] Chat completion: model=opus (code), mode=full, chars=6345, cid=code-0a",
      '[aether] run: code model=opus-5.5 effort=max, turn=0, session=code-0a, text="…" (6345 chars)',
      "[aether] Agent runtime run failed: stream_closed",
      "[handler] Upstream InternalError — re-sending the whole request in a fresh conversation",
      '[aether] run: code model=opus-5.5 effort=max, turn=0, session=code-0b, text="…" (6345 chars)',
      "[handler] Chat completion: model=opus (cowork), mode=full, chars=400000, cid=cc03",
      '[aether] run: cowork model=opus-5.5, turn=0, session=cc03, text="…" (400000 chars)',
      "[aether] Agent runtime run failed: engine.v2_refusal (too long)",
    ].join("\n");
    const [code, cowork] = conversations(log);
    expect(code.runs).toEqual([false, false]);
    expect([...code.cids]).toEqual(["code-0a", "code-0b"]);
    expect(code.internalError).toBe(1);
    expect(cowork.runs).toEqual([false]);
    expect(cowork.internalError).toBe(0);
  });

  it("links a StreamHub turn's frame file through the cid in its subscribe frame", () => {
    const dir = mkdtempSync(join(tmpdir(), "arm-"));
    const cid = "0f3c2a1b-1111-4222-8333-944455556666";
    writeFileSync(join(dir, "manifest.tsv"), "label\tphase\tenv\tarm\tkind\nsh\tA\tM365_TRANSPORT=streamhub\tbaseline\tbench\n");
    writeFileSync(join(dir, "sh.json"), JSON.stringify({ rows: [{ task: "fix-bug", outcome: "GAVE_UP_PROSE", solved: false }] }));
    // No `WS send:` line, and the StreamHub request's log line is truncated before its requestId.
    writeFileSync(join(dir, "sh-debug.log"), [
      `[2026-11-20T13:58:08.438Z] [INFO] [handler] Chat completion: model=gpt-5.6-think-deeper, stream=true, messages=2, turn=0, mode=full, chars=7945, cid=${cid}`,
      `[2026-11-20T13:58:08.444Z] [INFO] [model] run: model=gpt-5.6-think-deeper, agent=none, turn=0, sid=s1, cid=${cid}, text=""`,
      `[2026-11-20T13:58:08.764Z] [DEBUG] [session] StreamHub chat_request sent: {"source":"officeweb","optionsSets":["cwc_code_interpreter"`,
    ].join("\n"));
    mkdirSync(join(dir, "sh-frames"));
    const topicId = `/conversations/${cid}`;
    writeFileSync(join(dir, "sh-frames", "r1.ndjson"), [
      { dir: "send", frame: { type: 6 } },
      { dir: "send", frame: { invocationId: "0", item: { type: "subscribe", topicId, action: "create" }, type: 2 } },
      { dir: "recv", frame: { type: 2, invocationId: "1", item: { type: "message_part", target: "update", argument: { messages: [{ text: "Coding and executing", contentType: "Code", messageType: "Progress" }] }, topicId } } },
    ].map((l) => JSON.stringify(l)).join("\n"));
    const [arm] = discoverArms(dir).map(analyzeArm);
    expect(arm.wire.sandbox).toBe(1);
    expect(arm.rows[0].wire.sandbox).toBe(1);
  });

  it("leaves a fallback's dead agent turn out of the count", () => {
    expect(turnsOf({ wire: { turns: 4, fallback: 1 } })).toBe(3);
    expect(turnsOf({})).toBeNull();
  });

  it("selects by arm, phase env and path", () => {
    const row = (path) => ({ task: "fix-bug#1", solved: true, invalid: null, path });
    const arms = [
      { arm: "pi=fix-bug", env: "M365_FORCE_AGENT=0 M365_FRAMING_VARIANT=relay", rows: [row("agent-less")] },
      { arm: "pi=fix-bug", env: "M365_FRAMING_VARIANT=relay_batch", rows: [row("agent"), row("agent-less")] },
      { arm: "relay", env: "", rows: [row("agent")] },
    ];
    expect(select(arms, "pi=fix-bug").length).toBe(3);
    expect(select(arms, "pi=fix-bug+M365_FRAMING_VARIANT=relay").length).toBe(1);
    expect(select(arms, "pi=fix-bug+M365_FRAMING_VARIANT=relay_batch@agent").length).toBe(1);
    expect(select(arms, "pi=fix-bug,relay+M365_FORCE_AGENT=0+M365_FRAMING_VARIANT=relay").length).toBe(1);
    expect(select(arms, "relay@agent").length).toBe(1);
  });
});
