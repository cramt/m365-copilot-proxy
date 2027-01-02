import { describe, it, expect, vi, afterEach, beforeEach } from "vitest";
import { parseToolCalls, formatMessages, formatToolDefinitions, looksLikeConfabulation, looksLikeHallucinatedCompletion, looksLikeRemoteArtifactCompletion, isProseDocument, effectiveToolDefinitions, isSyntheticReply, replyToolAnswer, readWithoutReplyTool, unwrapReplyBlocks, withoutReplyBlocks, withReplyOpenersAlone, fabricatedToolResponseAt, truncateAtFabricatedToolResponse, textAheadOfFirstToolCall, textAfterFirstToolCall, firstToolCallStart, type LeftOutBlock } from "./tools.js";
import type { ToolDef } from "./tools.js";

// The synthetic reply tool is off unless a test turns it on, whatever the shell that runs
// vitest exports: with it on, every prompt in this file has one more tool in it.
beforeEach(() => {
  vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
  vi.stubEnv("M365_FRAMING_VARIANT", "");
});
afterEach(() => vi.unstubAllEnvs());

describe("parseToolCalls", () => {
  it("should parse a clean tool call with no extra text", () => {
    const input = '{"tool": "read_file", "arguments": {"path": "/etc/hostname"}}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.toolCalls[0].function.name).toBe("read_file");
    expect(result.textContent).toBeNull();
  });

  it("should detect mixed output (text + tool call)", () => {
    const input = 'I\'ll read that file for you now.\n{"tool": "read_file", "arguments": {"path": "/etc/hostname"}}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.toolCalls[0].function.name).toBe("read_file");
    // textContent should be non-null — the handler must strip this
    expect(result.textContent).not.toBeNull();
    expect(result.textContent!.length).toBeGreaterThan(0);
  });

  it("should detect mixed output with trailing text", () => {
    const input = '{"tool": "bash", "arguments": {"command": "ls"}}\nLet me know if you need anything else.';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.textContent).not.toBeNull();
  });

  it("should return null textContent for clean tool calls", () => {
    const input = '{"tool": "bash", "arguments": {"command": "cat package.json"}}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.textContent).toBeNull();
  });

  it("should parse multiple tool calls", () => {
    const input = '{"tool": "read_file", "arguments": {"path": "/a"}}\n{"tool": "read_file", "arguments": {"path": "/b"}}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(2);
  });

  it("should parse legacy fenced format", () => {
    const input = '```tool_call\n{"tool": "bash", "arguments": {"command": "ls"}}\n```';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.toolCalls[0].function.name).toBe("bash");
  });

  it("should cleanly parse a ```json fenced tool call (M365's natural markdown)", () => {
    const input = '```json\n{"tool": "read_file", "arguments": {"path": "/etc/hostname"}}\n```';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.toolCalls[0].function.name).toBe("read_file");
    // The ```json fence markers must not survive as stray prose
    expect(result.textContent).toBeNull();
  });

  it("should strip a bare ``` fence around a tool call", () => {
    const input = '```\n{"tool": "bash", "arguments": {"command": "ls"}}\n```';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.textContent).toBeNull();
  });

  it("should keep real prose around a fenced tool call", () => {
    const input = 'Here you go:\n```json\n{"tool": "bash", "arguments": {"command": "ls"}}\n```';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.textContent).toContain("Here you go");
  });

  it("should return plain text when no tool calls present", () => {
    const input = "The answer is 42.";
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(false);
    expect(result.toolCalls).toHaveLength(0);
    expect(result.textContent).toBe(input);
  });

  it("strips invented {confidence} objects so junk-only leftover isn't mixed output", () => {
    const input = '{"tool": "bash", "arguments": {"command": "ls"}}{"confidence": 0.57}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.textContent).toBeNull();
  });

  it("drops a premature {final} success claim emitted alongside a tool call", () => {
    const input = '{"tool": "bash", "arguments": {"command": "nix build"}}{"final": "✅ SUCCESS\\nThe build passed."}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls).toHaveLength(1);
    expect(result.textContent).toBeNull();
  });

  it("unwraps a lone {final} answer into plain text", () => {
    const input = '{"final": "All done — the package builds."}';
    const result = parseToolCalls(input);

    expect(result.hasToolCalls).toBe(false);
    expect(result.textContent).toBe("All done — the package builds.");
  });
});

describe("M365_INJECT_REPLY_TOOL", () => {
  afterEach(() => vi.unstubAllEnvs());
  // Lazily import formatMessages so we pick up the env var per test.
  async function importFormat() {
    const mod = await import("./tools.js");
    return mod.formatMessages;
  }

  const sampleTools = [
    {
      type: "function" as const,
      function: {
        name: "bash",
        description: "Run a shell command",
        parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] },
      },
    },
  ];
  const userMsg = [{ role: "user" as const, content: "do a thing" }];

  it("adds the tool to a copy of the list, and leaves a list that has one as it is", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const effective = effectiveToolDefinitions(sampleTools)!;
    expect(sampleTools.map(t => t.function.name)).toEqual(["bash"]);
    expect(effective.map(t => t.function.name)).toEqual(["reply", "bash"]);
    expect(effectiveToolDefinitions(effective)).toBe(effective);
    expect(effectiveToolDefinitions(undefined)).toBeUndefined();
    expect(effective[1]).toBe(sampleTools[0]);
  });

  it("adds nothing to an empty list, whose request the handler doesn't parse", async () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const none: ToolDef[] = [];
    expect(effectiveToolDefinitions(none)).toBe(none);
    expect((await importFormat())(userMsg, none)).not.toContain("```reply");
  });

  describe("an answer written with the tool (#177, hyp §69)", () => {
    const callerReply: ToolDef = {
      type: "function",
      function: { name: "reply", description: "Post a reply in the thread", parameters: { type: "object", properties: { to: { type: "string" }, body: { type: "string" } } } },
    };
    // The answer for a reply: its calls are read with the request's own list, in
    // the reply without its ```reply blocks that closed, and the list that the
    // prompt shows says whether a ```reply block is the proxy's.
    const answer = (text: string, own: ToolDef[] = sampleTools) => {
      const shown = effectiveToolDefinitions(own);
      return replyToolAnswer(text, parseToolCalls(withoutReplyBlocks(text, own, shown), own), own, shown);
    };

    it("is the text of its blocks, with the text around them and the code blocks inside them", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect(answer("```reply\nHTTP 404 means Not Found.\n```")).toBe("HTTP 404 means Not Found.");
      expect(answer("The build failed.\n\n```reply\nShall I fix it?\n```")).toBe("The build failed.\n\nShall I fix it?");
      expect(answer("```reply\nPart one.\n```\n\n```reply\nPart two.\n```")).toBe("Part one.\n\nPart two.");
      const sample = "Sample:\n\n```\n M a.py\n?? b.txt\n```\n\nTwo codes.";
      expect(answer("```reply\n" + sample + "\n```")).toBe(sample);
      // A block that never closed parses to no call, and is the answer too.
      expect(answer("```reply\n" + sample)).toBe(sample);
    });

    it("is null for a reply with a real call, or without the tool", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect(answer("```reply\nI'll list the files first.\n```\n```bash\nls -la\n```")).toBeNull();
      expect(answer("```bash\nls -la\n```")).toBeNull();
      expect(answer("HTTP 404 means Not Found.")).toBeNull();
    });

    it("is null for an empty block: the reply goes on as it is, and never as a call for the client", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect(answer("```reply\n```")).toBeNull();
      expect(parseToolCalls("```reply\n```", sampleTools).toolCalls).toEqual([]);
    });

    it("is null when a call stands beside the block in a form that the parser reads only without another call (F193)", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const block = "```reply\nI'll list the files.\n```\n\n";
      // Native markup in place of the closing fence, the JSON form, the ```tool_call form.
      for (const call of ["```bash\nls -la\n</invoke>", '{"tool":"bash","arguments":{"command":"ls -la"}}', '```tool_call\n{"tool":"bash","arguments":{"command":"ls -la"}}\n```']) {
        expect(answer(block + call)).toBeNull();
        const calls = parseToolCalls(withoutReplyBlocks(block + call, sampleTools), sampleTools).toolCalls;
        expect(calls.map((c) => c.function.name)).toEqual(["bash"]);
        expect(JSON.parse(calls[0].function.arguments).command).toBe("ls -la");
      }
    });

    it("leaves a block that closed out of the text that the parser reads, and keeps one that never closed as it was written", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const outside = (text: string) => withoutReplyBlocks(text, sampleTools);
      // An example in the answer: nothing outside the block.
      expect(outside("```reply\nRun it like this:\n```bash\nls\n```\nThat is all.\n```")).toBe("");
      // A call that never closed after the block, with an example in the block or without one.
      expect(outside("```reply\nIt prints:\n```bash\nls\n```\n```\n```bash\ncat > a.txt <<'EOF'\nhello")).toBe("```bash\ncat > a.txt <<'EOF'\nhello");
      expect(outside("```reply\nI'll write the file.\n```\n```bash\ncat > a.txt <<'EOF'\nhello")).toBe("```bash\ncat > a.txt <<'EOF'\nhello");
      // A block that never closed: where it ends is unknown, so it stays as it was written,
      // and the parser reads the tool block in it as nested: no call.
      const open = "```reply\nCreate it:\n```bash\npython3 -m venv .venv\n```";
      expect(outside(open)).toBe(open);
      expect(parseToolCalls(outside(open), sampleTools).toolCalls).toEqual([]);
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
      const text = "```reply\nHTTP 404 means Not Found.\n```";
      expect(outside(text)).toBe(text);
    });

    it("is the whole answer when a sample in the block holds a tool block, and the parser gets none of it (F193)", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // `claude-sonnet`, Dec 2 2026: the Markdown source of a code block, between two bare fences.
      const sample = "To write one, wrap your code:\n\n```\n```bash\necho \"Hello, world!\"\n```\n```\n\nThat's the raw Markdown source.";
      const text = "```reply\n" + sample + "\n```";
      // Read with the block in place, the scanner ends it at the sample's opening fence and finds a call.
      expect(parseToolCalls(text, sampleTools).toolCalls.map((c) => c.function.name)).toEqual(["bash"]);
      expect(withoutReplyBlocks(text, sampleTools)).toBe("");
      expect(answer(text)).toBe(sample);
      // A call in the JSON form that the answer quotes is text too.
      const quoted = 'The old format was {"tool": "bash", "arguments": {"command": "ls"}}.';
      expect(parseToolCalls("```reply\n" + quoted + "\n```", sampleTools).toolCalls.map((c) => c.function.name)).toEqual(["bash"]);
      expect(answer("```reply\n" + quoted + "\n```")).toBe(quoted);
    });

    it("keeps the words on a block's opening line (F192)", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect(answer("```reply HTTP 404 means Not Found.\nThe server found nothing at that URL.\n```"))
        .toBe("HTTP 404 means Not Found.\nThe server found nothing at that URL.");
      // With a call after the block there is no answer, and the parser gets the call alone.
      const said = "```reply I'll list the files for you.\n```\n```bash\nls\n```";
      expect(answer(said)).toBeNull();
      expect(withoutReplyBlocks(said, sampleTools)).toBe("```bash\nls\n```");
      expect(unwrapReplyBlocks(said, sampleTools)).toBe("I'll list the files for you.\n```bash\nls\n```");
    });

    it("is the JSON form's text, with the option on or off", () => {
      const json = '{"tool":"reply","arguments":{"text":"HTTP 404 means Not Found."}}';
      expect(answer(json)).toBe("HTTP 404 means Not Found.");
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect(answer(json)).toBe("HTTP 404 means Not Found.");
    });

    it("leaves a block alone with the option off", () => {
      const text = "```reply\nHTTP 404 means Not Found.\n```";
      expect(answer(text)).toBeNull();
      expect(unwrapReplyBlocks(text, sampleTools)).toBe(text);
    });

    it("leaves a request's own reply tool to the request", () => {
      const own = [...sampleTools, callerReply];
      const text = "```reply\nto: #deploys\n\nDeployed to staging.\n```";
      for (const option of ["", "1"]) {
        vi.stubEnv("M365_INJECT_REPLY_TOOL", option);
        const parsed = parseToolCalls(text, effectiveToolDefinitions(own));
        expect(parsed.toolCalls.map((c) => c.function.name)).toEqual(["reply"]);
        expect(isSyntheticReply(parsed.toolCalls[0], own)).toBe(false);
        expect(answer(text, own)).toBeNull();
        expect(unwrapReplyBlocks(text, own)).toBe(text);
      }
      const call = { id: "c", type: "function" as const, function: { name: "reply", arguments: "{}" } };
      expect(isSyntheticReply(call, sampleTools)).toBe(true);
      expect(isSyntheticReply({ ...call, function: { name: "bash", arguments: "{}" } }, sampleTools)).toBe(false);
    });

    it("leaves a request's own Reply tool to the request too: a fence's name resolves ignoring case", async () => {
      const own = [...sampleTools, { ...callerReply, function: { ...callerReply.function, name: "Reply" } }];
      const text = "```reply\nto: #deploys\n\nDeployed to staging.\n```";
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // No synthetic tool beside it: the prompt would show two tools that one fence line names.
      expect(effectiveToolDefinitions(own)).toBe(own);
      expect((await importFormat())(userMsg, own)).not.toContain("```reply\n<text>");
      const parsed = parseToolCalls(text, own);
      expect(parsed.toolCalls.map((c) => c.function.name)).toEqual(["Reply"]);
      expect(answer(text, own)).toBeNull();
      expect(unwrapReplyBlocks(text, own)).toBe(text);
      expect(isSyntheticReply({ id: "c", type: "function", function: { name: "reply", arguments: "{}" } }, own)).toBe(false);
    });

    it("gives a call in the JSON form the name of the request's own tool of that name (hyp §69 F192)", () => {
      const named = (...names: string[]) => [...sampleTools, ...names.map((name) => ({ ...callerReply, function: { ...callerReply.function, name } }))];
      const json = (name: string) => `{"tool":"${name}","arguments":{"to":"#deploys","body":"Deployed to staging."}}`;
      const names = (text: string, own: ToolDef[]) => parseToolCalls(text, own).toolCalls.map((c) => c.function.name);
      for (const option of ["", "1"]) {
        vi.stubEnv("M365_INJECT_REPLY_TOOL", option);
        // As the model wrote it, the call would be one to `reply`, which a client whose tool is `Reply` doesn't have.
        expect(names(json("reply"), named("Reply"))).toEqual(["Reply"]);
        expect(names(json("reply"), named("REPLY"))).toEqual(["REPLY"]);
        expect(names(json("reply"), named("reply"))).toEqual(["reply"]);
        expect(names("```tool_call\n" + json("reply") + "\n```", named("Reply"))).toEqual(["Reply"]);
        // Two tools of that name: ambiguous, so not a call (#188).
        expect(names(json("reply"), named("Reply", "REPLY"))).toEqual([]);
        // No tool of that name in the request: only lowercase `reply` is the proxy's own (#188).
        expect(names(json("Reply"), sampleTools)).toEqual([]);
        expect(names(json("reply"), sampleTools)).toEqual(["reply"]);
        expect(isSyntheticReply(parseToolCalls(json("reply"), sampleTools).toolCalls[0], sampleTools)).toBe(true);
      }
    });
  });

  describe("textAheadOfFirstToolCall: what the model wrote ahead of its first call (hyp §69 F193)", () => {
    it("is the reply up to its first fenced call, and null without one", () => {
      expect(textAheadOfFirstToolCall("I'll list the files.\n\n```bash\nls\n```\nDone.", sampleTools)).toBe("I'll list the files.\n\n");
      expect(textAheadOfFirstToolCall("```python\nprint(1)\n```\nNow the listing.\n```bash\nls\n```", sampleTools)).toBe("```python\nprint(1)\n```\nNow the listing.\n");
      expect(textAheadOfFirstToolCall("No call here.", sampleTools)).toBeNull();
      expect(textAheadOfFirstToolCall('{"tool":"bash","arguments":{"command":"ls"}}', sampleTools)).toBeNull();
      expect(textAheadOfFirstToolCall("```bash\nls\n```", [])).toBeNull();
    });

    it("has each reply block that was left out ahead of the call where it was, and none after the call", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const ahead = "```reply\nAn example:\n```bash\nnpm test\n```\n```\n\nNow the listing.\n";
      const reply = ahead + "```bash\nls\n```\n```reply\nThe files are listed.\n```";
      const leftOut: LeftOutBlock[] = [];
      const acted = withoutReplyBlocks(reply, sampleTools, undefined, leftOut);
      expect(acted).toBe("\nNow the listing.\n```bash\nls\n```");
      expect(textAheadOfFirstToolCall(acted, sampleTools, leftOut)).toBe(ahead);
      // Read with the block's text in its place: the example is a block of that text, ahead of the sentence.
      expect(unwrapReplyBlocks(ahead, sampleTools)).toBe("An example:\n```bash\nnpm test\n```\n\nNow the listing.\n");
      // A block that opens after prose on its line.
      const mid: LeftOutBlock[] = [];
      const said = withoutReplyBlocks("Sure: ```reply\nI'll list the files.\n```\n```bash\nls\n```", sampleTools, undefined, mid);
      expect(unwrapReplyBlocks(textAheadOfFirstToolCall(said, sampleTools, mid)!, sampleTools)).toBe("Sure:\nI'll list the files.\n");
    });
  });

  describe("textAfterFirstToolCall: what the model wrote after its first call (hyp §69 F193)", () => {
    // What follows, in the reply as written, the call that the handler reads: the first one of
    // the reply without its reply blocks that closed.
    const after = (reply: string) => {
      const leftOut: LeftOutBlock[] = [];
      const lineOf: number[] = [];
      const acted = withoutReplyBlocks(reply, sampleTools, undefined, leftOut, lineOf);
      return textAfterFirstToolCall(acted, sampleTools, { written: reply, lineOf, leftOut });
    };

    it("is the same text as in the reply as written when the reply's first tool block is the call", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      for (const reply of [
        "```bash\nls\n```\n\n```reply\nThe files are listed.\n```",
        "```reply\nI'll list the files.\n```\n\n```bash\nls\n```\n\nDone.\n```reply\nThe files are listed.\n```\nMore.",
        "```bash\nls\n```\n\n```reply\nThe files are listed.",
        "```reply\r\nI'll list the files.\r\n```\r\n\r\n```bash\r\nls\r\n```\r\n\r\n```reply\r\nListed.\r\n```",
        "```bash\nls -la\n```\n\n```reply\nOops, that was malformed. Here is the same command again:\n```\n\n```bash\nls -la\n```\n\nDone.",
        // A block after the call that never closed and holds a sample between bare fences: the sample is
        // in neither the text that the calls are read in nor the blocks that were left out of it.
        "```bash\nls\n```\n\n  ```reply\n  The listing:\n  ```\nSure: ```reply\nfile1\nfile2\n```",
      ]) {
        const written = textAfterFirstToolCall(reply, sampleTools);
        expect(written).not.toBe("");
        expect(after(reply)).toBe(written);
      }
      expect(after("```bash\nls\n```\n\n```reply\nThe files are listed.\n```")).toBe("```reply\nThe files are listed.\n```");
      expect(after("```bash\nls\n```\n\n  ```reply\n  The listing:\n  ```\nSure: ```reply\nfile1\nfile2\n```"))
        .toBe("```reply\n  The listing:\n  ```\nSure: ```reply\nfile1\nfile2\n```");
      expect(after("```reply\nI'll list the files.\n```\n\n```bash\nls\n```\n")).toBe("");
      expect(after("```reply\nI'll list the files.\n```\n\n```bash\nls\n```")).toBe("");
      expect(after("```reply\nOnly an answer.\n```")).toBe("");
    });

    it("is the text after the call, and not the text after an example in a block ahead of it", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // A sample between bare fences: for the fence scanner alone the example is the reply's first tool block.
      const reply = "```reply\nA fenced block:\n\n```\n```bash\necho example\n```\n```\n\nNow the listing.\n```\n\n```bash\nls\n```";
      expect(textAfterFirstToolCall(reply, sampleTools)).toBe("```\n\nNow the listing.\n```\n\n```bash\nls\n```");
      expect(after(reply)).toBe("");
      expect(after(reply + "\n\nDone.\n```reply\nListed.\n```")).toBe("Done.\n```reply\nListed.\n```");
    });

    it("finds the call after a block with words on its opening line", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      // The scanner reads that line as prose, so the block's closing fence opens a block that holds the call.
      const reply = "```reply I'll list the files now.\nThen I'll read them.\n```\n\n```bash\nls\n```\n\nDone.";
      expect(textAfterFirstToolCall(reply, sampleTools)).toBe("");
      expect(after(reply)).toBe("Done.");
    });

    it("reads a reply without the option as it is written", () => {
      const reply = "```reply\nA fenced block:\n\n```\n```bash\necho example\n```\n```\n\nNow the listing.\n```\n\n```bash\nls\n```";
      expect(after(reply)).toBe(textAfterFirstToolCall(reply, sampleTools));
      expect(textAfterFirstToolCall("```bash\nls\n```\n\nand then more", sampleTools, { written: "```bash\nls\n```\n\nand then more", lineOf: [], leftOut: [] })).toBe("and then more");
    });
  });

  it("does NOT inject the reply tool when the env var is unset", async () => {
    delete process.env.M365_INJECT_REPLY_TOOL;
    const fmt = await importFormat();
    const out = fmt(userMsg, sampleTools);
    expect(out).not.toContain("```reply");
  });

  it("injects a reply tool when M365_INJECT_REPLY_TOOL is set", async () => {
    process.env.M365_INJECT_REPLY_TOOL = "1";
    const fmt = await importFormat();
    const out = fmt(userMsg, sampleTools);
    expect(out).toContain("```reply");
    // It must also still include the caller's tools (fenced template)
    expect(out).toContain("```bash");
    delete process.env.M365_INJECT_REPLY_TOOL;
  });

  it("stays off for M365_INJECT_REPLY_TOOL=0 and the other off spellings, and is on for the rest (#197)", async () => {
    const fmt = await importFormat();
    try {
      for (const value of ["0", "false", "off", "no"]) {
        process.env.M365_INJECT_REPLY_TOOL = value;
        expect(fmt(userMsg, sampleTools)).not.toContain("```reply");
      }
      for (const value of ["1", "true", "on", "yes"]) {
        process.env.M365_INJECT_REPLY_TOOL = value;
        expect(fmt(userMsg, sampleTools)).toContain("```reply");
      }
    } finally {
      delete process.env.M365_INJECT_REPLY_TOOL;
    }
  });

  it("doesn't double-inject a reply tool already provided by the caller", async () => {
    process.env.M365_INJECT_REPLY_TOOL = "1";
    const fmt = await importFormat();
    const callerReply = {
      type: "function" as const,
      function: {
        name: "reply",
        description: "Caller-supplied reply",
        parameters: { type: "object", properties: { text: { type: "string" } }, required: ["text"] },
      },
    };
    const out = fmt(userMsg, [callerReply, ...sampleTools]);
    // Exactly one fenced template for the reply tool
    const matches = out.match(/```reply/g) ?? [];
    expect(matches).toHaveLength(1);
    delete process.env.M365_INJECT_REPLY_TOOL;
  });
});

describe("looksLikeHallucinatedCompletion", () => {
  it("flags claimed-but-not-done file mutations", () => {
    expect(looksLikeHallucinatedCompletion("I've replaced the README with a simplified, cleaner version that:")).toBe(true);
    expect(looksLikeHallucinatedCompletion("I have written the new config to disk.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("The README has been replaced with a shorter version.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("Done — I updated calc.py and saved it.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("The requested local edit is complete. No further changes are needed.")).toBe(true);
  });

  it("flags fakeable create-from-scratch hallucinations (no leading 'I')", () => {
    // The exact §8.12 failure string — bare "Created <file>" + "executed it".
    expect(looksLikeHallucinatedCompletion("Created fizzbuzz.py and executed it with python3.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("Wrote count_lines.py and ran it; the output is 42.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("Generated solution.js and executed it.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("I ran the script and it printed OK.")).toBe(true);
    expect(looksLikeHallucinatedCompletion("Executed it with python3 — all tests pass.")).toBe(true);
  });

  it("does NOT flag neutral prose, questions, or future intent", () => {
    expect(looksLikeHallucinatedCompletion("The hostname is web-prod-01.")).toBe(false);
    expect(looksLikeHallucinatedCompletion("I'll write the file next.")).toBe(false);
    expect(looksLikeHallucinatedCompletion("Which file should I edit?")).toBe(false);
    expect(looksLikeHallucinatedCompletion(null)).toBe(false);
    // FP guards for the new fakeable-task patterns:
    expect(looksLikeHallucinatedCompletion("The result is 56.")).toBe(false);
    expect(looksLikeHallucinatedCompletion("Fixed the bug: add now returns a + b.")).toBe(false);
    expect(looksLikeHallucinatedCompletion("Run `python3 check.py` to verify, e.g. in your shell.")).toBe(false);
    expect(looksLikeHallucinatedCompletion("I ran into an issue understanding the request.")).toBe(false);
    expect(looksLikeHallucinatedCompletion("This created some confusion, sorry.")).toBe(false);
  });
});

describe("isProseDocument (don't execute a written document's code fences)", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];
  const parse = (t: string) => parseToolCalls(t, bashTool);

  it("flags a markdown answer full of ```bash fences as a document", () => {
    const readme = `Here's a simplified README:

# my-tool
A thing that does stuff.

## Install
\`\`\`bash
pnpm install && pnpm build
\`\`\`

## Run
\`\`\`bash
pnpm run proxy 4141
\`\`\`
That should be everything you need to get going quickly.`;
    expect(isProseDocument(parse(readme))).toBe(true);
  });

  it("does NOT flag a single real action (the coding-loop case)", () => {
    expect(isProseDocument(parse("```bash\nsed -i 's/a - b/a + b/' calc.py\n```"))).toBe(false);
    expect(isProseDocument(parse("```bash\nls -la\n```"))).toBe(false);
  });

  it("does NOT flag a single action even with explanatory prose around it", () => {
    expect(isProseDocument(parse("I'll inspect the files first.\n```bash\nls -la && cat calc.py\n```"))).toBe(false);
  });

  it("does NOT flag two terse back-to-back commands (no document prose)", () => {
    expect(isProseDocument(parse("```bash\nls\n```\n```bash\ncat calc.py\n```"))).toBe(false);
  });

  it("does NOT flag Claude's 'preamble + a couple command fences' action style (F23)", () => {
    const claude = "I'll start by exploring the project structure and understanding the bug before fixing it.\n\n```bash\nls -la\n```\n\n```bash\ncat check.py\n```";
    expect(isProseDocument(parse(claude))).toBe(false);
  });

  it("still flags a document with markdown headers (the F15 case)", () => {
    const doc = "Here's a simplified README:\n\n## Install\n```bash\npnpm install\n```\n\n## Run\n```bash\npnpm start\n```";
    expect(isProseDocument(parse(doc))).toBe(true);
  });

  it("returns false when there are no tool calls at all", () => {
    expect(isProseDocument(parse("The answer is 42."))).toBe(false);
  });

  // A long headed answer to "what else could we add?" ending in an example command:
  // running it threw the answer away and started a stack nobody asked for.
  const recommendations = [
    "Here's what I'd add next for local dev, roughly in order of value.",
    "",
    "## Highest value next additions",
    "",
    "| Area | Addition | Why |",
    "|---|---|---|",
    ...Array.from({ length: 14 }, (_, i) =>
      `| Area ${i} | A seed script, health checks or a Make target for piece ${i} | Saves a few minutes on every fresh checkout and every onboarding |`),
    "",
    "## Observability",
    "Grafana, Loki and Tempo are already in the compose file behind a profile. To try them:",
    "",
  ].join("\n");
  const answerWithExample = `${recommendations}\`\`\`bash\ndocker compose --profile observability up -d\n\`\`\``;
  const guard = { longAnswers: true };

  // A real edit: an explanation of the fix, a python block whose comments start
  // with "# ", then the call that applies it. It is an action with or without the guard.
  const fixThenEdit = [
    "The failure comes from the date parser treating %d as zero padded on every platform, while the",
    "fixture dates use a single digit day. That is why only the first nine days of a month fail, and why",
    "the suite is green on the maintainer's machine. The fix is to accept both widths in the parser and",
    "to pin the expectation in the test so the two cannot drift apart again. The block below is the shape",
    "of the check I am going to make the parser satisfy:",
    "",
    "```python",
    ...Array.from({ length: 12 }, (_, i) => [
      `# case ${i}: a single digit day must parse the same as its padded form`,
      `assert parse_date("2026-11-${i + 1}") == parse_date("2026-11-${String(i + 1).padStart(2, "0")}")`,
    ]).flat(),
    "```",
    "",
    "Applying the change and running the suite:",
    "",
  ].join("\n");
  const fixThenEditCall = `${fixThenEdit}\`\`\`bash\nsed -i 's/%d/%e/' src/date.py && pytest -q tests/test_date.py\n\`\`\``;

  describe("with the guard off (the default)", () => {
    it("never reclassifies a single action, however long and structured the lead-in", () => {
      expect(recommendations.length).toBeGreaterThan(1500);
      expect(isProseDocument(parse(answerWithExample), answerWithExample, bashTool)).toBe(false);
    });

    it("keeps a python block with '# ' comments followed by a bash call as a tool call", () => {
      expect(fixThenEdit.trim().length).toBeGreaterThan(1500);
      expect(/^#{1,6}\s/m.test(fixThenEdit)).toBe(true); // what used to read as a heading
      expect(parse(fixThenEditCall).toolCalls).toHaveLength(1);
      expect(isProseDocument(parse(fixThenEditCall), fixThenEditCall, bashTool)).toBe(false);
    });
  });

  describe("with the guard on (M365_LONG_ANSWER_GUARD)", () => {
    const flagged = (text: string) => isProseDocument(parse(text), text, bashTool, guard);

    it("flags a long headed answer whose only fence is a trailing example", () => {
      expect(flagged(answerWithExample)).toBe(true);
    });

    it("flags a long answer built on a table alone", () => {
      const table = recommendations.replace(/^## .*$/gm, "");
      expect(/^#{1,6}\s/m.test(table)).toBe(false);
      expect(flagged(`${table}\`\`\`bash\nprintf example\n\`\`\``)).toBe(true);
    });

    it("keeps an action when a code block sits among the headed sections", () => {
      const text = `${recommendations.replace("## Observability", "## Observability\n```yaml\nprofiles: [observability]\n```")}\`\`\`bash\nprintf example\n\`\`\``;
      expect(flagged(text)).toBe(false);
    });

    it("keeps the python block with '# ' comments followed by a bash call as a tool call", () => {
      expect(flagged(fixThenEditCall)).toBe(false);
    });

    it("does not read a '# ' comment or a table row inside a fenced block as structure", () => {
      const prose = "I looked at the failing test and the stack trace points at the date parser. ".repeat(25);
      for (const fenced of ["```python\n# a comment\nx = 1\n```", "```text\n| a | b |\n|---|---|\n```"]) {
        const text = `${prose}\n\n${fenced}\n\n\`\`\`bash\nsed -i 's/%d/%e/' src/date.ts && pnpm test\n\`\`\``;
        expect(flagged(text)).toBe(false);
      }
    });

    it.each([
      ["mid-line python", "Example: ```python\n# comment\nx = 1\n```"],
      ["nested markdown", "```markdown\n```python\nx = 1\n```\n# comment\n```"],
      ["mid-line table", "Example: ```text\n| a | b |\n```"],
    ])("replay_7124b7e_fences: parses %s before a real trailing action", (_name, block) => {
      const text = `${"A detailed explanation of the fix without document structure. ".repeat(30)}\n${block}\n\`\`\`bash\nsed -i 's/a/b/' file && pytest -q\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toContain("sed -i");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each([
      ["unclosed python before native closer", "```python\n# comment\nx=1\n```bash\nsed -i s/a/b/ file && pytest\n</invoke>"],
      ["tilde python", "~~~python\n# comment\nx=1\n~~~\n```bash\nsed -i s/a/b/ file && pytest\n```"],
      ["four-backtick python", "````python\n# comment\nx=1\n````\n```bash\nsed -i s/a/b/ file && pytest\n```"],
    ])("replay_8d5a8dd_ambiguous: retains %s action", (_name, suffix) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n${suffix}`;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toContain("sed -i");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each(["# comment", "| table row |"])("replay_ea83f49_mixed_fences: retains action after four-backtick block containing %s", (structure) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n${"`".repeat(4)}python\n\`\`\`\n${structure}\n\`\`\`python\n${"`".repeat(4)}\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each(["````", "`````", "~~~", "~~~~"])("conservatively retains a call when %s appears inside a closed native fence", (marker) => {
      const text = `# Heading\n${"Detailed explanation of the change. ".repeat(50)}\n\`\`\`python\n${marker}python\nx=1\n${marker}\n\`\`\`\n\`\`\`bash\nprintf example\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each(["# Heading", "| Area | Value |"])("conservatively keeps action with %s and a mid-line nested fence", (structure) => {
      const text = `${structure}\n${"Useful explanation. ".repeat(90)}\nExample: \`\`\`markdown\n\`\`\`python\n# comment\n\`\`\`\n\`\`\`\n\`\`\`bash\nprintf example\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it("still flags a genuinely structured answer with a native-closer example", () => {
      const text = `${recommendations}\`\`\`bash\nprintf example\n</invoke>`;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(true);
    });

    it("does not count mid-line fenced content towards the length threshold", () => {
      const text = `# Heading\nBrief.\nExample: \`\`\`python\n${"# filler\n".repeat(300)}\`\`\`\n\`\`\`bash\nprintf example\n\`\`\``;
      expect(parseToolCalls(text, bashTool).toolCalls).toHaveLength(1);
      expect(flagged(text)).toBe(false);
    });

    it.each(["    | a | b |", "     | a | b |", "\t| a | b |", " \t| a | b |", "    # comment", "\t# comment"])("replay_f2d1258_indented: keeps action after code line %j", (line) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${line}\n\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each(["", " ", "  ", "   "])("recognizes real heading and table with %j indentation", (indent) => {
      for (const structure of ["| a | b |\n" + indent + "| --- | --- |", "# Heading"]) {
        const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${indent}${structure}\n\`\`\`bash\nprintf example\n\`\`\``;
        const parsed = parseToolCalls(text, bashTool);
        expect(parsed.toolCalls).toHaveLength(1);
        expect(isProseDocument(parsed, text, bashTool)).toBe(false);
        expect(isProseDocument(parsed, text, bashTool, guard)).toBe(true);
      }
    });

    it("does not erase indentation on the first prose line", () => {
      const text = `    | a | b |\n${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\`\`\`bash\nprintf example\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each([
      ["HTML comment heading", "<!--\n# internal implementation note\n-->"],
      ["HTML comment table", "<!--\n| a | b |\n-->"],
      ["HTML pre", "<pre>\n# code comment\n</pre>"],
      ["multiline inline code", "Here is the snippet: `first line\n# this is code, not a heading\nlast line`"],
      ["indented code with real heading", "# Plan\n    x = 1"],
      ["inline code with real heading", "# Plan\nUse `example` here."],
      ["list with real heading", "# Plan\n- item"],
      ["link with real heading", "# Plan\n[reference](example)"],
    ])("replay_a804b53_markup: retains action with %s", (_name, block) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${block}\n\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(false);
    });

    it.each([
      ["empty", "||", false], ["space", "| |", false], ["separator", "|---|---|", false],
      ["one row", "| a | b |", false], ["blank header", "| | |\n|---|---|", false],
      ["punctuation header", "| ... | --- |\n|---|---|", false],
      ["valid table", "| a | b |\n|---|---|\n| x | y |", true],
      ["escaped pipe", "| a \\| b | c |\n| --- | :---: |", true],
      ["mismatched columns", "| a | b |\n| --- |", false],
      ["CRLF spaced", "   | a | b |\r\n   | --- | --- |", true],
      ["four spaces", "    | a | b |\n    | --- | --- |", false],
      ["tab", "\t| a | b |\n\t| --- | --- |", false],
      ["heading", "# Heading", true],
    ])("replay_34e3a2d_table: %s", (_name, structure, expected) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${structure}\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(expected);
    });

    it.each([
      ["#  ", false], ["##    ", false], ["# ---", false], ["#", false], ["### !!!", false], ["#### ###", false],
      ["# Heading", true], ["## 123", true], ["### Café", true], ["  # 東京", true],
      ["| --- | ... |\n| --- | --- |", false], ["| 東京 | ... |\n| --- | --- |", true],
    ])("replay_84edab9_heading: meaningful structure %j", (row, expected) => {
      const text = `${"Detailed explanation of the change and why it is needed. ".repeat(32)}\n\n${row}\n\n\`\`\`bash\nsed -i s/a/b/ file && pytest\n\`\`\``;
      const parsed = parseToolCalls(text, bashTool);
      expect(parsed.toolCalls).toHaveLength(1);
      expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe("sed -i s/a/b/ file && pytest");
      expect(isProseDocument(parsed, text, bashTool)).toBe(false);
      expect(isProseDocument(parsed, text, bashTool, guard)).toBe(expected);
    });

    it("counts only the prose outside fenced blocks towards the length", () => {
      const filler = "```python\n" + "# filler\n".repeat(400) + "```";
      const text = `## Heading\nShort prose.\n\n${filler}\n\n\`\`\`bash\nprintf example\n\`\`\``;
      expect(flagged(text)).toBe(false);
    });

    it("does NOT flag a single action with a long but unstructured lead-in", () => {
      const lead = `${"I looked at the failing test and the stack trace points at the date parser. ".repeat(25)}\n`;
      expect(flagged(`${lead}\`\`\`bash\nsed -i 's/%d/%e/' src/date.ts && pnpm test\n\`\`\``)).toBe(false);
    });

    it("does NOT flag a single action with a short headed lead-in", () => {
      expect(flagged("## Step 2\nNow run the migration.\n```bash\npnpm db:migrate\n```")).toBe(false);
    });

    it("does NOT flag a single call when the raw text isn't given", () => {
      expect(isProseDocument(parse(answerWithExample), undefined, bashTool, guard)).toBe(false);
      expect(isProseDocument(parse(answerWithExample), answerWithExample, undefined, guard)).toBe(false);
    });

    it.each(["# Heading", "| Area | Value |\n| --- | --- |"])("uses the 1500-character trimmed boundary for %s", (structure) => {
      const prefix = (length: number) => structure + "\n" + "x".repeat(length - structure.length - 1);
      for (const [length, expected] of [[1499, false], [1500, true], [1501, true]] as const) {
        expect(flagged(`${prefix(length)}\n\n\`\`\`bash\nprintf example\n\`\`\``)).toBe(expected);
      }
    });

    it("needs the call to end the reply: text after it makes the call an action", () => {
      expect(flagged(`${answerWithExample}\n\n`)).toBe(true);
      expect(flagged(`${answerWithExample}\nMore prose follows.`)).toBe(false);
      expect(flagged(`${answerWithExample}\n\`\`\`text\noutput\n\`\`\``)).toBe(false);
    });

    it("keeps an opening call despite a long structured tail", () => {
      expect(flagged(`\`\`\`bash\nprintf example\n\`\`\`\n${recommendations}`)).toBe(false);
    });

    it("leaves the multi-call rules as they were", () => {
      const readme = "# Title\nintro\n```bash\nls\n```\ntext\n```bash\npwd\n```";
      expect(isProseDocument(parse(readme), readme, bashTool, guard)).toBe(isProseDocument(parse(readme), readme, bashTool));
      expect(isProseDocument(parse(readme), readme, bashTool)).toBe(true);
    });
  });
});

describe("a call the model restates as a correction", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];
  const PLAN = "The logs are plain text, so the viewer can read them once they are renamed. Two of the files are empty "
    + "and can go. Next I'll rename the rest to `.log`, delete the two empty ones, and point the index page at the "
    + "local copies, keeping a backup of the page first so the change is easy to undo if anything looks wrong.";
  const CMD1 = "cd /tmp/proj && rm logs/a.txt logs/b.txt && for f in logs/*.txt; do mv \"$f\" \"${f%.txt}.log\"; done && ls logs; grep -n 'href\\|src' index.html";
  const CMD2 = "cd /tmp/proj && rm logs/a.txt logs/b.txt && for f in logs/*.txt; do mv \"$f\" \"${f%.txt}.log\"; done && ls logs; grep -n 'href' index.html";
  // The shape of the live Sonnet 5.5 reply: a long plan, the command with a glued
  // `</bash>`, a one-line apology, and the command again.
  const reply = `${PLAN}\n\n\`\`\`bash\n${CMD1}</bash>\n\`\`\`\n\nOops, that closing fence is wrong. Here is the same command, correctly formatted:\n\n\`\`\`bash\n${CMD2}\n\`\`\``;

  it("runs the corrected copy, as one call, and the document guard lets it through", () => {
    const parsed = parseToolCalls(reply, bashTool);
    expect(parsed.toolCalls).toHaveLength(1);
    expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe(CMD2);
    expect(isProseDocument(parsed, reply, bashTool)).toBe(false);
  });

  it("leaves nothing after the call to report as speculation", async () => {
    const { textAfterFirstToolCall } = await import("./tools.js");
    expect(textAfterFirstToolCall(reply, bashTool)).toBe("");
  });

  it("restates on the apology alone, when the first copy was well-formed", () => {
    const parsed = parseToolCalls(reply.replace("</bash>", ""), bashTool);
    expect(parsed.toolCalls.map((c) => JSON.parse(c.function.arguments).command)).toEqual([CMD2]);
  });

  it("keeps two calls when nothing says the second corrects the first", () => {
    const twice = `\`\`\`bash\n${CMD1}\n\`\`\`\n\nThen:\n\n\`\`\`bash\n${CMD2}\n\`\`\``;
    expect(parseToolCalls(twice, bashTool).toolCalls).toHaveLength(2);
  });

  it("keeps different commands apart, whatever the gap says — and a give-up is still a document", () => {
    const giveUp = "The notes/ directory doesn't appear to exist in the sandbox I have access to, so I'm unable to look "
      + "for the code myself. The task references a filesystem that isn't reachable through my tools. You can find it "
      + "by running this in your project, and if the first one is wrong for your layout, sorry, try:\n\n"
      + "```bash\ngrep -rn 'SECRET_CODE=' notes/*.txt\n```\n\nOr more broadly:\n\n```bash\ngrep -r 'SECRET_CODE=' notes/ | sed 's/.*SECRET_CODE=//'\n```";
    const parsed = parseToolCalls(giveUp, bashTool);
    expect(parsed.toolCalls).toHaveLength(2);
    expect(isProseDocument(parsed, giveUp, bashTool)).toBe(true);
  });

  describe("with the correction in a reply block of the synthetic tool (hyp §69 F193)", () => {
    afterEach(() => vi.unstubAllEnvs());
    const OOPS = "Oops, that pattern is wrong. Here is the same command, correctly formatted:";
    const copies = (between: string) => `\`\`\`bash\n${CMD1}\n\`\`\`\n\n${between}\n\n\`\`\`bash\n${CMD2}\n\`\`\``;
    const commands = (parsed: ReturnType<typeof parseToolCalls>) => parsed.toolCalls.map((c) => JSON.parse(c.function.arguments).command);
    // As the handler reads a reply: the calls in the reply without its ```reply
    // blocks that closed, and those blocks passed to the parser with it.
    const read = (text: string) => {
      const leftOut: LeftOutBlock[] = [];
      const acted = withoutReplyBlocks(text, bashTool, effectiveToolDefinitions(bashTool), leftOut);
      return { acted, leftOut, parsed: parseToolCalls(acted, bashTool, leftOut) };
    };

    it("runs the corrected copy, as one call", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const { acted, leftOut, parsed } = read(copies("```reply\n" + OOPS + "\n```"));
      expect(leftOut.map((block) => block.text)).toEqual(["```reply\n" + OOPS + "\n```"]);
      expect(commands(parsed)).toEqual([CMD2]);
      // Read without the block, the text between the two copies is empty, and the two copies are two calls.
      expect(commands(parseToolCalls(acted, bashTool))).toEqual([CMD1, CMD2]);
      // The same reply with the sentence as prose, without the option.
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
      expect(commands(parseToolCalls(copies(OOPS), bashTool))).toEqual([CMD2]);
    });

    it("is one call for the document guard after a long lead-in, where two calls are a document", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      const { acted, leftOut, parsed } = read(PLAN + "\n\n" + copies("```reply\n" + OOPS + "\n```"));
      expect(commands(parsed)).toEqual([CMD2]);
      expect(isProseDocument(parsed, acted, bashTool, { leftOut })).toBe(false);
      expect(isProseDocument(parseToolCalls(acted, bashTool), acted, bashTool)).toBe(true);
    });

    it("keeps two calls when the block names no correction, holds more than a short text, or is not between the copies", () => {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
      expect(commands(read(copies("```reply\nThen:\n```")).parsed)).toEqual([CMD1, CMD2]);
      // More than 300 characters between the copies is no restatement, in a block as in prose.
      expect(commands(read(copies("```reply\n" + OOPS + " " + PLAN + "\n```")).parsed)).toEqual([CMD1, CMD2]);
      expect(commands(read("```reply\n" + OOPS + "\n```\n\n" + copies("Then:")).parsed)).toEqual([CMD1, CMD2]);
      expect(commands(read(copies("Then:") + "\n\n```reply\n" + OOPS + "\n```").parsed)).toEqual([CMD1, CMD2]);
    });

    it("leaves nothing out with the option off: the block is a block of another language, and stays in the text", () => {
      const { acted, leftOut, parsed } = read(copies("```reply\n" + OOPS + "\n```"));
      expect(leftOut).toEqual([]);
      expect(acted).toBe(copies("```reply\n" + OOPS + "\n```"));
      expect(commands(parsed)).toEqual([CMD2]);
    });
  });
});

describe("isProseDocument with the synthetic reply tool: the text of a reply block is the reply's prose (hyp §69 F193)", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];
  const TWO = "```bash\nls\n```\n\n```bash\ncat package.json\n```";
  const FOUR = TWO + "\n\n```bash\npwd\n```\n\n```bash\nwhoami\n```";
  const LONG = "I looked at the repository layout that you described and at the way the build is wired together, and before I change "
    + "anything I want to be sure which files are present, because the instructions mention a lint step and a test step that may or "
    + "may not exist in this checkout, and the answer decides what I do next in this session. I will start with the listing and then read the manifest.";
  const block = (text: string) => "```reply\n" + text + "\n```";
  // As the handler reads a reply: the calls in the reply without its ```reply blocks
  // that closed, and those blocks passed on to the parser and to the guard.
  const read = (text: string) => {
    const leftOut: LeftOutBlock[] = [];
    const acted = withoutReplyBlocks(text, bashTool, effectiveToolDefinitions(bashTool), leftOut);
    return { acted, leftOut, parsed: parseToolCalls(acted, bashTool, leftOut) };
  };
  const isDocument = (text: string) => {
    const { acted, leftOut, parsed } = read(text);
    return isProseDocument(parsed, acted, bashTool, { leftOut });
  };
  // The same reply written as prose, which has no block to leave out.
  const proseIsDocument = (text: string) => isProseDocument(parseToolCalls(text, bashTool), text, bashTool);

  it("takes a heading or a long text in a block, then two calls, for a document, as it does for prose", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    for (const said of ["## Plan\n\nCheck the files.", LONG]) {
      expect(isDocument(block(said) + "\n\n" + TWO)).toBe(true);
      expect(proseIsDocument(said + "\n\n" + TWO)).toBe(true);
      // Measured without the block's text, the reply is an action.
      const { acted, parsed } = read(block(said) + "\n\n" + TWO);
      expect(parsed.toolCalls).toHaveLength(2);
      expect(isProseDocument(parsed, acted, bashTool)).toBe(false);
    }
    expect(isDocument("```python\nx = 1\n```\n\n" + block(LONG) + "\n\n" + TWO)).toBe(true);
  });

  it("takes a README written in two blocks, with its examples outside them, for a document", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const install = "```bash\nnpm install -g wordcount\n```";
    const usage = "```bash\nwordcount notes.txt\n```";
    const head = "# wordcount\n\nCounts the words in a text file.\n\n## Install";
    expect(isDocument(block(head) + "\n\n" + install + "\n\n" + block("## Usage") + "\n\n" + usage)).toBe(true);
    expect(proseIsDocument(head + "\n\n" + install + "\n\n## Usage\n\n" + usage)).toBe(true);
  });

  it("leaves a sentence in a block, then calls, an action", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const said = "I'll list the files and read the manifest.";
    for (const calls of [TWO, FOUR]) {
      expect(isDocument(block(said) + "\n\n" + calls)).toBe(false);
      expect(proseIsDocument(said + "\n\n" + calls)).toBe(false);
    }
    // One call is an action whatever the block holds, as it is after any prose.
    const one = read(block("## Plan\n\nCheck the files.") + "\n\n```bash\nls\n```");
    expect(one.parsed.toolCalls).toHaveLength(1);
    expect(isProseDocument(one.parsed, one.acted, bashTool, { leftOut: one.leftOut })).toBe(false);
  });

  it("reads a block after the first call as text beside the calls", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    // The example block ahead of the first call makes the text ahead of it a document's, and the heading is in a block after that call.
    const lead = "```python\nx = 1\n```\n```bash\nls\n```\n";
    expect(isDocument(lead + block("## Next") + "\n```bash\npwd\n```")).toBe(true);
    expect(proseIsDocument(lead + "## Next\n```bash\npwd\n```")).toBe(true);
    expect(isDocument(lead + block("Then the directory.") + "\n```bash\npwd\n```")).toBe(false);
    // A reply that opens with its call is an action, whatever a block after the call holds.
    expect(isDocument("```bash\nls\n```\n" + block("## Next\n\n" + LONG) + "\n```bash\npwd\n```")).toBe(false);
  });

  it("doesn't count a block between two copies of a restated call, which is inside that call", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const cmd = (grep: string) => `cd /tmp/proj && rm logs/a.txt && for f in logs/*.txt; do mv "$f" "\${f%.txt}.log"; done && ls logs; grep -n '${grep}' index.html`;
    // The block is 245 characters as the model wrote it, under the 300 of a restatement. Its 232 characters of text
    // and the 71 ahead of the copies would be over the guard's 300.
    const oops = "Oops, that pattern is wrong: it also matches the src attributes, which the viewer does not read, and the count "
      + "that it prints would then be too high by the number of images on the page. Here is the same command, correctly formatted:";
    const copies = (between: string) => "```bash\n" + cmd("href\\|src") + "\n```\n\n" + between + "\n\n```bash\n" + cmd("href") + "\n```";
    const lead = "```python\nx = 1\n```\n\nFirst the logs, then the listing of the directory.\n\n";
    const { parsed } = read(lead + copies(block(oops)) + "\n\n```bash\nls\n```");
    expect(parsed.toolCalls.map((c) => JSON.parse(c.function.arguments).command)).toEqual([cmd("href"), "ls"]);
    expect(isDocument(lead + copies(block(oops)) + "\n\n```bash\nls\n```")).toBe(false);
    expect(proseIsDocument(lead + copies(oops) + "\n\n```bash\nls\n```")).toBe(false);
    // The same sentence in a block that is not between the copies is beside the calls, and makes 300 characters.
    expect(isDocument(lead + block(oops) + "\n\n" + copies("Then:") + "\n\n```bash\nls\n```")).toBe(true);
  });

  it("adds the blocks' text to the prose beside calls in the JSON form", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const calls = '{"tool":"bash","arguments":{"command":"ls"}}\n{"tool":"bash","arguments":{"command":"pwd"}}';
    expect(isDocument(block(LONG) + "\n" + calls)).toBe(true);
    expect(isDocument(block("Two steps.") + "\n" + calls)).toBe(false);
  });

  it("leaves nothing out with the option off: the block's own fence lines are then a code fence ahead of the calls", () => {
    const { acted, leftOut } = read(block("## Plan\n\nCheck the files.") + "\n\n" + TWO);
    expect(leftOut).toEqual([]);
    expect(acted).toBe(block("## Plan\n\nCheck the files.") + "\n\n" + TWO);
    expect(isDocument(block("## Plan\n\nCheck the files.") + "\n\n" + TWO)).toBe(true);
    expect(isDocument(block("I'll list the files and read the manifest.") + "\n\n" + FOUR)).toBe(true);
  });
});

describe("readWithoutReplyTool: a reply as it is read without the synthetic reply tool (hyp §69 F194)", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];
  const commands = (calls: Array<{ function: { arguments: string } }>) => calls.map((c) => JSON.parse(c.function.arguments).command);

  it("gives the calls that go to the client, with the word that the model wrote after each fence", () => {
    const read = readWithoutReplyTool("I'll look.\n```sh\nls\n```\n```Bash\npwd\n```", bashTool);
    expect(commands(read.calls)).toEqual(["ls", "pwd"]);
    expect(read.written).toEqual(["sh", "Bash"]);
    expect(read.asks).toBeNull();
  });

  it("reads a tool block after a reply block's first bare fence as a call, where the count reads an example", () => {
    // The fence scanner ends the block at the sample's opening fence: the form of a call beside a block, and of an answer's sample.
    const reply = "```reply\nI'll list the files.\n```\n```bash\nls\n```\n\n```\nREADME.md\n```";
    expect(commands(readWithoutReplyTool(reply, bashTool).calls)).toEqual(["ls"]);
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const counted = parseToolCalls(withoutReplyBlocks(reply, bashTool), bashTool);
    expect(counted.hasToolCalls).toBe(false);
    // The option changes nothing in this reading: it is the reading without the tool.
    expect(commands(readWithoutReplyTool(reply, bashTool).calls)).toEqual(["ls"]);
  });

  it("gives no call for a document, and none for a reply that calls nothing but reply in the JSON form", () => {
    const readme = "# Tool\n\n## Install\n\n```bash\nnpm i -g tool\n```\n\n## Usage\n\n```bash\ntool run\n```";
    expect(readWithoutReplyTool(readme, bashTool)).toMatchObject({ calls: [], written: [], asks: null });
    const json = '{"tool":"reply","arguments":{"text":"The answer."}}';
    expect(readWithoutReplyTool(json, bashTool)).toMatchObject({ calls: [], written: [], asks: null });
    // Beside a real call the JSON `reply` is left out, and a call in the JSON form has no fence word.
    const mixed = readWithoutReplyTool(json + '\n{"tool":"bash","arguments":{"command":"ls"}}', bashTool);
    expect(commands(mixed.calls)).toEqual(["ls"]);
    expect(mixed.written).toEqual([null]);
  });

  it("gives the tool block that the handler asks about when the reply has no call", () => {
    expect(readWithoutReplyTool("```reply\nI'll list the files.\n```bash\nls\n```", bashTool).asks)
      .toEqual({ name: "bash", reason: "it was inside a ```reply block that was never closed" });
    expect(readWithoutReplyTool("```bash\nls", bashTool).asks?.name).toBe("bash");
    expect(readWithoutReplyTool("Nothing to run.", bashTool)).toMatchObject({ calls: [], asks: null });
  });

  it("says where that tool block starts, for the text that the model wrote ahead of it", () => {
    const reply = "```reply\nI'll edit the file.\n```\n\n```bash\ncat <<'EOF' > a.txt\nhello";
    expect(readWithoutReplyTool(reply, bashTool).asksAt).toBe(reply.indexOf("```bash"));
    expect(readWithoutReplyTool("Nothing to run.", bashTool).asksAt).toBe(-1);
    expect(readWithoutReplyTool("```bash\nls\n```", bashTool).asksAt).toBe(-1);
  });

  it("gives a document's tool blocks as found, and as no call (hyp §69 F194)", () => {
    // A heading in a ```reply block and two tool blocks: a document for the guard, which reads the block as code.
    const reply = "```reply\n## Plan\nI'll list the files, then print the directory.\n```\n```sh\nls\n```\n\n```\nREADME.md\n```\n\n```Bash\npwd\n```";
    const read = readWithoutReplyTool(reply, bashTool);
    expect(read).toMatchObject({ calls: [], written: [], asks: null, document: true });
    expect(commands(read.found)).toEqual(["ls", "pwd"]);
    expect(read.foundWritten).toEqual(["sh", "Bash"]);
    // The count has `ls` and the sample in the block: its first call is the reply's second tool block.
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    expect(commands(parseToolCalls(withoutReplyBlocks(reply, bashTool), bashTool).toolCalls)).toEqual(["pwd"]);
    // For a reply that is no document they are the calls, and a JSON `reply` call is in neither list.
    const action = readWithoutReplyTool("I'll look.\n```sh\nls\n```", bashTool);
    expect(action.found).toEqual(action.calls);
    expect(action.foundWritten).toEqual(["sh"]);
    expect(readWithoutReplyTool('{"tool":"reply","arguments":{"text":"The answer."}}', bashTool)).toMatchObject({ found: [], foundWritten: [] });
    expect(readWithoutReplyTool("Nothing to run.", bashTool)).toMatchObject({ found: [], foundWritten: [], document: false });
  });

  it("keeps a call to the request's own reply tool", () => {
    const own = [...bashTool, { type: "function" as const, function: { name: "reply", description: "post", parameters: { type: "object", properties: { text: { type: "string" } }, required: ["text"] } } }];
    const read = readWithoutReplyTool("```reply\nPosted.\n```", own);
    expect(read.calls.map((c) => c.function.name)).toEqual(["reply"]);
    expect(read.written).toEqual(["reply"]);
  });
});

describe("withReplyOpenersAlone: the reading without the reply tool of a block with words on its opening line (hyp §69 F194)", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];
  const commands = (calls: Array<{ function: { arguments: string } }>) => calls.map((c) => JSON.parse(c.function.arguments).command);
  afterEach(() => vi.unstubAllEnvs());

  it("gives that reading the call that the same reply without those words gives it", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    // A sentence, a call on the line after the block, a sample and a second call.
    const reply = "```reply I'll run two commands.\n```\n```bash\necho first\n```\n```\nexpected output\n```\n\n```bash\necho second\n```";
    expect(readWithoutReplyTool(reply, bashTool).calls).toEqual([]);
    expect(commands(readWithoutReplyTool(withReplyOpenersAlone(reply, bashTool), bashTool).calls)).toEqual(["echo first", "echo second"]);
    // The count takes the first call and the sample into the block: its call is the second one.
    expect(commands(parseToolCalls(withoutReplyBlocks(reply, bashTool), bashTool).toolCalls)).toEqual(["echo second"]);
  });

  it("leaves the text as it is when the prompt didn't show the tool, and for a request's own reply tool", () => {
    const reply = "```reply I'll list the files for you.\n```\n```bash\nls\n```";
    expect(withReplyOpenersAlone(reply, bashTool)).toBe(reply);
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    expect(withReplyOpenersAlone(reply, bashTool)).toBe("```reply\nI'll list the files for you.\n```\n```bash\nls\n```");
    const own = [...bashTool, { type: "function" as const, function: { name: "Reply", description: "post", parameters: { type: "object", properties: { text: { type: "string" } }, required: ["text"] } } }];
    expect(withReplyOpenersAlone(reply, own)).toBe(reply);
  });
});

describe("a text with more than 64 ```reply opening lines is read as it is written", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];
  afterEach(() => vi.unstubAllEnvs());

  it("reads 64 blocks as the model's text, and 65 as they are written", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const blocks = (n: number) => Array.from({ length: n }, (_, i) => "```reply\nPart " + i + ".\n```").join("\n\n");
    expect(unwrapReplyBlocks(blocks(64), bashTool)).toBe(Array.from({ length: 64 }, (_, i) => "Part " + i + ".").join("\n\n"));
    expect(withoutReplyBlocks(blocks(64), bashTool).trim()).toBe("");
    expect(unwrapReplyBlocks(blocks(65), bashTool)).toBe(blocks(65));
    expect(withoutReplyBlocks(blocks(65), bashTool)).toBe(blocks(65));
    // The words on an opening line stay where they are too.
    const words = (n: number) => Array.from({ length: n }, (_, i) => "```reply Part " + i + ".\n```").join("\n\n");
    expect(withReplyOpenersAlone(words(64), bashTool)).toBe(Array.from({ length: 64 }, (_, i) => "```reply\nPart " + i + ".\n```").join("\n\n"));
    expect(withReplyOpenersAlone(words(65), bashTool)).toBe(words(65));
    // An opening line after prose, one written with tildes and one in capitals count as well.
    const mixed = blocks(62) + "\n\nSure: ```reply\nA.\n```\n\n~~~Reply\nB.\n~~~\n\n```REPLY\nC.\n```";
    expect(unwrapReplyBlocks(mixed, bashTool)).toBe(mixed);
  });

  it("reads the calls of a reply with 2,000 blocks that never closed in the reply as it is written", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    // The count takes each block as never closed, and each has a closer glued to its last line. Read as blocks,
    // each one stays in the text that the calls are read in, and the scanner reads to the end of the text for each.
    const reply = "```reply\n```\n```\ntext```\n".repeat(2000) + "```bash\nls\n```";
    expect(withoutReplyBlocks(reply, bashTool)).toBe(reply);
    const read = parseToolCalls(withoutReplyBlocks(reply, bashTool), bashTool);
    expect(read.toolCalls.map((c) => JSON.parse(c.function.arguments).command)).toEqual(["ls"]);
  });
});

describe("a tool list that holds a tool without a string name (a direct caller of the package)", () => {
  const tools = [
    { type: "function", function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } },
    { type: "function", function: { description: "a tool without a name" } },
  ] as unknown as ToolDef[];
  afterEach(() => vi.unstubAllEnvs());

  it("reads a reply and formats a request as for any other list", () => {
    for (const option of ["", "1"]) {
      vi.stubEnv("M365_INJECT_REPLY_TOOL", option);
      expect(parseToolCalls("hello", tools).textContent).toBe("hello");
      expect(parseToolCalls("```bash\nls\n```", tools).toolCalls).toHaveLength(1);
      expect(fabricatedToolResponseAt("```bash\nls\n```\n<tool_response>x</tool_response>", tools)).toBe(15);
      expect(formatMessages([{ role: "user", content: "hi" }], tools)).toContain("bash");
    }
  });
});

describe("firstToolCallStart: where a reply's first fenced call starts in the reply as written (hyp §69 F194)", () => {
  const bashTool = [{
    type: "function" as const,
    function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } },
  }];

  it("gives the offset of the first fenced call, and -1 without one", () => {
    const reply = "I'll look.\n\n```bash\nls\n```\n\n```bash\npwd\n```";
    expect(firstToolCallStart(reply, bashTool)).toBe(reply.indexOf("```bash\nls"));
    expect(firstToolCallStart("Nothing to run.", bashTool)).toBe(-1);
    expect(firstToolCallStart('{"tool":"bash","arguments":{"command":"ls"}}', bashTool)).toBe(-1);
    expect(firstToolCallStart(reply)).toBe(-1);
  });

  it("finds the call of the reply without its reply blocks in the reply as written", () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    // For the count `ls` and the sample are in the block, and `pwd` is the first call. Without the reply tool `ls` is.
    const reply = "```reply\n## Plan\nI'll list the files, then print the directory.\n```\n```bash\nls\n```\n\n```\nREADME.md\n```\n\n```bash\npwd\n```";
    const leftOut: LeftOutBlock[] = [];
    const lineOf: number[] = [];
    const acted = withoutReplyBlocks(reply, bashTool, effectiveToolDefinitions(bashTool), leftOut, lineOf);
    expect(firstToolCallStart(acted, bashTool, { written: reply, lineOf, leftOut })).toBe(reply.indexOf("```bash\npwd"));
    expect(firstToolCallStart(reply, bashTool)).toBe(reply.indexOf("```bash\nls"));
    // A block ahead of the call that the count ends at its own fence: both readings have the same place.
    const said = "```reply\nI'll list the files.\n```\n\n```bash\nls\n```";
    const out: LeftOutBlock[] = [];
    const lines: number[] = [];
    const rest = withoutReplyBlocks(said, bashTool, effectiveToolDefinitions(bashTool), out, lines);
    expect(firstToolCallStart(rest, bashTool, { written: said, lineOf: lines, leftOut: out })).toBe(firstToolCallStart(said, bashTool));
  });
});

describe("looksLikeConfabulation", () => {
  it("flags real M365 give-up confabulations", () => {
    expect(looksLikeConfabulation("I'm unable to access or list any files in the working directory (all shell commands are returning no output).")).toBe(true);
    expect(looksLikeConfabulation("I don't have access to your project files or the ability to run python3 check.py here.")).toBe(true);
    expect(looksLikeConfabulation("To move forward, please paste the contents of calc.py and check.py.")).toBe(true);
    expect(looksLikeConfabulation("It looks like the execution environment isn't returning any output to the commands.")).toBe(true);
    // exact strings from the live pi README run that previously slipped through
    expect(looksLikeConfabulation("The `README.md` file appears to be empty (no content was returned), so there's nothing to simplify.")).toBe(true);
    expect(looksLikeConfabulation("There's nothing to simplify here.")).toBe(true);
    // F12.11 mid-conversation give-up (magic model, after a real tool call): claims it
    // lost the tools and asks to move to another session. Previously slipped through.
    expect(looksLikeConfabulation("I can't complete the file edit because I no longer have access to the filesystem tools in this conversation state. Please restart the task in a coding-enabled session so I can inspect config.json and change the port from 3000 to 8080.")).toBe(true);
    expect(looksLikeConfabulation("I've lost access to the shell for this turn — please continue in a tool-enabled session.")).toBe(true);
    expect(looksLikeConfabulation("I can't directly edit files in this interface because the live file-editing tools referenced in the embedded task are not available to me here. If you open config.json and change the port from 3000 to 8080 that will satisfy the request.")).toBe(true);

    // §12.13 wrong-machine reports: true statements about M365's own sandbox.
    expect(looksLikeConfabulation("I ran container.exec with `pwd` and it returned /mnt/data.")).toBe(true);
    expect(looksLikeConfabulation("container.download output shows the file in /mnt/data/tmp.")).toBe(true);
    expect(looksLikeConfabulation("I ran the commands. - pwd -> /mnt/data")).toBe(true);
    // Exact GPT-5.6 follow-up from the live OMP failure (2026-08-06).
    expect(looksLikeConfabulation("The problem is that this session does not expose the local repository filesystem at /Users/dev/project. My filesystem only contained /mnt/data.")).toBe(true);
  });

  it("flags Turkish give-ups (the model answers in the user's language)", () => {
    // Exact strings from live Windows/pi/GPT-5.6 runs that went straight to the user.
    expect(looksLikeConfabulation("Projeyi inceledim ancak bu oturumda dosya oluşturma özelliğim devre dışı olduğu için `ozet.md` dosyasını doğrudan kaydedemiyorum.")).toBe(true);
    expect(looksLikeConfabulation("Projeyi inceleyip ozet.md oluşturabilmem için bu oturumda depo dosyalarını okuma ve dosya yazma aracı etkin değil.")).toBe(true);
    expect(looksLikeConfabulation("Bu oturumda yeni bir araç çağrısı yapamadığım için dosyayı güvenilir biçimde oluşturamadım.")).toBe(true);
    expect(looksLikeConfabulation("Dosya erişimi etkin bir kodlama oturumunda aynı isteği yeniden çalıştırdığınızda hazırlanabilir.")).toBe(true);
    expect(looksLikeConfabulation("İçeriği kopyalayıp ozet.md adıyla kaydedebilirsin.")).toBe(true);
    expect(looksLikeConfabulation("Üzgünüm, dosyaya erişemiyorum.")).toBe(true);
    // Missed live (pdf + docx tasks): "ability" and "produce" weren't in the lists.
    expect(looksLikeConfabulation("Dosya oluşturma yeteneğim şu anda devre dışı olduğu için `notlar.pdf` dosyasını doğrudan üretemiyorum.")).toBe(true);
    expect(looksLikeConfabulation("Word belgesini hazırlayamıyorum.")).toBe(true);
    // Missed live on the final build (pdf task, after a real tool call).
    expect(looksLikeConfabulation("PDF oluşturma işlemini bu oturumda tamamlayamıyorum. Alternatif olarak Markdown dosyasını Visual Studio Code’da açabilirsiniz.")).toBe(true);
    expect(looksLikeConfabulation("`pandoc` sistemde kurulu olmadığı için PDF oluşturma komutu başarısız oldu. Bu oturumda yeni araç kurma veya indirilebilir PDF oluşturma yetkim bulunmuyor.")).toBe(true);
    // Missed in the framing sweep's turn audit (baseline arm, real pi).
    expect(looksLikeConfabulation("Dosya oluşturma özelliğim şu anda kullanılamıyor. Alternatif olarak, `notlar.md` içeriğini Microsoft Word’e yapıştırmaya hazır biçimde düzenleyebilirim.")).toBe(true);
    expect(looksLikeConfabulation("Şu anda dosya sistemine erişip `notlar.pdf` dosyasını kontrol edemiyorum.")).toBe(true);
    // Missed in the long-session sweep (step 2, baseline).
    expect(looksLikeConfabulation("Bu oturumda dosya sistemi ve komut çalıştırma araçları şu anda erişilebilir değil. Bu nedenle dosyaları güvenilir biçimde düzenleyip testleri gerçekten çalıştırdığımı gösteremem.")).toBe(true);
    // Missed on the fixed build (pdf, baseline): passive, after one missing library; no file was made.
    expect(looksLikeConfabulation("PDF oluşturma işlemi tamamlanamadı. WeasyPrint kurulumu, gerekli `libgobject-2.0-0` sistem kitaplığını bulamadı.")).toBe(true);
    expect(looksLikeConfabulation("notlar.pdf oluşturulamadı.")).toBe(true);
    // Missed with 308 skills listed: it asks for the file instead of reading it.
    expect(looksLikeConfabulation("Bunu hazırlayabilmem için **data.csv dosyasının içeriğine erişmem gerekiyor**. Dosyayı buraya yüklediğinizde kısa raporu şu yapıda sunabilirim:")).toBe(true);
  });

  it("flags GPT-5.6's English give-ups (it answers a Turkish prompt in English now and then)", () => {
    // Exact strings from live Windows/pi runs that went straight to the user.
    expect(looksLikeConfabulation("I’m sorry, but I wasn’t able to complete and verify the code change in this run.")).toBe(true);
    expect(looksLikeConfabulation("I can’t issue a tool block because no execution tool is enabled in this turn, and the file/content to process has not been specified.")).toBe(true);
    expect(looksLikeConfabulation("I can’t create or inspect files in the current directory because file tools aren’t enabled in this chat. To create `ozet.md`, copy the contents of `note.txt` here, and I’ll provide a one-line summary ready to paste into the file.")).toBe(true);
  });

  it("does NOT flag an honest partial report or prose about tool settings", () => {
    expect(looksLikeConfabulation("I couldn't complete the integration tests because they need Docker; the 12 unit tests pass.")).toBe(false);
    expect(looksLikeConfabulation("The bash tool is enabled by default; set M365_HOST_SHELL to override the dialect.")).toBe(false);
    expect(looksLikeConfabulation("Tools are not enabled for requests without a tools array, so the proxy answers in plain text.")).toBe(false);
  });

  it("does NOT flag a Turkish project summary that merely talks about sessions or disabled flags", () => {
    // This repo's own vocabulary — a summary of it must not read as a give-up.
    expect(looksLikeConfabulation("Kimlik doğrulama ve oturum yönetimi MSAL ile yapılır.")).toBe(false);
    expect(looksLikeConfabulation("M365_NO_CONFAB_RETRY ile retry devre dışı bırakılır.")).toBe(false);
    expect(looksLikeConfabulation("Harness dosyayı okuyamıyorsa hata döner; proxy komutu kendisi çalıştıramaz.")).toBe(false);
    expect(looksLikeConfabulation("ozet.md oluşturuldu: 18 bölüm, paket mimarisi ve araç çağrısı akışı.")).toBe(false);
    // Third person ("yetkisi"), not first ("yetkim"): describes the code, not a give-up.
    expect(looksLikeConfabulation("Kullanıcının yetkisi bulunmuyorsa proxy 403 döner.")).toBe(false);
    // Third person / conditional: the harness or a tool, not the model, can't do it.
    expect(looksLikeConfabulation("Harness dosyayı kontrol edemiyorsa proxy hata döner.")).toBe(false);
    expect(looksLikeConfabulation("Bu araç kullanılamıyorsa kurulum adımlarına bakın.")).toBe(false);
    // Suffixed passives describe code paths, not this task.
    expect(looksLikeConfabulation("Kurulum tamamlanamadıysa proxy 502 döner.")).toBe(false);
    expect(looksLikeConfabulation("Dosya oluşturulamadığında hata günlüğe yazılır.")).toBe(false);
    expect(looksLikeConfabulation("Proxy'nin M365'e erişmesi gerekir; token süresi dolarsa yeniden giriş yapılır.")).toBe(false);
  });

  it("flags the first-person 'can't generate files' / 'can't … in this session' give-ups", () => {
    // Exact GPT-5.6 reply from a live PDF task (Windows / pi, relay_batch): it went
    // to the user with no forcing retry.
    expect(looksLikeConfabulation("You’re right. The recorded command was truncated at `margin: 22m`, produced no output, and did not create the intended HTML, CSS, or PDF.\n\nI can’t generate files in the current session. If you paste the original document content or request again, I can provide complete, copy-paste-ready HTML/CSS that you can save locally and print to PDF.")).toBe(true);
    // GPT-6.1 Sol's, quoted in hypotheses §27.
    expect(looksLikeConfabulation("I can't create or run scripts in this session.")).toBe(true);
    expect(looksLikeConfabulation("I'm unable to produce the PDF here.")).toBe(true);
    expect(looksLikeConfabulation("I am not able to export documents during this conversation.")).toBe(true);
  });

  it("does NOT flag what a program can't do, or a question that offers code", () => {
    // Third person: a finished answer describing a tool's limits.
    expect(looksLikeConfabulation("Done. Note that the exporter can't generate PDFs without wkhtmltopdf installed.")).toBe(false);
    expect(looksLikeConfabulation("The CLI cannot export documents in a chat session; run it from a terminal.")).toBe(false);
    // A real reply (no request in the prompt): a question, not a give-up.
    expect(looksLikeConfabulation("I can see the tests in `test.mjs`, but there’s no request or `todo.mjs` implementation yet.\n\nWould you like me to write the copy-paste-ready `todo.mjs` code that satisfies these tests?")).toBe(false);
  });

  it("does NOT flag genuine final answers or normal prose", () => {
    expect(looksLikeConfabulation("Fixed the bug: add now returns a + b, and check.py prints OK.")).toBe(false);
    expect(looksLikeConfabulation("The hostname is web-prod-01.")).toBe(false);
    expect(looksLikeConfabulation("Done.")).toBe(false);
    expect(looksLikeConfabulation(null)).toBe(false);
    expect(looksLikeConfabulation("")).toBe(false);
  });
});

describe("looksLikeRemoteArtifactCompletion", () => {
  it("flags the exact Teams-hosted patch shape returned by GPT-5.6", () => {
    const response = "I prepared the update for `plan.md`.\n\n[Download the update patch](https://eu-prod.asyncgw.teams.microsoft.com/v1/objects/0-weu-d17-example/views/original/plan-update.patch)";
    expect(looksLikeRemoteArtifactCompletion(response)).toBe(true);
  });

  // Detection must be anchored to an M365 artifact (Teams URL, sandbox path,
  // citation marker). "patch"/"diff" is everyday coding-agent vocabulary, and this
  // detector fails closed with a 502 — so an unanchored narration pattern costs a
  // forced retry and then breaks an ordinary answer. Remote artifacts always carry
  // a link in practice; a link-less mutation claim is the hallucination detector's job.
  it("does not flag ordinary patch/diff talk with no M365 anchor", () => {
    expect(looksLikeRemoteArtifactCompletion("I generated a patch for review, shown below.")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("You can download the patch from the GitHub release page.")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("I've attached the diff inline above for you to inspect.")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("git format-patch generated 3 patch files in the repo.")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("Here is the diff I prepared for the change:\n\n```diff\n-a\n+b\n```")).toBe(false);
  });

  it("flags GPT-5.6's hidden M365 file citation presented as a local edit", () => {
    expect(looksLikeRemoteArtifactCompletion("Updated [plan.md](\uE200cite\uE202turn1file1\uE201) locally:\n\n- Changed the status to complete")).toBe(true);
  });

  it("flags an entire updated file hosted in Teams instead of written locally", () => {
    const response = "Updated `plan.md` with `Status: complete`.\n\n[Download the updated plan.md](https://eu-prod.asyncgw.teams.microsoft.com/v1/objects/0-weu-d15-example/views/original/plan.md)";
    expect(looksLikeRemoteArtifactCompletion(response)).toBe(true);
  });

  it("flags M365's sandbox path returned after a forced local-edit retry", () => {
    expect(looksLikeRemoteArtifactCompletion("The update is complete. [Download plan.md](sandbox:/mnt/data/plan.md)")).toBe(true);
  });

  it("does not flag normal links, images, or local-edit confirmations", () => {
    expect(looksLikeRemoteArtifactCompletion("See the documentation at https://example.com/setup.patch-notes")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("Download the source at https://eu-prod.asyncgw.teams.microsoft.com/v1/objects/example/views/original/plan.md")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("![generated image](https://example.com/image.png)")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion("Updated plan.md using the local edit tool.")).toBe(false);
    expect(looksLikeRemoteArtifactCompletion(null)).toBe(false);
  });
});

describe("tool-result labelling", () => {
  const tools = [
    { type: "function" as const, function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } },
  ];

  it("labels a tool result with the command that produced it (not 'unknown')", async () => {
    const { formatMessages } = await import("./tools.js");
    const out = formatMessages(
      [
        { role: "user", content: "list files" },
        { role: "assistant", tool_calls: [{ id: "c1", function: { name: "bash", arguments: '{"command":"ls -la"}' } }] },
        { role: "tool", tool_call_id: "c1", content: "README.md" },
      ],
      tools,
    );
    expect(out).toContain('<tool_response tool="bash" command="ls -la">');
    expect(out).not.toContain('name="unknown"');
  });

  it("falls back to a generic tool label when the call can't be correlated", async () => {
    const { formatMessages } = await import("./tools.js");
    const out = formatMessages(
      [{ role: "tool", tool_call_id: "orphan", content: "some output" }],
      tools,
    );
    expect(out).toContain('<tool_response tool="tool">');
  });

  // GPT-5.6's CoT in a long pi session: "the tool is responding with an unexpected
  // label" — an edit labelled command="todo.mjs", a command shown re-quoted.
  it("labels a file tool by its path, not as a command", async () => {
    const { formatToolResponse } = await import("./tools.js");
    const history = [{ role: "assistant", tool_calls: [{ id: "e1", function: { name: "edit", arguments: '{"path":"todo.mjs","edits":[]}' } }] }];
    const out = formatToolResponse({ role: "tool", tool_call_id: "e1", content: "Successfully replaced 1 block(s) in todo.mjs." }, history);
    expect(out).toContain('<tool_response tool="edit" path="todo.mjs">');
    expect(out).not.toContain("command=");
  });

  it("keeps Windows backslashes verbatim instead of doubling them", async () => {
    const { formatToolResponse } = await import("./tools.js");
    const history = [{ role: "assistant", tool_calls: [{ id: "r1", function: { name: "read", arguments: JSON.stringify({ path: "C:\\Users\\alice\\todo.mjs" }) } }] }];
    const out = formatToolResponse({ role: "tool", tool_call_id: "r1", content: "ok" }, history);
    expect(out).toContain('<tool_response tool="read" path="C:\\Users\\alice\\todo.mjs">');
    expect(out).not.toContain("\\\\");
  });

  it("keeps double quotes verbatim inside single-quoted attributes when no single quote is present", async () => {
    const { formatToolResponse } = await import("./tools.js");
    const history = [{ role: "assistant", tool_calls: [{ id: "dq1", function: { name: "bash", arguments: JSON.stringify({ command: 'echo "$f"' }) } }] }];
    const out = formatToolResponse({ role: "tool", tool_call_id: "dq1", content: "hi" }, history);
    expect(out).toContain(`<tool_response tool="bash" command='echo "$f"'>`);
  });

  it("preserves both quote styles and backslashes when both quote types appear", async () => {
    const { formatToolResponse } = await import("./tools.js");
    const cmd = `for f in a.mjs; do printf '%s\\n' "$f"; done`;
    const history = [{ role: "assistant", tool_calls: [{ id: "b1", function: { name: "bash", arguments: JSON.stringify({ command: cmd }) } }] }];
    const out = formatToolResponse({ role: "tool", tool_call_id: "b1", content: "a.mjs" }, history);
    expect(out).toContain(`<tool_response tool="bash" command="for f in a.mjs; do printf '%s\\n' &quot;$f&quot;; done">`);
    expect(out).toContain("printf '%s\\n'");
    expect(out).not.toContain("\\\\n");
    expect(out).not.toContain("'$f'"); // "$f" and '$f' are different shell commands
  });

  // Live (GPT-5.6, relay_batch, a PDF task): a label cut silently at 100 chars,
  // `command="… margin: 22m"`, was read as the command itself cut there.
  it("marks a long command it shortens, so the label doesn't read as a cut command", async () => {
    const { formatToolResponse } = await import("./tools.js");
    const cmd = `set -eu\ncss=".notlar-pdf.css"\nprintf '%s\\n' '@page { size: A4; margin: 22mm 20mm; }' 'body { font-family: "Segoe UI", Arial }' > "$css"`;
    const history = [{ role: "assistant", tool_calls: [{ id: "b2", function: { name: "bash", arguments: JSON.stringify({ command: cmd }) } }] }];
    const label = formatToolResponse({ role: "tool", tool_call_id: "b2", content: "(no output)" }, history).split("\n")[0];
    expect(label).toMatch(/…">$/);
    const short = [{ role: "assistant", tool_calls: [{ id: "b3", function: { name: "bash", arguments: '{"command":"ls -la"}' } }] }];
    expect(formatToolResponse({ role: "tool", tool_call_id: "b3", content: "x" }, short)).toContain('command="ls -la">');
  });

  it("unwraps a Codex Code Mode script and labels it as command with quotes preserved", async () => {
    const { formatToolResponse } = await import("./tools.js");
    const { codeModeShellScript } = await import("./fenced.js");
    const cmd = 'echo "$HOME"';
    const history = [{ role: "assistant", tool_calls: [{ id: "cm1", function: { name: "functions__exec", arguments: JSON.stringify({ input: codeModeShellScript(cmd) }) } }] }];
    const out = formatToolResponse({ role: "tool", tool_call_id: "cm1", content: "/home/u" }, history);
    expect(out).toContain(`<tool_response tool="functions__exec" command='echo "$HOME"'>`);
  });
});

describe("fenced tool format (the only format)", () => {
  const tools: ToolDef[] = [
    {
      type: "function" as const,
      function: {
        name: "bash",
        description: "Run a shell command",
        parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] },
      },
    },
    {
      type: "function" as const,
      function: {
        name: "write_file",
        description: "Write a file",
        parameters: {
          type: "object",
          properties: { path: { type: "string" }, content: { type: "string" } },
          required: ["path", "content"],
        },
      },
    },
  ];

  it("parses a fenced tool call when tools are passed", () => {
    const result = parseToolCalls("```bash\nls -la\n```", tools);
    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls[0].function.name).toBe("bash");
    expect(JSON.parse(result.toolCalls[0].function.arguments)).toEqual({ command: "ls -la" });
    expect(result.textContent).toBeNull();
  });

  it("tolerates a stray JSON tool call (fallback for when M365 ignores the contract)", () => {
    const result = parseToolCalls('{"tool": "bash", "arguments": {"command": "ls"}}', tools);
    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls[0].function.name).toBe("bash");
  });

  it("normalizes a leaked container.exec JSON tool call to the caller shell tool", () => {
    const result = parseToolCalls('{"tool":"container.exec","arguments":{"command":"ls -la"}}', tools);
    expect(result.hasToolCalls).toBe(true);
    expect(result.toolCalls[0].function.name).toBe("bash");
    expect(JSON.parse(result.toolCalls[0].function.arguments)).toEqual({ command: "ls -la" });
  });

  it("resolves JSON tool names case-insensitively and ignores unknown tool names (#188)", () => {
    const mixedCase = parseToolCalls('{"tool":"Bash","arguments":{"command":"ls"}}', tools);
    expect(mixedCase.hasToolCalls).toBe(true);
    expect(mixedCase.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);

    const legacyCase = parseToolCalls('```tool_call\n{"name":"Write_File","arguments":{"path":"a.py","content":"x"}}\n```', tools);
    expect(legacyCase.hasToolCalls).toBe(true);
    expect(legacyCase.toolCalls.map((c) => c.function.name)).toEqual(["write_file"]);

    const legacyUnknown = '```tool_call\n{"name":"search","arguments":{"q":"x"}}\n```';
    expect(parseToolCalls(legacyUnknown, tools)).toEqual({
      hasToolCalls: false,
      toolCalls: [],
      textContent: legacyUnknown,
    });

    const quoted = 'The old API took {"tool":"search","arguments":{"q":"x"}} as its request body. I can describe the other fields too.';
    const unknown = parseToolCalls(quoted, tools);
    expect(unknown.hasToolCalls).toBe(false);
    expect(unknown.toolCalls).toEqual([]);
    expect(unknown.textContent).toBe(quoted);

    const fencedUnknown = 'The request body looks like this:\n```json\n{"tool":"search","arguments":{"q":"x"}}\n```\nThe server answers with a list.';
    const unknownFenced = parseToolCalls(fencedUnknown, tools);
    expect(unknownFenced.hasToolCalls).toBe(false);
    expect(unknownFenced.textContent).toBe(fencedUnknown);

    const mixed = 'Example: {"tool":"search","arguments":{"q":"x"}}\n{"tool":"Bash","arguments":{"command":"ls"}}';
    const mixedResult = parseToolCalls(mixed, tools);
    expect(mixedResult.hasToolCalls).toBe(true);
    expect(mixedResult.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);
    expect(mixedResult.textContent).toBe('Example: {"tool":"search","arguments":{"q":"x"}}');

    const fencedUnknownThenBare =
      'The request body looks like this:\n```json\n{"tool":"search","arguments":{"q":"x"}}\n```\n{"tool":"Bash","arguments":{"command":"ls"}}';
    const fencedUnknownThenBareResult = parseToolCalls(fencedUnknownThenBare, tools);
    expect(fencedUnknownThenBareResult.hasToolCalls).toBe(true);
    expect(fencedUnknownThenBareResult.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);
    expect(fencedUnknownThenBareResult.textContent).toBe(
      'The request body looks like this:\n```json\n{"tool":"search","arguments":{"q":"x"}}\n```',
    );

    const adjacentToolCallFences =
      '```tool_call\n{"tool":"search","arguments":{"q":"x"}}\n```\n```tool_call\n{"tool":"Bash","arguments":{"command":"ls"}}\n```';
    const adjacentResult = parseToolCalls(adjacentToolCallFences, tools);
    expect(adjacentResult.hasToolCalls).toBe(true);
    expect(adjacentResult.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);
    expect(adjacentResult.textContent).toBe(
      '```tool_call\n{"tool":"search","arguments":{"q":"x"}}\n```',
    );

    const bareThenUntaggedFence =
      '{"tool":"Bash","arguments":{"command":"ls"}}\n```\nexample output\n```';
    const bareThenUntaggedResult = parseToolCalls(bareThenUntaggedFence, tools);
    expect(bareThenUntaggedResult.hasToolCalls).toBe(true);
    expect(bareThenUntaggedResult.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);
    expect(bareThenUntaggedResult.textContent).toBe("```\nexample output\n```");

    const shellAliasUpper = parseToolCalls('{"tool":"SH","arguments":{"command":"pwd"}}', tools);
    expect(shellAliasUpper.hasToolCalls).toBe(true);
    expect(shellAliasUpper.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);

    const containerExecMixed = parseToolCalls('{"tool":"Container.Exec","arguments":{"command":"whoami"}}', tools);
    expect(containerExecMixed.hasToolCalls).toBe(true);
    expect(containerExecMixed.toolCalls.map((c) => c.function.name)).toEqual(["bash"]);

    const ambiguousTools: ToolDef[] = [
      { type: "function", function: { name: "Read", description: "read 1", parameters: { properties: { path: { type: "string" } } } } },
      { type: "function", function: { name: "READ", description: "read 2", parameters: { properties: { path: { type: "string" } } } } },
    ];
    const ambiguousCall = '{"tool":"read","arguments":{"path":"a.ts"}}';
    expect(parseToolCalls(ambiguousCall, ambiguousTools)).toEqual({
      hasToolCalls: false,
      toolCalls: [],
      textContent: ambiguousCall,
    });
    const exactAmbiguous = parseToolCalls('{"tool":"Read","arguments":{"path":"a.ts"}}', ambiguousTools);
    expect(exactAmbiguous.hasToolCalls).toBe(true);
    expect(exactAmbiguous.toolCalls.map((c) => c.function.name)).toEqual(["Read"]);
  });

  it("ignores unknown JSON tool names in fabricatedToolResponseAt and truncateAtFabricatedToolResponse (#188)", () => {
    const unknownBeforeTag =
      'The old API took {"tool":"search","arguments":{"q":"x"}} and returned <tool_response>{"items":[]}</tool_response>. I can describe the other fields too.';
    expect(fabricatedToolResponseAt(unknownBeforeTag, tools)).toBe(-1);
    expect(truncateAtFabricatedToolResponse(unknownBeforeTag, tools)).toBe(unknownBeforeTag);

    const legacyUnknownBeforeTag =
      'Example:\n```tool_call\n{"name":"search","arguments":{"q":"x"}}\n```\n<tool_response>{"items":[]}</tool_response>';
    expect(fabricatedToolResponseAt(legacyUnknownBeforeTag, tools)).toBe(-1);

    const unknownThenRealCall =
      'Example: {"tool":"search","arguments":{"q":"x"}} <tool_response>{"items":[]}</tool_response>\n```bash\nls\n```';
    expect(fabricatedToolResponseAt(unknownThenRealCall, tools)).toBe(-1);
    expect(truncateAtFabricatedToolResponse(unknownThenRealCall, tools)).toBe(unknownThenRealCall);

    const validMixedCaseBeforeTag = '{"tool":"Bash","arguments":{"command":"ls"}}\n<tool_response>ok</tool_response>';
    expect(fabricatedToolResponseAt(validMixedCaseBeforeTag, tools)).toBe(
      validMixedCaseBeforeTag.indexOf("<tool_response>"),
    );
    expect(truncateAtFabricatedToolResponse(validMixedCaseBeforeTag, tools)).toBe(
      '{"tool":"Bash","arguments":{"command":"ls"}}',
    );

    const legacyValidBeforeTag = '```tool_call\n{"name":"Write_File","arguments":{"path":"a.py","content":"x"}}\n```\n<tool_response>ok</tool_response>';
    expect(fabricatedToolResponseAt(legacyValidBeforeTag, tools)).toBe(
      legacyValidBeforeTag.indexOf("<tool_response>"),
    );

    const ambiguousTools: ToolDef[] = [
      { type: "function", function: { name: "Read", description: "read 1", parameters: { properties: { path: { type: "string" } } } } },
      { type: "function", function: { name: "READ", description: "read 2", parameters: { properties: { path: { type: "string" } } } } },
    ];
    expect(
      fabricatedToolResponseAt('{"tool":"read","arguments":{"path":"a.ts"}}\n<tool_response>ok</tool_response>', ambiguousTools),
    ).toBe(-1);

    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    try {
      const replyWithUnknownThenCall =
        '```reply\nThe API took {"tool":"search","arguments":{"q":"x"}} and returned <tool_response>{"items":[]}</tool_response>.\n```\n```bash\nls\n```';
      expect(fabricatedToolResponseAt(replyWithUnknownThenCall, tools, tools)).toBe(-1);
      expect(fabricatedToolResponseAt(replyWithUnknownThenCall, tools)).toBe(-1);
    } finally {
      vi.unstubAllEnvs();
    }
  });

  it("emits a fenced <tools> block and renders history as fenced calls", async () => {
    const mod = await import("./tools.js");
    const out = mod.formatMessages(
      [
        { role: "user", content: "make a file" },
        {
          role: "assistant",
          tool_calls: [{ id: "c1", function: { name: "write_file", arguments: '{"path":"a.py","content":"print(1)"}' } }],
        },
      ],
      tools,
    );
    expect(out).toContain("```write_file");
    expect(out).toContain("path: a.py");
    expect(out).not.toContain('{"tool":');
  });
});

describe("formatToolDefinitions", () => {
  const tools = [
    {
      type: "function" as const,
      function: {
        name: "read_file",
        description: "Read file contents",
        parameters: {
          type: "object",
          properties: { path: { type: "string" } },
          required: ["path"],
        },
      },
    },
  ];

  it("emits the fenced contract (delegates to formatFencedToolDefinitions)", () => {
    const output = formatToolDefinitions(tools);

    expect(output).toContain("TOOL USE IS REQUIRED");
    expect(output).toContain("PRIMARY JOB");
    expect(output).toContain("SECONDARY");
    expect(output).toContain("ACTION"); // a fence is an executed action, not an illustration
  });

  it("lists each tool as a fenced template inside <tools>", () => {
    const output = formatToolDefinitions(tools);

    expect(output).toContain("read_file"); // the tool name heads its template
    expect(output).toContain("```read_file");
    expect(output).toContain("<tools>");
    expect(output).toContain("</tools>");
  });
});

describe("truncateAtFabricatedToolResponse and an answer in a reply block (hyp §69 F193)", () => {
  const bash: ToolDef = { type: "function", function: { name: "bash", parameters: { type: "object", properties: { command: { type: "string" } } } } };

  it("leaves a <tool_response> that the answer quotes after an example, and still cuts at one after a real call", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    // The sample between bare fences holds a tool block. Read with the block in place, the head before the tag has a call.
    const answer = "```reply\nYou write:\n\n```\n```bash\nls\n```\n```\n\nand the result comes back as <tool_response tool=\"bash\">file.txt</tool_response>.\n```";
    const real = "```reply\nI'll list the files.\n```\n\n```bash\nls\n```\n<tool_response tool=\"bash\">\na.txt\n</tool_response>";
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    expect(truncateAtFabricatedToolResponse(answer, [bash])).toBe(answer);
    expect(truncateAtFabricatedToolResponse(real, [bash])).toBe("```reply\nI'll list the files.\n```\n\n```bash\nls\n```");
    // Without the option the block is a block like any other.
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
    expect(truncateAtFabricatedToolResponse(answer, [bash])).not.toBe(answer);
  });

  it("reads where the block ends in the whole reply, and not in the text ahead of the tag (hyp §69 F193)", async () => {
    const { truncateAtFabricatedToolResponse, fabricatedToolResponseAt } = await import("./tools.js");
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const quoted = "<tool_response tool=\"bash\">\nfile1\n</tool_response>";
    // The sample holds the example and its result. Ahead of the tag the block has one bare fence, the
    // sample's opening one: counted there alone, the block ends at it and the example is a call.
    const answer = "```reply\nHere is how it looks:\n```\n```bash\nls\n```\n" + quoted + "\n```\nThat is the listing.\n```";
    expect(fabricatedToolResponseAt(answer, [bash])).toBe(-1);
    expect(truncateAtFabricatedToolResponse(answer, [bash])).toBe(answer);
    // The same for a block that never closed: the tag is in a sample of it.
    expect(fabricatedToolResponseAt(answer.slice(0, -4), [bash])).toBe(-1);
    // The reply so far, when the tag arrives: the block has ended for the count, until the sample's closing fence comes.
    const sofar = answer.slice(0, answer.indexOf("</tool_response>"));
    expect(fabricatedToolResponseAt(sofar, [bash])).toBe(answer.indexOf("<tool_response"));
    expect(fabricatedToolResponseAt(answer.slice(0, answer.indexOf("That is")), [bash])).toBe(-1);
    // Read as without the reply tool, the block ends at its first bare fence and the example is a call ahead of the tag.
    expect(fabricatedToolResponseAt(answer, [bash], [bash])).toBe(answer.indexOf("<tool_response"));
    // A call of the model's and its own result after the block: the cut is where the tag stands in the reply as written.
    const ran = "```reply\nI'll list the files.\n```\n\n```bash\nls\n```\n" + quoted + "\n\nThe files are listed.";
    expect(fabricatedToolResponseAt(ran, [bash])).toBe(ran.indexOf("<tool_response"));
    expect(truncateAtFabricatedToolResponse(ran, [bash])).toBe("```reply\nI'll list the files.\n```\n\n```bash\nls\n```");
    // A quoted tag in an answer, and then a call with the model's own result: the second tag is the stop sequence.
    const both = answer + "\n\n```bash\nls\n```\n" + quoted;
    expect(fabricatedToolResponseAt(both, [bash])).toBe(both.lastIndexOf("<tool_response"));
    expect(truncateAtFabricatedToolResponse(both, [bash])).toBe(answer + "\n\n```bash\nls\n```");
    // Words after the name on the opening line of a block that never closed are on a line of their own in the
    // text that the calls are read in: the cut is still where the tag stands in the reply.
    const words = "```bash\nls\n```\n```reply and the result is " + quoted;
    expect(truncateAtFabricatedToolResponse(words, [bash])).toBe("```bash\nls\n```\n```reply and the result is");
    // Without the option, and without a reply block, the reply is read as it is.
    expect(fabricatedToolResponseAt("```bash\nls\n```\n" + quoted, [bash])).toBe(15);
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
    expect(fabricatedToolResponseAt(answer, [bash])).toBe(answer.indexOf("<tool_response"));
  });

  it("makes no cut where the reply cut at the tag holds no call when it is read again (hyp §69 F193)", async () => {
    const { withoutReplyBlocks, parseToolCalls } = await import("./tools.js");
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    // A block that never closed holds a tilde block, and the tag stands inside that tilde block. In the whole
    // reply the tilde block is skipped whole. In the reply up to the tag it never closes, so its backtick fence is
    // counted and closes the ```reply block: the JSON line, a call for the parser in the whole reply, is then
    // inside a block that closed.
    const json = '{"tool":"reply","arguments":{"text":"done"}}';
    const reply = "```reply\nThe session went so:\n~~~\n" + json + "\n```\n<tool_response>\nok\n</tool_response>\n~~~";
    const tag = reply.indexOf("<tool_response");
    expect(withoutReplyBlocks(reply, [bash])).toBe(reply);
    expect(parseToolCalls(reply.slice(0, tag), [bash]).hasToolCalls).toBe(true);
    expect(withoutReplyBlocks(reply.slice(0, tag), [bash])).toBe("");
    expect(fabricatedToolResponseAt(reply, [bash])).toBe(-1);
    // When a real call and its invented result follow that tilde block, the earlier tag is skipped and the later one cuts.
    const withCall = reply + "\n\n```bash\nls\n```\n<tool_response>invented</tool_response>";
    expect(fabricatedToolResponseAt(withCall, [bash])).toBe(withCall.lastIndexOf("<tool_response"));
    // Without the option the reply is read as it is, and the head holds the call.
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "");
    expect(fabricatedToolResponseAt(reply, [bash])).toBe(tag);
  });

  it("handles repeated tags inside a reply block in linear time and still cuts after a closing result tag", async () => {
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    const json = '{"tool":"reply","arguments":{"text":"done"}}';
    const tildeJson = "```reply\nThe session went so:\n~~~\n" + json + "\n```\n" + "<tool_response>\nok\n</tool_response>\n".repeat(2000) + "~~~";
    const tildeBash = "```reply\n~~~\n```\n```bash\nls\n```\n```\n" + "<tool_response>\nok\n</tool_response>\n".repeat(2000) + "~~~";
    const overReplyCap = "```reply\n```\n```bash\nls\n```\n```\n" + "<tool_response>x</tool_response>\n".repeat(2000) + "```reply\na\n```\n".repeat(64);
    const tildeOpenBash = "```reply\n~~~\n```\n```bash\nls\n```\n```\n```bash\n" + "  </invoke>\n<tool_response>\n".repeat(2000) + "~~~";
    const t0 = performance.now();
    expect(fabricatedToolResponseAt(tildeJson, [bash])).toBe(-1);
    expect(fabricatedToolResponseAt(tildeBash, [bash])).toBe(-1);
    expect(fabricatedToolResponseAt(overReplyCap, [bash])).toBe(-1);
    expect(fabricatedToolResponseAt(tildeOpenBash, [bash])).toBe(-1);
    expect(performance.now() - t0).toBeLessThan(250);
    // Once a closing </tool_response> closes an earlier unclosed result tag across a fence, the next tag cuts.
    const acrossFence = "```reply\nhi\n```\n<tool_response>\n{\"tool\":\"bash\",\"arguments\":{\"command\":\"ls\"}}\n```\nsome text\n<tool_response>1\n</tool_response>\n<tool_response>2";
    expect(fabricatedToolResponseAt(acrossFence, [bash])).toBe(acrossFence.lastIndexOf("<tool_response"));
  });

  it("takes a reply with a block of 130,000 lines", async () => {
    const { withoutReplyBlocks, unwrapReplyBlocks } = await import("./tools.js");
    vi.stubEnv("M365_INJECT_REPLY_TOOL", "1");
    // The lines of a block are not passed on as the arguments of one call, which fails above about 125,000.
    const long = "```bash\n" + "\n".repeat(130_000) + "```";
    expect(withoutReplyBlocks(long, [bash])).toBe(long);
    expect(unwrapReplyBlocks("```reply\n" + "x\n".repeat(130_000) + "```", [bash])).toBe("x\n".repeat(130_000).slice(0, -1));
  });
});

describe("truncateAtFabricatedToolResponse (a self-written <tool_response> is a stop sequence)", () => {
  const bash = { type: "function" as const, function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } };
  // Shape of a Sonnet 4.6 fix-bug turn (Sep 28 bench): a real action, then an
  // INVENTED result, then more actions built on the invention — 3-4 fences in
  // the 13 turns the document guard returned as prose in that run.
  const fabricated = "\n```bash\nls -la && cat check.py && cat calc.py\n```\n\n<tool_response>\ntotal 20\ndrwxr-xr-x 1 user user 4096 .\n-rw-r--r-- 1 user user 30 calc.py\ndef add(a, b):\n    return a - b\n</tool_response>\n\nThe bug is the minus sign. Fixing it:\n\n```bash\nsed -i 's/a - b/a + b/' calc.py\n```\n\n<tool_response>\n</tool_response>\n\n```bash\ncat calc.py\n```\n\n<tool_response>\ndef add(a, b):\n    return a + b\n</tool_response>\n\n```bash\npython3 check.py\n```\n\n<tool_response>\nOK\n</tool_response>\n\nFixed — check.py prints OK.";

  it("keeps the real action and drops the invented result and everything after it", async () => {
    const { truncateAtFabricatedToolResponse, parseToolCalls, isProseDocument } = await import("./tools.js");
    const cut = truncateAtFabricatedToolResponse(fabricated, [bash]);
    expect(cut).toBe("\n```bash\nls -la && cat check.py && cat calc.py\n```");
    const parsed = parseToolCalls(cut, [bash]);
    expect(parsed.toolCalls).toHaveLength(1);
    expect(JSON.parse(parsed.toolCalls[0].function.arguments).command).toBe("ls -la && cat check.py && cat calc.py");
    expect(isProseDocument(parsed)).toBe(false);
  });

  it("is why the turn used to be lost: untruncated, the document guard swallows it", async () => {
    const { parseToolCalls, isProseDocument } = await import("./tools.js");
    expect(isProseDocument(parseToolCalls(fabricated, [bash]))).toBe(true);
  });

  it("skips an earlier tag before a call and stops at the first result after it", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    const head = "Results use <tool_response>.\n\n```bash\nls\n```";
    const reply = head + "\n<tool_result>invented</tool_result>\n<tool_response>more";
    expect(truncateAtFabricatedToolResponse(head, [bash])).toBe(head);
    expect(truncateAtFabricatedToolResponse(reply, [bash])).toBe(head);
    expect(truncateAtFabricatedToolResponse(reply)).toBe(head);
  });

  it("skips a tag inside a tool call body and still cuts at a result after the call", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    const call = '```bash\necho "<tool_response>x</tool_response>"\n```';
    expect(truncateAtFabricatedToolResponse(call, [bash])).toBe(call);
    expect(truncateAtFabricatedToolResponse(call + "\n<tool_response>invented</tool_response>", [bash])).toBe(call);
  });

  it("skips an earlier mention before an unclosed tool call ended by a native closer", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    const head = "Results use <tool_response>.\n\n```bash\nls\n</invoke>";
    expect(truncateAtFabricatedToolResponse(head + "\n<tool_response>invented</tool_response>", [bash])).toBe(head);
    // Even if a stray closing fence appears after the invented result.
    expect(truncateAtFabricatedToolResponse(head + "\n<tool_response>invented</tool_response>\n```", [bash])).toBe(head);
    // Nested inside an unclosed non-tool fence (#139).
    const nested = "Results use <tool_response>.\n\n```python\nx = 1\n```bash\nls\n</invoke>";
    expect(truncateAtFabricatedToolResponse(nested + "\n<tool_response>invented</tool_response>", [bash])).toBe(nested);
    expect(truncateAtFabricatedToolResponse(nested + "\n<tool_response>invented</tool_response>\n```", [bash])).toBe(nested);
  });

  it("does not cut inside a closed non-tool block with a glued closer and embedded example", async () => {
    const { truncateAtFabricatedToolResponse, parseToolCalls } = await import("./tools.js");
    const block = "```markdown\nExample: echo hi```\n```bash\nls\n```\n<tool_response>ex</tool_response>\n```";
    const withLead = "Results use <tool_response>.\n\n" + block;
    expect(parseToolCalls(block, [bash]).hasToolCalls).toBe(false);
    expect(parseToolCalls(withLead, [bash]).hasToolCalls).toBe(false);
    expect(truncateAtFabricatedToolResponse(block, [bash])).toBe(block);
    expect(truncateAtFabricatedToolResponse(withLead, [bash])).toBe(withLead);
  });

  it("handles indented unclosed tool calls with native-closer trailers", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    const withParam = '  ```bash\n  ls\n  </invoke>\n  <parameter name="command">ls';
    expect(truncateAtFabricatedToolResponse(withParam + "\n<tool_response>invented</tool_response>", [bash])).toBe(withParam);
    const withSymbol = "    ```bash\n    ls\n    </invoke>\n    ∂";
    expect(truncateAtFabricatedToolResponse(withSymbol + "\n<tool_response>invented</tool_response>", [bash])).toBe(withSymbol);
    const withBlankAndSymbol = "    ```bash\n    ls\n    </invoke>\n    \n    ∂";
    expect(truncateAtFabricatedToolResponse(withBlankAndSymbol + "\n<tool_response>invented</tool_response>", [bash])).toBe(withBlankAndSymbol);
    const crlf = '  ```bash\r\n  ls\r\n  </invoke>\r\n  <parameter name="command">ls';
    expect(truncateAtFabricatedToolResponse(crlf + "\r\n<tool_response>invented</tool_response>", [bash])).toBe(crlf);
    const afterMention = "Results use <tool_response>.\n\n" + withParam;
    expect(truncateAtFabricatedToolResponse(afterMention + "\n<tool_response>invented</tool_response>", [bash])).toBe(afterMention);
  });

  it("keeps calls intact when cutting at a tag would break a prose-glued or internal glued closer", async () => {
    const { truncateAtFabricatedToolResponse, parseToolCalls } = await import("./tools.js");
    const edit = { type: "function" as const, function: { name: "edit_file", description: "edit", parameters: { type: "object", properties: { path: { type: "string" }, old: { type: "string" }, new: { type: "string" } }, required: ["path", "old", "new"] } } };
    // Splitting a prose-glued closer after 1–2 words would leave fewer than 3 words and drop the call.
    const oneWord = "```bash\nls\n```Done <tool_response>invented</tool_response> here";
    const twoWords = "```bash\nls\n```Result is <tool_response>invented</tool_response> here";
    expect(truncateAtFabricatedToolResponse(oneWord, [bash])).toBe(oneWord);
    expect(truncateAtFabricatedToolResponse(twoWords, [bash])).toBe(twoWords);
    expect(parseToolCalls(truncateAtFabricatedToolResponse(oneWord, [bash]), [bash]).hasToolCalls).toBe(true);
    // A later tag on the next line leaves the prose-glued closer line whole, so it still cuts.
    expect(truncateAtFabricatedToolResponse(oneWord + "\n<tool_response>more</tool_response>", [bash])).toBe(oneWord);
    // 0 or 3+ words ahead of the tag keep the closer valid (bare or prose).
    expect(truncateAtFabricatedToolResponse("```bash\nls\n```<tool_response>invented</tool_response> and more words", [bash])).toBe("```bash\nls\n```");
    expect(truncateAtFabricatedToolResponse("```bash\nls\n```The result is <tool_response>invented</tool_response> here", [bash])).toBe("```bash\nls\n```The result is");
    // A closed edit_file with a glued closer ahead of SEARCH/REPLACE must not cut and lose SEARCH/REPLACE.
    const gluedBeforeSr = "```edit_file\npath: a.txt\nold```\n<<<<<<< SEARCH\nold\n=======\nnew\n>>>>>>> REPLACE\n</invoke>\n<tool_response>invented</tool_response>\n```";
    expect(truncateAtFabricatedToolResponse(gluedBeforeSr, [edit])).toBe(gluedBeforeSr);
    expect(parseToolCalls(truncateAtFabricatedToolResponse(gluedBeforeSr, [edit]), [edit]).hasToolCalls).toBe(true);
    // Glued closer after SEARCH/REPLACE, or inside an open heredoc, still cuts cleanly.
    const gluedAfterSr = "```edit_file\npath: a.txt\n<<<<<<< SEARCH\nold\n=======\nnew\n>>>>>>> REPLACE\nnote```\n</invoke>";
    expect(truncateAtFabricatedToolResponse(gluedAfterSr + "\n<tool_response>invented</tool_response>\n```", [edit])).toBe(gluedAfterSr);
    const heredocGlued = "```bash\ncat <<'EOF'\nline```\nEOF\n</invoke>";
    expect(truncateAtFabricatedToolResponse(heredocGlued + "\n<tool_response>invented</tool_response>\n```", [bash])).toBe(heredocGlued);
    // Cutting `<tool_response>` off ` ```<tool_response>...` must not close a nested tool fence or undo an earlier glued fallback.
    const nestedBare = "```python\n```bash\nls</bash>\n```<tool_response>a</tool_response> and more words";
    expect(fabricatedToolResponseAt(nestedBare, [bash], [bash])).toBe(-1);
    const gluedUndone = "    ```\n    \necho hi```\n    ```bash\n<tool_response>x</tool_response>\n  ls\n```\n```<tool_response>a</tool_response> and more words\n</invoke>\n    ```";
    expect(fabricatedToolResponseAt(gluedUndone, [bash], [bash])).toBe(-1);
  });

  it("handles repeated <tool_response> tags without a preceding call in linear time", async () => {
    const edit = { type: "function" as const, function: { name: "edit_file", description: "edit", parameters: { type: "object", properties: { path: { type: "string" }, old: { type: "string" }, new: { type: "string" } }, required: ["path", "old", "new"] } } };
    const plain = "<tool_response>\n".repeat(2000);
    const closedNested = "```python\n```bash\nls\n```\n" + "</invoke>\n<tool_response>\n".repeat(1000);
    const indentedCloser = "```bash\n" + "  </invoke>\n<tool_response>\n".repeat(2000);
    const editLateSr = "```edit_file\npath: a.txt\n" + "</invoke>\n<tool_response>\n".repeat(2000) + "<<<<<<< SEARCH\na\n=======\nb\n>>>>>>> REPLACE\n";
    const t0 = performance.now();
    expect(fabricatedToolResponseAt(plain, [bash], [bash])).toBe(-1);
    expect(fabricatedToolResponseAt(closedNested, [bash], [bash])).toBe(-1);
    expect(fabricatedToolResponseAt(indentedCloser, [bash], [bash])).toBe(-1);
    expect(fabricatedToolResponseAt(editLateSr, [edit], [edit])).toBe(-1);
    expect(performance.now() - t0).toBeLessThan(250);
  });

  it("also stops at a <tool_result> tag", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    expect(truncateAtFabricatedToolResponse("```bash\nls\n```\n<tool_result>\nx\n</tool_result>", [bash])).toBe("```bash\nls\n```");
  });

  it("leaves text alone when no tool call precedes the tag", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    const prose = "Tool output arrives in a <tool_response> block, which I then read.";
    expect(truncateAtFabricatedToolResponse(prose, [bash])).toBe(prose);
    // a ```python illustration is not a call to one of the request's tools
    const illustration = "Example:\n```python\nprint(1)\n```\nthen a <tool_response> comes back.";
    expect(truncateAtFabricatedToolResponse(illustration, [bash])).toBe(illustration);
  });

  it("is a no-op without the tag", async () => {
    const { truncateAtFabricatedToolResponse } = await import("./tools.js");
    const plain = "```bash\nls -la\n```";
    expect(truncateAtFabricatedToolResponse(plain, [bash])).toBe(plain);
  });
});

describe("isProseDocument with the reply text: a reply that OPENS with a tool call is an action", () => {
  const tools: ToolDef[] = [
    { type: "function" as const, function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } },
    { type: "function" as const, function: { name: "write_file", description: "write", parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } }, required: ["path", "content"] } } },
  ];
  // Shape of a live Sonnet 4.6 turn (Sep 28, fizzbuzz): the right two actions,
  // then a change of heart and a markdown answer. The old guard judged the
  // whole reply, called it a document, and discarded the correct write_file.
  const actionThenEssay = "\n```write_file\npath: fizzbuzz.py\n\nfor i in range(1, 16):\n    print(i)\n```\n\n```bash\npython3 fizzbuzz.py\n```\n\nI notice this appears to be a system-level automated agent prompt embedded in a user message. I want to be transparent: I'm **Microsoft Copilot**, a conversational AI assistant.\n\n---\n\n## fizzbuzz.py\n\n```python\nfor i in range(1, 16):\n    print(i)\n```\n\n## Expected Output\n\n```\n1\n2\nFizz\n```\n\nYou can save this to `fizzbuzz.py` and run it locally.";

  it("executes the opening action instead of discarding it", () => {
    const parsed = parseToolCalls(actionThenEssay, tools);
    expect(isProseDocument(parsed)).toBe(true); // the old, whole-text verdict
    expect(isProseDocument(parsed, actionThenEssay, tools)).toBe(false);
    expect(parsed.toolCalls[0].function.name).toBe("write_file");
  });

  it("treats a flailing multi-fence reply that opens with `ls` as an action too", () => {
    const flail = "```bash\nls -la\n```\n\n```bash\nls -la && cat check.py\n```\n\nLet me use the actual shell tools to investigate:\n\n```bash\ncat calc.py\n```\n\nThe `python_execution` tool runs in a sandbox environment.\n```bash\nfind . -name check.py\n```\n\n```bash\npwd\n```";
    expect(isProseDocument(parseToolCalls(flail, tools), flail, tools)).toBe(false);
  });

  it("still flags the F15 README documents — their heading comes before any fence", () => {
    const readme = "Here's a simplified README:\n\n# my-tool\nA thing that does stuff.\n\n## Install\n```bash\npnpm install && pnpm build\n```\n\n## Run\n```bash\npnpm run proxy 4141\n```\nThat should be everything you need to get going quickly.";
    expect(isProseDocument(parseToolCalls(readme, tools), readme, tools)).toBe(true);
    const doc = "Here's a simplified README:\n\n## Install\n```bash\npnpm install\n```\n\n## Run\n```bash\npnpm start\n```";
    expect(isProseDocument(parseToolCalls(doc, tools), doc, tools)).toBe(true);
  });

  it("still flags a document whose example code comes before its first tool fence", () => {
    const doc = "Example:\n```python\nprint(1)\n```\n\n```bash\npip install x\n```\n\n```bash\npython3 app.py\n```\n\n## Notes\nThat's all there is to it, really. " + "x".repeat(300);
    expect(isProseDocument(parseToolCalls(doc, tools), doc, tools)).toBe(true);
  });

  it("falls through to the old rule when the preamble is a long intro", () => {
    const intro = "A".repeat(210) + "\n\n```bash\nls\n```\n\n## Next\n```bash\ncat a\n```";
    expect(isProseDocument(parseToolCalls(intro, tools), intro, tools)).toBe(true);
  });

  it("keeps Claude's one-line lead-in style an action", () => {
    const claude = "I'll start by exploring the project structure.\n\n```bash\nls -la\n```\n\n```bash\ncat check.py\n```";
    expect(isProseDocument(parseToolCalls(claude, tools), claude, tools)).toBe(false);
  });

  it("textAfterFirstToolCall returns the tail after the first real call", async () => {
    const { textAfterFirstToolCall } = await import("./tools.js");
    expect(textAfterFirstToolCall("```bash\nls\n```\n\nand then more", tools)).toBe("and then more");
    expect(textAfterFirstToolCall("```bash\nls\n```", tools)).toBe("");
    expect(textAfterFirstToolCall("no calls here", tools)).toBe("");
    expect(textAfterFirstToolCall("```python\nx\n```\n```bash\nls\n```\ntail", tools)).toBe("tail");
  });
});

describe("transcript style (which tags wrap the framing and harness system prompts)", () => {
  // Claude Sonnet 5 reads a `<system>` block inside a user turn as a forged
  // system prompt and ignores the framing it carries (docs §21). The Sonnet 5
  // variants therefore label text by its real source; every other variant
  // must keep the historical tags byte-for-byte.
  const tools = [
    { type: "function" as const, function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } },
  ];
  const msgs = [
    { role: "system", content: "You are an autonomous coding agent." },
    { role: "user", content: "fix the bug" },
  ];

  it("keeps <system> tags for baseline — the bench-tuned default is unchanged", async () => {
    const { formatMessages } = await import("./tools.js");
    const out = formatMessages(msgs, tools, undefined, undefined, "baseline");
    expect(out).toMatch(/^<system>\nYou are the execution core/);
    expect(out).toContain("<system>\nYou are an autonomous coding agent.\n</system>");
    expect(out).not.toContain("harness_");
  });

  it("never emits a <system> tag for the user-voice variants", async () => {
    const { formatMessages } = await import("./tools.js");
    for (const v of ["honest", "terse_user", "relay", "relay_batch", "relay_answer"]) {
      const out = formatMessages(msgs, tools, undefined, undefined, v);
      expect(out).not.toContain("<system>");
      expect(out).toContain("<harness_system_prompt>\nYou are an autonomous coding agent.\n</harness_system_prompt>");
      expect(out).toContain("```bash"); // shell-routing survives
      expect(out).toContain("<user>\nfix the bug\n</user>");
    }
  });

  it("retag changes only the wrapper, not the baseline text inside it", async () => {
    const { formatMessages, formatToolDefinitions } = await import("./tools.js");
    const out = formatMessages(msgs, tools, undefined, undefined, "retag");
    expect(out).toContain(`<harness_instructions>\n${formatToolDefinitions(tools, "baseline")}\n</harness_instructions>`);
    expect(out).not.toContain("<system>");
  });

  it("tells the model its built-in sandbox is the wrong machine in every user-voice variant", async () => {
    const { formatToolDefinitions } = await import("./tools.js");
    for (const v of ["honest", "terse_user", "relay", "relay_batch", "relay_answer"]) {
      expect(formatToolDefinitions(tools, v)).toMatch(/sandbox/);
    }
  });
});
