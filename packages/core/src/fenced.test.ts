import { afterEach, describe, it, expect } from "vitest";
import {
  deriveFencedSpec,
  renderFencedCall,
  parseFencedToolCalls,
  findFirstToolFence,
  fencedExampleSpans,
  unreadableToolFence,
  buildSpecMap,
  formatFencedToolDefinitions,
  findShellTool,
  findRecognizedShellTool,
  hostPlatformNote,
  shellDialect,
  findWriteTool,
  longHeredocAsWrite,
  longCommandAsScript,
  harnessWorkingDirectory,
  strippedTypeMember,
  currentFramingVariant,
  defaultFramingForTone,
  defaultFramingForModel,
  transcriptStyleForVariant,
  codeModeShellScript,
  unwrapCodeModeShellScript,
  unwrapToolTextBlocks,
  withToolTextOpenersAlone,
  unreadableToolFenceAt,
  textAroundToolCalls,
  fencedCallNames,
  type LeftOutBlock,
} from "./fenced.js";
import type { ToolDef } from "./tools.js";

describe("fencedExampleSpans", () => {
  it("keeps nested examples whole and includes an unfinished last block", () => {
    const first = "```markdown\r\n```sh\r\necho hello\r\n```\r\n```";
    const last = "~~~text\r\n[1](https://example.com)";
    const text = "First:\r\n" + first + "\r\nNext:\r\n" + last;
    expect(fencedExampleSpans(text).map(({ start, end }) => text.slice(start, end))).toEqual([first, last]);
  });
});

const bash: ToolDef = {
  type: "function",
  function: {
    name: "bash",
    description: "Run a shell command.",
    parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] },
  },
};
// A harness whose shell really is PowerShell, and one that declares nothing.
const powershell: ToolDef = {
  type: "function",
  function: {
    name: "shell",
    description: "Run a PowerShell command.",
    parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] },
  },
};
const unlabelledShell: ToolDef = {
  type: "function",
  function: {
    name: "run_terminal_cmd",
    description: "Run a command.",
    parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] },
  },
};
const readFile: ToolDef = {
  type: "function",
  function: {
    name: "read_file",
    description: "Read a file.",
    parameters: { type: "object", properties: { path: { type: "string" } }, required: ["path"] },
  },
};
const writeFile: ToolDef = {
  type: "function",
  function: {
    name: "write_file",
    description: "Write a file.",
    parameters: {
      type: "object",
      properties: { path: { type: "string" }, content: { type: "string" } },
      required: ["path", "content"],
    },
  },
};
const editFile: ToolDef = {
  type: "function",
  function: {
    name: "edit_file",
    description: "Replace text.",
    parameters: {
      type: "object",
      properties: { path: { type: "string" }, old: { type: "string" }, new: { type: "string" } },
      required: ["path", "old", "new"],
    },
  },
};

const ALL = [bash, readFile, writeFile, editFile];
const specs = buildSpecMap(ALL);

describe("deriveFencedSpec", () => {
  it("maps a single-param tool's param to the body", () => {
    const s = deriveFencedSpec(readFile);
    expect(s.bodyParam).toBe("path");
    expect(s.headerParams).toEqual([]);
  });

  it("recognizes a named body param and keeps the rest as headers", () => {
    const s = deriveFencedSpec(writeFile);
    expect(s.bodyParam).toBe("content");
    expect(s.bodyRequired).toBe(true);
    expect(s.headerParams).toEqual(["path"]);
  });

  it("leaves bodyRequired unset when the body parameter is optional", () => {
    const optionalWrite: ToolDef = {
      type: "function",
      function: {
        name: "note",
        parameters: {
          type: "object",
          properties: { path: { type: "string" }, content: { type: "string" } },
          required: ["path"],
        },
      },
    };
    const s = deriveFencedSpec(optionalWrite);
    expect(s.bodyParam).toBe("content");
    expect(s.bodyRequired).toBeUndefined();
  });

  it("detects an old/new pair as a SEARCH/REPLACE edit", () => {
    const s = deriveFencedSpec(editFile);
    expect(s.editPair).toEqual({ search: "old", replace: "new" });
    expect(s.bodyParam).toBeUndefined();
    expect(s.headerParams).toEqual(["path"]);
  });
});

describe("renderFencedCall", () => {
  it("renders a body-only call with no header", () => {
    const out = renderFencedCall(deriveFencedSpec(bash), { command: "ls -la" });
    expect(out).toBe("```bash\nls -la\n```");
  });

  it("renders header + body separated by a blank line", () => {
    const out = renderFencedCall(deriveFencedSpec(writeFile), { path: "a.py", content: "print(1)" });
    expect(out).toBe("```write_file\npath: a.py\n\nprint(1)\n```");
  });

  it("renders an edit as SEARCH/REPLACE", () => {
    const out = renderFencedCall(deriveFencedSpec(editFile), { path: "a.py", old: "x", new: "y" });
    expect(out).toBe("```edit_file\npath: a.py\n<<<<<<< SEARCH\nx\n=======\ny\n>>>>>>> REPLACE\n```");
  });
});

describe("parseFencedToolCalls", () => {
  function argsOf(text: string, n = 0) {
    const { calls } = parseFencedToolCalls(text, specs);
    return { calls, args: calls[n] ? JSON.parse(calls[n].function.arguments) : null };
  }

  it("parses a body-only bash call", () => {
    const { calls, args } = argsOf("```bash\nls -la\n```");
    expect(calls).toHaveLength(1);
    expect(calls[0].function.name).toBe("bash");
    expect(args).toEqual({ command: "ls -la" });
  });

  it("round-trips a write_file with a multi-line body", () => {
    const content = "def f():\n    return 1\n\nprint(f())";
    const rendered = renderFencedCall(deriveFencedSpec(writeFile), { path: "f.py", content });
    const { args } = argsOf(rendered);
    expect(args).toEqual({ path: "f.py", content });
  });

  it("round-trips an edit_file SEARCH/REPLACE", () => {
    const rendered = renderFencedCall(deriveFencedSpec(editFile), {
      path: "app.py",
      old: "debug = False",
      new: "debug = True",
    });
    const { args } = argsOf(rendered);
    expect(args).toEqual({ path: "app.py", old: "debug = False", new: "debug = True" });
  });

  it("parses a header body even without the blank separator", () => {
    const { args } = argsOf("```write_file\npath: f.py\nprint(1)\n```");
    expect(args).toEqual({ path: "f.py", content: "print(1)" });
  });

  it("ignores an illustration fence whose lang is not a tool", () => {
    const { calls, leftover } = parseFencedToolCalls("```python\nprint('hi')\n```", specs);
    expect(calls).toHaveLength(0);
    expect(leftover).toContain("print('hi')");
  });

  it("strips matched fences from leftover but keeps real prose", () => {
    const { calls, leftover } = parseFencedToolCalls("Here you go:\n```bash\nls\n```", specs);
    expect(calls).toHaveLength(1);
    expect(leftover).toContain("Here you go");
    expect(leftover).not.toContain("ls\n```");
  });

  it("parses multiple fenced calls", () => {
    const { calls } = parseFencedToolCalls("```read_file\na\n```\n```read_file\nb\n```", specs);
    expect(calls).toHaveLength(2);
  });

  // The model nests same-length fences and means them as nested. The old regex
  // closed the outer fence on the backticks that OPEN the first inner ```bash, so
  // inner examples 2..N surfaced at top level and were executed.
  it("never executes ```bash examples nested inside a prose document", () => {
    const doc = [
      "Here is the summary, ready to save as ozet.md:", "", "```markdown", "# Summary", "",
      "```bash", "echo ONE", "```", "", "```bash", "rm -rf /tmp/demo", "```", "",
      "```bash", "echo THREE", "```", "```",
    ].join("\n");
    const { calls, leftover } = parseFencedToolCalls(doc, specs);
    expect(calls).toHaveLength(0);
    expect(leftover).toContain("rm -rf /tmp/demo"); // stays prose
  });

  it("carries a write_file body that itself contains balanced fences", () => {
    const body = ["# Readme", "", "```bash", "pnpm install", "```", "", "Done."].join("\n");
    const { calls } = parseFencedToolCalls(`\`\`\`write_file\npath: README.md\n\n${body}\n\`\`\``, specs);
    expect(calls).toHaveLength(1);
    expect(JSON.parse(calls[0].function.arguments)).toEqual({ path: "README.md", content: body });
  });

  // The baseline framing teaches `cat > f <<'EOF'` for writing files. Writing a
  // Markdown file that contains code fences that way used to be cut at the first
  // inner fence — the old closer matched the backticks opening "```bash" — so the
  // shell got `cat > ozet.md <<'EOF'\n# Title` and an unterminated heredoc.
  it("keeps a heredoc that writes a fenced Markdown file intact", () => {
    const heredoc = ["cat > ozet.md <<'EOF'", "# Title", "", "```bash", "pnpm install", "```", "EOF"].join("\n");
    const { calls } = parseFencedToolCalls(`\`\`\`bash\n${heredoc}\n\`\`\``, specs);
    expect(calls).toHaveLength(1);
    expect(JSON.parse(calls[0].function.arguments).command).toBe(heredoc);
  });

  it("still parses top-level calls that follow a nested document", () => {
    const text = "```markdown\n```bash\necho x\n```\n```\n```bash\nls\n```";
    const { calls } = parseFencedToolCalls(text, specs);
    expect(calls.map((c) => JSON.parse(c.function.arguments).command)).toEqual(["ls"]);
  });

  // Shapes the pre-scanner regex accepted, so a call the model already got
  // through must not now vanish into prose: the model would read the empty turn
  // as "I have no tools".
  it("still parses a call whose closing fence is glued to the command", () => {
    const { calls } = parseFencedToolCalls("```bash\nls -la```", specs);
    expect(calls.map((c) => JSON.parse(c.function.arguments).command)).toEqual(["ls -la"]);
  });

  it("still parses a call whose opening fence follows prose on the same line", () => {
    const { calls, leftover } = parseFencedToolCalls("Running it: ```bash\nls -la\n```", specs);
    expect(calls.map((c) => JSON.parse(c.function.arguments).command)).toEqual(["ls -la"]);
    expect(leftover.trim()).toBe("Running it:");
  });

  it("drops an edit fence missing SEARCH/REPLACE markers", () => {
    const { calls } = parseFencedToolCalls("```edit_file\npath: a.py\njust some text\n```", specs);
    expect(calls).toHaveLength(0);
  });

  it("handles a body that contains colon-prefixed lines (not misread as headers)", () => {
    const content = "note: this is body text\nmore: lines";
    const rendered = renderFencedCall(deriveFencedSpec(writeFile), { path: "n.txt", content });
    const { args } = argsOf(rendered);
    expect(args.content).toBe(content);
  });
});

// Opus ends some fenced calls with its native function-call closer (docs §24 F56).
// These are the replies it actually sent on the count-lines task, verbatim.
// Every shape here is one a model writes; each used to drop the call or change
// it. A dropped call ends the harness's turn and reads to the model as having
// no tools, so what can be read without guessing is read, and the rest is
// reported (unreadableToolFence) for the caller to ask again.
describe("fence shapes the models write", () => {
  const cmds = (text: string, s = specs) => parseFencedToolCalls(text, s).calls.map((c) => JSON.parse(c.function.arguments));

  it("reads a tool name in any case when only one tool has it", () => {
    expect(cmds("```Bash\nls -la\n```")).toEqual([{ command: "ls -la" }]);
    expect(cmds("```WRITE_FILE\npath: a.md\n\nhi\n```")).toEqual([{ path: "a.md", content: "hi" }]);
    // Two tools whose names differ only in case: not guessed.
    const two = buildSpecMap([readFile, { ...readFile, function: { ...readFile.function, name: "Read_File" } }]);
    expect(cmds("```READ_FILE\npath: a.md\n```", two)).toEqual([]);
  });

  it("reads a space before the info word, and ignores what follows it", () => {
    expect(cmds("``` bash\nls -la\n```")).toEqual([{ command: "ls -la" }]);
    expect(cmds('```bash title="list"\nls -la\n```')).toEqual([{ command: "ls -la" }]);
  });

  it("reads tilde fences, whose body may hold backtick fences", () => {
    expect(cmds("~~~bash\nls -la\n~~~")).toEqual([{ command: "ls -la" }]);
    const readme = "# Notes\n\n```bash\nnpm test\n```";
    expect(cmds(`~~~write_file\npath: README.md\n\n${readme}\n~~~`)).toEqual([{ path: "README.md", content: readme }]);
  });

  it("closes a longer fence only with one at least as long (it used to leave a backtick in the command)", () => {
    expect(cmds("````bash\nls -la\n````")).toEqual([{ command: "ls -la" }]);
    const body = "intro\n```\nnot a closer here\n```";
    expect(cmds(`\`\`\`\`write_file\npath: a.md\n\n${body}\n\`\`\`\``)).toEqual([{ path: "a.md", content: body }]);
  });

  it("takes an indented block's body without the opener's indentation", () => {
    expect(cmds("1. List the files:\n\n   ```bash\n   ls -la\n   ```")).toEqual([{ command: "ls -la" }]);
    expect(cmds("- Save it:\n  ```write_file\n  path: a.py\n\n  def f():\n      return 1\n  ```")).toEqual([
      { path: "a.py", content: "def f():\n    return 1" },
    ]);
  });

  it("keeps the call after an example whose language has symbols in its name (```c++)", () => {
    expect(cmds("Example:\n```c++\nint main() {}\n```\n```bash\nls -la\n```")).toEqual([{ command: "ls -la" }]);
  });

  it("reads CRLF line endings", () => {
    expect(cmds("```bash\r\nls -la\r\n```")).toEqual([{ command: "ls -la" }]);
  });

  it("reads a closer with the next sentence glued to it", () => {
    // Real replies (3 of 1,153 whole ones in the logs), every one a dropped call.
    expect(cmds("```read_file\nSKILL.md\n```Raporu hazırlayabilmem için önce yönergeleri incelemem gerekiyor.")).toEqual([{ path: "SKILL.md" }]);
    expect(cmds("```bash\nls -la\n``` and that's it")).toEqual([{ command: "ls -la" }]);
    expect(cmds("```bash\ncommand -v pandoc\n```Word belgesi oluşturamıyorum, ama `notlar.md` hazır.")).toEqual([{ command: "command -v pandoc" }]);
  });

  it("uses a glued closer only when nothing else closes the block, so a body line ending in ``` isn't cut", () => {
    const body = "Use `x` like this: ```inline```\nmore text";
    expect(cmds(`\`\`\`write_file\npath: a.md\n\n${body}\n\`\`\``)).toEqual([{ path: "a.md", content: body }]);
    // …and after a glued closer, the scan goes on.
    expect(cmds("```bash\nls -la```\n```bash\npwd\n```")).toEqual([{ command: "ls -la" }, { command: "pwd" }]);
  });

  it("doesn't take a nested opener for a closer in a block that never closes", () => {
    // A write cut short mid-document: nothing to run, and no truncated file written.
    expect(cmds("```write_file\npath: a.md\n\n# Title\n\n```python title=x\nprint(1)\n```\nmore")).toEqual([]);
  });

  // Review (#71): two cases where a fallback turned prose or partial input into a wrong call.
  it("never closes a block with a fallback closer inside an open heredoc (a truncated write)", () => {
    const cut = "```bash\ncat > README.md <<'EOF'\n# Title\n```Then run the following commands\nmake install";
    expect(cmds(cut)).toEqual([]); // main dropped it; it must not run `cat > README.md` on a cut body
    expect(unreadableToolFence(cut, specs)?.name).toBe("bash"); // asked again instead
    expect(cmds("```bash\ncat > a.md <<-EOF\n\t# Title\n\tEOF\necho done```")).toEqual([{ command: "cat > a.md <<-EOF\n\t# Title\n\tEOF\necho done" }]);
    expect(cmds("```bash\ncat > a.md <<EOF\n# Title```")).toEqual([]); // a glued closer counts the same
    expect(cmds("```bash\ncat <<<'x' > a\n```Then I will check the file contents.")).toEqual([{ command: "cat <<<'x' > a" }]);
  });

  // #196: a bare fence inside an open heredoc belongs to the heredoc text, not
  // to the outer tool fence.
  it("keeps a bare fence inside an open heredoc from cutting off the tool call (#196)", () => {
    for (const innerFence of ["```", "````"]) {
      const command = [
        "cat > SAMPLE.md <<'EOF'",
        "# Sample",
        innerFence,
        "wordcount notes.txt",
        innerFence,
        "After the block.",
        "EOF",
        "head -3 SAMPLE.md",
      ].join("\n");
      const text = `I will create the file.\n\n\`\`\`bash\n${command}\n\`\`\``;
      expect(cmds(text)).toEqual([{ command }]);
    }
    // Truncated heredoc with no closing delimiter must stay unclosed and ask again.
    const truncated = "```bash\ncat > README.md <<'EOF'\n# Title\n```\nwordcount notes.txt";
    expect(cmds(truncated)).toEqual([]);
    expect(unreadableToolFence(truncated, specs)?.name).toBe("bash");
    // Indented <<-EOF heredoc with a bare fence inside closes cleanly after \tEOF.
    const dashed = "cat > a.md <<-EOF\n\t# Title\n\t```\n\tline\n\t```\n\tEOF\necho done";
    expect(cmds(`\`\`\`bash\n${dashed}\n\`\`\``)).toEqual([{ command: dashed }]);
    // Non-tool blocks still close at a bare fence even if their text contains <<EOF.
    expect(cmds("```markdown\n<<'EOF'\n```\n```bash\nls\n```")).toEqual([{ command: "ls" }]);
  });

  // #202: repeated blocks with glued closers must scan linearly without recursing.
  it("scans repeated blocks with glued closers in linear time without overflowing the stack (#202)", () => {
    const unit = "```python\nprint(1)```\n";
    const repeatTo = (s: string, len: number) => s.repeat(Math.ceil(len / s.length));
    for (const n of [50_000, 100_000]) {
      const text = repeatTo(unit, n);
      const start = performance.now();
      expect(cmds(text)).toEqual([]);
      expect(performance.now() - start).toBeLessThan(1000);
    }
    // Scaling with trailing normal block, bare closer, unclosed longer opener,
    // and matched longer fence must stay linear as well.
    for (const n of [50_000, 100_000]) {
      const cases: Array<[string, Array<{ command: string }>]> = [
        [`${repeatTo(unit, n)}\`\`\`bash\necho ok\n\`\`\``, [{ command: "echo ok" }]],
        [`${repeatTo(unit, n)}\`\`\`\n`, []],
        [`${repeatTo(unit, n)}\`\`\`\`python\nx = 1\n`, []],
        [`${repeatTo(unit, n)}\`\`\`\`md\nhi\n\`\`\`\`\n`, []],
        [repeatTo("```python\nprint(1)\n``` and some trailing prose\n", n), []],
        [repeatTo("~~~python\nprint(1)\n~~~ and some trailing prose\n", n), []],
      ];
      for (const [text, expected] of cases) {
        const start = performance.now();
        expect(cmds(text)).toEqual(expected);
        expect(performance.now() - start).toBeLessThan(1000);
      }
      const doubled = `\`\`\`bash\necho 1\n${repeatTo("``````bash\necho 1\n", n)}`;
      const dStart = performance.now();
      expect(cmds(doubled)).toEqual([{ command: "echo 1" }]);
      expect(performance.now() - dStart).toBeLessThan(1000);
      const gluedBashBare = `${repeatTo("```bash\necho 1```\n", n)}\`\`\`\n`;
      const gStart = performance.now();
      expect(cmds(gluedBashBare).length).toBeGreaterThan(1000);
      expect(performance.now() - gStart).toBeLessThan(1000);
      // Mid-line glued closers followed by a trailing bare closer or normal block.
      const doubledBare = `\`\`\`bash\necho 1\n${repeatTo("``````bash\necho 1\n", n)}\`\`\`\n`;
      const dbStart = performance.now();
      expect(cmds(doubledBare)).toEqual([{ command: "echo 1" }]);
      expect(performance.now() - dbStart).toBeLessThan(500);
      const proseTickTrailing = `${repeatTo("```python\nprint(1)\n``` and some trailing prose\n", n)}\`\`\`bash\necho ok\n\`\`\``;
      const ptStart = performance.now();
      expect(cmds(proseTickTrailing)).toEqual([{ command: "echo ok" }]);
      expect(performance.now() - ptStart).toBeLessThan(500);
      const proseTildeTrailing = `${repeatTo("~~~python\nprint(1)\n~~~ and some trailing prose\n", n)}~~~bash\necho ok\n~~~`;
      const ptiStart = performance.now();
      expect(cmds(proseTildeTrailing)).toEqual([{ command: "echo ok" }]);
      expect(performance.now() - ptiStart).toBeLessThan(500);
      // Unclosed longer tool opener coexisting with a bare closer >= len.
      const unclosedToolTrailing = `${repeatTo(unit, n)}\`\`\`\`bash\necho ok\n\`\`\`\n`;
      const utStart = performance.now();
      expect(cmds(unclosedToolTrailing)).toEqual([]);
      expect(performance.now() - utStart).toBeLessThan(500);
      // More than 8 distinct (char, len, openIsTool) prefixes before repeated 11-backtick blocks.
      const eightPrefixes = [3, 4, 5, 6, 7, 8, 9, 10]
        .map((k) => `${"`".repeat(k)}python\nx${"`".repeat(k)}\n`)
        .join("");
      const unit11 = `${"`".repeat(11)}python\nprint(1)${"`".repeat(11)}\n`;
      const manyKeys = `${eightPrefixes}${repeatTo(unit11, n)}\`\`\`\n`;
      const mkStart = performance.now();
      expect(cmds(manyKeys)).toEqual([]);
      expect(performance.now() - mkStart).toBeLessThan(500);
      // Normal closed ~~~markdown block containing a 5-backtick opener before repeated glued blocks.
      const prefixMd = `~~~markdown\n\`\`\`\`\`python\n~~~\n`;
      const prefixedTrailing = `${prefixMd}${repeatTo(unit, n)}\`\`\`bash\necho ok\n\`\`\``;
      const pmStart = performance.now();
      expect(cmds(prefixedTrailing)).toEqual([{ command: "echo ok" }]);
      expect(performance.now() - pmStart).toBeLessThan(500);
    }
    // Earlier unpopped longer openers (inside ~~~markdown, glued, prose, or opensNext)
    // must not hide matched longer inner fences inside a later normally-closed block.
    const innerMdBlock = "```bash\necho a```\n````md\n```python\n```python\n````\n```";
    const expectedInner = [{ command: "echo a```\n````md\n```python\n```python\n````" }];
    expect(cmds(`~~~markdown\n\`\`\`\`\`python\n~~~\n${innerMdBlock}`)).toEqual(expectedInner);
    expect(cmds(`\`\`\`\`\`python\nx\`\`\`\`\`\n${innerMdBlock}`)).toEqual(expectedInner);
    expect(cmds(`\`\`\`\`\`This is five tick prose\n${innerMdBlock}`)).toEqual(expectedInner);
    expect(cmds(`\`\`\`bash\necho 1\n\`\`\`\`\`\`bash\necho a\`\`\`\n\`\`\`\`md\n\`\`\`python\n\`\`\`python\n\`\`\`\`\n\`\`\``)).toEqual([
      { command: "echo 1" },
      ...expectedInner,
    ]);
    // Outer-transition lookahead regressions: when an inner len-length tool opener
    // shifts `outer` from non-tool to tool, a following (len + 1) tool opener is unmatched.
    const phantom = [
      "```",
      "x```",
      "Running: ````python",
      "```bash",
      "````bash",
      "rm -rf /tmp/demo",
      "</invoke>",
    ].join("\n");
    expect(cmds(phantom)).toEqual([]);
    const dropped = [
      "```",
      "```bash and three words",
      "````bash",
      "````bash",
      "x````",
    ].join("\n");
    expect(cmds(dropped)).toEqual([{ command: "````bash\nx" }]);
    // A trailing bash call after repeated glued blocks still parses, and a
    // glued closer followed by a bare closer still lets the outer block close normally.
    const trailing = `${unit.repeat(20)}\`\`\`bash\necho ok\n\`\`\``;
    expect(cmds(trailing)).toEqual([{ command: "echo ok" }]);
    expect(cmds("```bash\necho a```\necho b\n```")).toEqual([{ command: "echo a```\necho b" }]);
    // A glued closer followed by an unclosed longer opener still keeps the
    // longer opener as top-level (matching the recursive EOF scan).
    expect(cmds("```python\nprint(1)```\n````python\nx = 1\n```bash\necho after\n```")).toEqual([]);
    // A glued closer inside a block that later closes with a matched longer
    // inner fence and bare outer closer still preserves the outer block.
    expect(cmds("```bash\necho a```\n````md\nhi\n````\necho b\n```")).toEqual([
      { command: "echo a```\n````md\nhi\n````\necho b" },
    ]);
    // A fast-path glued block preceding a MAX_RESCANS rescan must not be
    // re-scanned at higher rescans or truncated.
    const block0 = "````bash\n`````md\nhi\n`````\necho done````\n";
    const rescanUnit = ["~~~~~~x", "~~~~", "```", "~~~~~~~~bash", "```", "~~~~bash"];
    const rescanText = block0 + ["~~~~bash", ...Array(10).fill(rescanUnit).flat()].join("\n");
    expect(cmds(rescanText)[0]).toEqual({ command: "`````md\nhi\n`````\necho done" });
  });

  it("doesn't take a line that reads as prose for an opener, unless it names a tool", () => {
    expect(cmds("```Here is the plan for you\n1. List the files\n```bash\nls -la\n```")).toEqual([{ command: "ls -la" }]);
    expect(cmds("```bash run this one first\nls -la\n```")).toEqual([{ command: "ls -la" }]);
  });

  it("leaves inline code and a one-line fence inside prose alone", () => {
    expect(cmds("Run ```bash ls -la``` to see them, then tell me.")).toEqual([]);
  });

  // #139: CommonMark ends a ``` block at a ```` line, so a longer fence the model
  // nested in a shorter one closed the outer block early; the outer's own ```
  // then opened a block that held the call after it.
  it("nests a longer fence in a shorter one, so the outer block's own closer still closes it", () => {
    for (const run of ["````", "`````"]) {
      expect(cmds(`\`\`\`python\n${run}python\nx=1\n${run}\n\`\`\`\n\`\`\`bash\nprintf example\n\`\`\``)).toEqual([{ command: "printf example" }]);
    }
    // The same rule keeps a document's example an example (main ran it) and a write whole (main cut it).
    expect(cmds("```markdown\n# Doc\n````python\nx=1\n````\n```bash\nrm -rf build\n```\n```")).toEqual([]);
    const readme = "# Title\n````markdown\n```bash\nnpm i\n```\n````";
    expect(cmds(`\`\`\`write_file\npath: README.md\n\n${readme}\n\`\`\``)).toEqual([{ path: "README.md", content: readme }]);
  });

  it("keeps a heredoc that writes a four-backtick Markdown example whole (real replies, §67)", () => {
    // GPT-5.6 and GPT-5.5 Think Deeper wrote this in every real pi run that made the file with a heredoc.
    // Ended at the file's ```` line, the command ran without its EOF and the model spent a turn rewriting it.
    const command = [
      "mkdir -p docs && cat > docs/FORMAT.md <<'EOF'", "# Markdown Code Blocks", "",
      "When an example must show three-backtick fence syntax literally, wrap it in a longer fence:", "",
      "````markdown", "```python", "print(greet(\"team\"))", "```", "````", "",
      "The outer fence uses four backticks, so the inner block stays visible.", "EOF", "cat docs/FORMAT.md",
    ].join("\n");
    expect(cmds(`\`\`\`bash\n${command}\n\`\`\``)).toEqual([{ command }]);
  });

  it("reads a longer opener whose closer never comes as body, so the call around it still closes", () => {
    // Nested, the ```` line would leave the call open: asked about, with a reason that doesn't fit, and dropped.
    const command = "cat >> notes.md <<'EOF'\n````markdown\nEOF";
    expect(cmds(`\`\`\`bash\n${command}\n\`\`\``)).toEqual([{ command }]);
    expect(cmds("```write_file\npath: GUIDE.md\n\n````markdown\nhello\n```")).toEqual([{ path: "GUIDE.md", content: "````markdown\nhello" }]);
  });

  it("doesn't read a write whose closer is glued to the next call's opener (``````write_file)", () => {
    // Opus 4.8 (§67 F189). Read as body, the opener line became file text: main wrote the fence into the file.
    const text = "```write_file\npath: a.txt\n3000\n``````write_file\npath: a.txt\n8080\n```";
    expect(cmds(text)).toEqual([]);
    expect(unreadableToolFence(text, specs)).toEqual({ name: "write_file", reason: "its closing ``` never came on a line of its own" });
  });

  it("scans a glued repeat consistently and keeps a distinct next command", () => {
    const command = "ls -la";
    const first = `\`\`\`bash\n${command}\n`;
    const glued = `${first}\`\`\`\`\`\`bash\n${command}\n\`\`\``;
    expect(cmds(glued)).toEqual([{ command }]);
    expect(fencedCallNames(glued, specs)).toEqual(["bash"]);
    expect(findFirstToolFence(glued, specs)).toEqual({ start: 0, end: glued.length });

    expect(cmds(`${first}\`\`\`\`\`\`bash\n${command}\n\`\`\`\`\`\``)).toEqual([{ command }]);
    expect(cmds(`${first}\`\`\`\`\`\`bash\n${command}\n`)).toEqual([{ command }]);
    expect(cmds(`\`\`\`bash\n${command}\n\`\`\`\n\`\`\`bash\n${command}\n\`\`\``)).toEqual([
      { command },
      { command },
    ]);

    const different = `${first}\`\`\`\`\`\`bash\ncat notes.txt\n\`\`\``;
    expect(cmds(different)).toEqual([{ command: "ls -la" }, { command: "cat notes.txt" }]);
    expect(cmds(`\`\`\`bash\n${command}\n\`\`\`\n\`\`\`bash\ncat notes.txt\n\`\`\``)).toEqual([
      { command: "ls -la" },
      { command: "cat notes.txt" },
    ]);
    expect(cmds(`\`\`\`bash\nls -la</bash>\n\`\`\`\`\`\`bash\n${command}\n\`\`\``)).toEqual([{ command }]);
  });

  it("does not split an empty shell block or a glued-looking line inside a heredoc", () => {
    const empty = "```bash\n``````bash\nls -la\n```";
    expect(cmds(empty)).toEqual([]);

    const cut = "```bash\ncat > README.md <<'EOF'\n# Usage\n```python\nprint(1)\n``````bash\nnpm test\n```\nEOF\n```";
    expect(cmds(cut)).toEqual([]);
    expect(unreadableToolFence(cut, specs)?.name).toBe("bash");
  });

  it("reads a lone longer tool opener inside a call as body, unless its run holds a closer and an opener", () => {
    // Nested, the ````bash line left the call open, and the re-ask's reason didn't fit: the call's ``` did come.
    const command = "cat >> notes.md <<'EOF'\n````bash\nEOF";
    expect(cmds(`\`\`\`bash\n${command}\n\`\`\``)).toEqual([{ command }]);
    // Inside a block that isn't a tool, it is still the call after that block (#139), here ended by `</invoke>`.
    expect(cmds("```python\nx=1\n````bash\nls\n</invoke>")).toEqual([{ command: "ls" }]);
  });

  it("reads every longer opener that never closes as body in one more scan, not one scan per opener", () => {
    // One opener per scan, each scan a recursive call that held its stack: here 3,000 such lines exceeded the call
    // stack, and in node 1,000 took seconds and 10,000 used up the heap.
    const command = `cat > f.md <<'EOF'\n${"````markdown\n".repeat(3000)}EOF`;
    expect(cmds(`\`\`\`bash\n${command}\n\`\`\``)).toEqual([{ command }]);
    expect(cmds(Array(3000).fill("```bash\n````x\n```").join("\n"))).toHaveLength(3000);
  });

  it("stops nesting a longer opener after 8 scans, however the openers are arranged", () => {
    // Each scan here pushed one opener that the scan before read as body, one scan per repeat: 1,000 repeats took
    // 1.6 s to parse, and 3,000 at times exceeded the call stack.
    const unit = ["``````x", "````", "~~~~", "````````bash", "~~~~", "````bash"];
    expect(cmds(["````bash", ...Array(3000).fill(unit).flat()].join("\n"))).toHaveLength(3000);
  });

  it("reads a call ended by a native closer inside a block that never closed (#139)", () => {
    const text = "Fixing it:\n```python\n# comment\nx=1\n```bash\nsed -i s/a/b/ file && pytest\n</invoke>";
    const { calls, leftover } = parseFencedToolCalls(text, specs);
    expect(calls.map((c) => JSON.parse(c.function.arguments))).toEqual([{ command: "sed -i s/a/b/ file && pytest" }]);
    expect(leftover).toBe("Fixing it:\n```python\n# comment\nx=1\n");
    expect(findFirstToolFence(text, specs)).toEqual({ start: text.indexOf("```bash"), end: text.length });
    // Without that end marker the call may be cut short: asked about (below), not run.
    expect(cmds("```python\nx=1\n```bash\nrm -rf bui")).toEqual([]);
  });
});

describe("a sample fence with a zero-width character after the backticks (#195)", () => {
  for (const [name, z] of [["U+200B", "\u200B"], ["U+200C", "\u200C"], ["U+200D", "\u200D"], ["U+2060", "\u2060"], ["U+FEFF", "\uFEFF"]]) {
    const sample = `\`\`\`${z}bash\necho hi\n\`\`\`${z}`;

    it(`closes on ${name}, so a later tool block is a call`, () => {
      const reply = `Type this:\n${sample}\n\n\`\`\`bash\nls\n\`\`\``;
      const { calls } = parseFencedToolCalls(reply, specs);
      expect(calls.map((c) => JSON.parse(c.function.arguments))).toEqual([{ command: "ls" }]);
    });

    it(`leaves no block open after a second sample (${name})`, () => {
      const reply = `Type this:\n${sample}\n\n~~~markdown\n\`\`\`bash\nls\n\`\`\`\n~~~`;
      expect(parseFencedToolCalls(reply, specs).calls).toHaveLength(0);
      expect(unreadableToolFence(reply, specs)).toBeFalsy();
    });
  }
});

describe("unreadableToolFence", () => {
  const why = (text: string) => unreadableToolFence(text, specs);

  it("names a tool fence that never closed", () => {
    expect(why("Let me look.\n```bash\nls -la")).toEqual({ name: "bash", reason: "its closing ``` never came on a line of its own" });
    // One word after the closer could be an info string; three or more read as prose (above).
    expect(why("```bash\nls -la\n``` done")?.name).toBe("bash");
  });

  it("names an edit fence without its markers, and a reply that is one line of fence", () => {
    expect(why("```edit_file\npath: a.py\njust some text\n```")?.reason).toBe("its SEARCH/REPLACE markers are missing");
    expect(why("```bash ls -la```")).toEqual({ name: "bash", reason: "it was written on one line" });
  });

  it("names a one-line fence only when it is all that the reply holds, in the blocks left out of the text too (hyp §69 F194)", () => {
    // The caller left a ```reply block out of the text: the reply holds prose, and the fence beside it is inline code.
    const reply = "```reply\nThe command prints the working directory.\n```\n\n```bash pwd```";
    expect(unreadableToolFence("\n\n```bash pwd```", specs, reply)).toBeNull();
    expect(unreadableToolFence("```bash pwd```", specs, "  ```bash pwd```\n")).toEqual({ name: "bash", reason: "it was written on one line" });
    // The other reasons are about one block, wherever it stands in the reply.
    expect(unreadableToolFence("\n\n```bash\nls -la", specs, "```reply\nI'll list the files.\n```\n\n```bash\nls -la")?.reason)
      .toBe("its closing ``` never came on a line of its own");
  });

  it("is null when a call parses, or when nothing was a tool call", () => {
    expect(why("```bash\nls\n```")).toBeNull();
    expect(why("```bash\nls\n```\n```bash\npwd")).toBeNull(); // one call is enough
    expect(why("Done. Here is the function:\n\n```python\ndef f():\n    return 1")).toBeNull();
    expect(why("All done: the tests pass.")).toBeNull();
    expect(why("Run ```bash ls``` yourself if you want to check.")).toBeNull();
  });

  // #139: these were dropped with no call and no re-ask.
  it("names a tool fence inside another block that never closed", () => {
    // ```bash meant as "close the python block and open this one".
    expect(why("```python\n# comment\nx=1\n```bash\nsed -i s/a/b/ file && pytest\n```")).toEqual({
      name: "bash",
      reason: "it was inside a ```python block that was never closed",
    });
    // A doubled closer opens an info-less block.
    expect(why("```python\nx=1\n```\n```\n```bash\nls\n```")).toEqual({ name: "bash", reason: "it was inside a ``` block that was never closed" });
    expect(why("~~~text\nnotes\n```bash\nls")?.reason).toBe("it was inside a ~~~text block that was never closed");
    expect(why("```python\nx=1\n```bash\nrm -rf bui")?.name).toBe("bash");
  });

  it("is null for a tool fence inside a block that did close: an example in a document", () => {
    expect(why("Save this as README.md:\n```markdown\n# Readme\n```bash\nnpm i\n```\n```")).toBeNull();
    expect(why("```markdown\n# Doc\n````python\nx=1\n````\n```bash\nrm -rf build\n```\n```")).toBeNull();
  });

  it("is null for an example inside a markdown document that never closed", () => {
    // The fences in a Markdown document are its examples: asking about one spends a turn, and an answer without a call isn't passed on (§68).
    expect(why("Here is the README:\n```markdown\n# Project\n```bash\nnpm install\n```\nThen run npm test.\n")).toBeNull();
    expect(why("```md\n# Notes\n```bash\nls")).toBeNull();
  });

  it("names a tool fence in a document that never closed in a block other than markdown (§67 F189, shape 11)", () => {
    // Only a ```markdown or ```md document's fences count as its examples. Asked about, the client gets the document when the answer has no call (§68 F190).
    expect(why("Here is the README:\n```text\n# Readme\n```bash\nnpm i\n```\nThen run npm test.\n")).toEqual({
      name: "bash",
      reason: "it was inside a ```text block that was never closed",
    });
  });

  // #200: a tool block whose required body parameter is empty must not run with "".
  it("rejects and names a tool block whose required body parameter is empty (#200)", () => {
    const piWrite: ToolDef = {
      type: "function",
      function: {
        name: "write",
        parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } }, required: ["path", "content"] },
      },
    };
    const claudeWrite: ToolDef = {
      type: "function",
      function: {
        name: "Write",
        parameters: { type: "object", properties: { file_path: { type: "string" }, content: { type: "string" } }, required: ["file_path", "content"] },
      },
    };
    const optionalBody: ToolDef = {
      type: "function",
      function: {
        name: "touch",
        parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } }, required: ["path"] },
      },
    };
    const piSpecs = buildSpecMap([bash, readFile, piWrite, claudeWrite, optionalBody]);

    for (const emptyWrite of [
      "I'll create the file.\n\n```write\npath: README.md\n```",
      "```write\npath: README.md\n\n```",
      "```write\npath: README.md\n\n   \t\n```",
    ]) {
      expect(parseFencedToolCalls(emptyWrite, piSpecs).calls).toEqual([]);
      expect(unreadableToolFence(emptyWrite, piSpecs)).toEqual({ name: "write", reason: "its content is empty" });
    }
    const leadIn = "I'll create the file.\n\n";
    expect(unreadableToolFenceAt(`${leadIn}\`\`\`write\npath: README.md\n\`\`\``, piSpecs)).toBe(leadIn.length);

    // Claude Code's Write (file_path + required content), empty bash, and empty read_file.
    const emptyClaudeWrite = "```Write\nfile_path: /repo/README.md\n```";
    expect(parseFencedToolCalls(emptyClaudeWrite, piSpecs).calls).toEqual([]);
    expect(unreadableToolFence(emptyClaudeWrite, piSpecs)).toEqual({ name: "Write", reason: "its content is empty" });

    expect(parseFencedToolCalls("```bash\n```", piSpecs).calls).toEqual([]);
    expect(unreadableToolFence("```bash\n```", piSpecs)).toEqual({ name: "bash", reason: "its command is empty" });

    expect(parseFencedToolCalls("```read_file\n```", piSpecs).calls).toEqual([]);
    expect(unreadableToolFence("```read_file\n```", piSpecs)).toEqual({ name: "read_file", reason: "its path is empty" });

    // Live #200 shape: an empty write block retracted before a valid bash block is skipped so bash runs alone.
    const retracted = [
      "```write",
      "path: SAMPLE.MD",
      "```",
      "",
      "Wait — let me do this correctly in one shot:",
      "",
      "```bash",
      "printf 'hello\\n' > SAMPLE.md",
      "```",
    ].join("\n");
    const parsed = parseFencedToolCalls(retracted, piSpecs);
    expect(parsed.calls).toHaveLength(1);
    expect(parsed.calls[0].function.name).toBe("bash");
    expect(JSON.parse(parsed.calls[0].function.arguments)).toEqual({ command: "printf 'hello\\n' > SAMPLE.md" });
    expect(unreadableToolFence(retracted, piSpecs)).toBeNull();

    // A tool whose body parameter is optional still parses with an empty body.
    const opt = parseFencedToolCalls("```touch\npath: empty.txt\n```", piSpecs);
    expect(opt.calls).toHaveLength(1);
    expect(JSON.parse(opt.calls[0].function.arguments)).toEqual({ path: "empty.txt", content: "" });
  });
});

describe("native call closer leaking into a fence (Opus)", () => {
  const SCRIPT = "#!/bin/bash\nwc -l < data.txt | tr -d ' ' > count.txt";
  function argsOf(text: string) {
    const { calls, leftover } = parseFencedToolCalls(text, specs);
    return { calls, leftover, args: calls[0] ? JSON.parse(calls[0].function.arguments) : null };
  }

  it("strips a closer glued to the command's last line (Sonnet 5.5: `…</bash>`)", () => {
    const { args } = argsOf("```bash\ncd /tmp/proj && ls logs</bash>\n```");
    expect(args).toEqual({ command: "cd /tmp/proj && ls logs" });
  });

  it("strips a glued </parameter>, with native lines after it", () => {
    const { args } = argsOf("```bash\ngit diff --stat | sort -u</parameter>\n</invoke>\n```");
    expect(args).toEqual({ command: "git diff --stat | sort -u" });
  });

  it("keeps a last line that is the file's own balanced markup", () => {
    const xml = "<config>\n<parameter>x</parameter>";
    const { args } = argsOf(`\`\`\`write_file\npath: a.xml\n\n${xml}\n\`\`\``);
    expect(args).toEqual({ path: "a.xml", content: xml });
  });

  it("keeps </invoke> out of the file when the fence is closed too", () => {
    const { args } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}\n</invoke>\n\`\`\``);
    expect(args).toEqual({ path: "count.sh", content: SCRIPT });
  });

  it("…and with a stray zero-width line before the closing fence", () => {
    const { args } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}\n</invoke>\n\u200c\n\`\`\``);
    expect(args).toEqual({ path: "count.sh", content: SCRIPT });
  });

  it("accepts a fence that </invoke> ends instead of ```, stray symbol and all", () => {
    const { calls, args, leftover } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}\n</invoke>\n∂`);
    expect(calls).toHaveLength(1);
    expect(args).toEqual({ path: "count.sh", content: SCRIPT });
    expect(leftover.trim()).toBe("");
  });

  it("accepts a fence that the tool's own closing tag ends", () => {
    const { args } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}\n</write_file>`);
    expect(args).toEqual({ path: "count.sh", content: SCRIPT });
  });

  it("drops native <parameter> lines after the closer, unclosed fence (opus45-r5c relay)", () => {
    const script = "#!/usr/bin/env bash\nwc -l < data.txt | tr -d ' ' > count.txt";
    const { calls, args } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${script}\n</invoke>\n<parameter name="path">count.sh</parameter>`);
    expect(calls).toHaveLength(1);
    expect(args).toEqual({ path: "count.sh", content: script });
  });

  it("…and inside a closed fence", () => {
    const { args } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}\n</invoke>\n<parameter name="path">count.sh</parameter>\n</function_calls>\n\`\`\``);
    expect(args).toEqual({ path: "count.sh", content: SCRIPT });
  });

  it("drops </parameter> lines BEFORE the closer too — they'd run as shell (opus45-r5c retag)", () => {
    const command = "cat > count.sh <<'EOF'\n#!/bin/bash\nwc -l < data.txt | tr -d ' \\t' > count.txt\nEOF\nchmod +x count.sh\n./count.sh\ncat -A count.txt";
    const { calls, args } = argsOf(`\`\`\`bash\n${command}\n</parameter>\n</invoke>\n</function_calls>`);
    expect(calls).toHaveLength(1);
    expect(args).toEqual({ command });
  });

  it("drops a bare trailing </parameter> — it was written into count.sh 3 times (round 1, r3)", () => {
    const { args } = argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}\n</parameter>\n\`\`\``);
    expect(args).toEqual({ path: "count.sh", content: SCRIPT });
    const bash = argsOf("```bash\nchmod +x count.sh\ncat count.sh\n</parameter>\n```").args;
    expect(bash).toEqual({ command: "chmod +x count.sh\ncat count.sh" });
  });

  it("keeps native-looking markup that real content follows", () => {
    const { args } = argsOf("```write_file\npath: x.xml\n\n<a>\n</parameter>\n<b/>\n```");
    expect(args.content).toBe("<a>\n</parameter>\n<b/>");
  });

  it("keeps a closer that real content follows", () => {
    const content = "<x>\n</invoke>\necho done";
    const { args } = argsOf(`\`\`\`write_file\npath: x.sh\n\n${content}\n\`\`\``);
    expect(args.content).toBe(content);
    expect(argsOf(`\`\`\`write_file\npath: x.sh\n\n${content}`).calls).toHaveLength(0);
  });

  it("keeps prose before an unclosed call as leftover", () => {
    const { calls, leftover } = argsOf("Writing the script now.\n```bash\nls\n</invoke>");
    expect(calls).toHaveLength(1);
    expect(leftover.trim()).toBe("Writing the script now.");
  });

  it("does not accept an unclosed fence with no end marker — it may be truncated", () => {
    expect(argsOf(`\`\`\`write_file\npath: count.sh\n\n${SCRIPT}`).calls).toHaveLength(0);
  });

  it("only strips a closer on the LAST line, never one inside the content", () => {
    const content = "<a>\n</invoke>\n</a>";
    const { args } = argsOf(`\`\`\`write_file\npath: x.xml\n\n${content}\n\`\`\``);
    expect(args.content).toBe(content);
  });

  it("does not take another tool's closing tag as a closer", () => {
    const content = "<p>\n</read_file>";
    const { args } = argsOf(`\`\`\`write_file\npath: x.html\n\n${content}\n\`\`\``);
    expect(args.content).toBe(content);
  });

  it("finds the unclosed call for findFirstToolFence too", () => {
    const text = `\`\`\`bash\nls\n</invoke>`;
    expect(findFirstToolFence(text, specs)).toEqual({ start: 0, end: text.length });
  });
});

describe("shell routing (Tier 1)", () => {
  const runCommand: ToolDef = {
    type: "function",
    function: {
      name: "run_command",
      description: "Run a shell command.",
      parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] },
    },
  };

  it("detects a shell tool under various names", () => {
    expect(findShellTool([bash])?.function.name).toBe("bash");
    expect(findShellTool([runCommand])?.function.name).toBe("run_command");
    expect(findShellTool([readFile, writeFile])).toBeUndefined();
  });

  it("routes a ```bash block to a differently-named shell tool", () => {
    const specs = buildSpecMap([runCommand, readFile]);
    const { calls } = parseFencedToolCalls("```bash\nsed -i 's/a/b/' f.py\n```", specs);
    expect(calls).toHaveLength(1);
    expect(calls[0].function.name).toBe("run_command");
    expect(JSON.parse(calls[0].function.arguments)).toEqual({ command: "sed -i 's/a/b/' f.py" });
  });

  it("routes ```sh and ```shell aliases too", () => {
    const specs = buildSpecMap([runCommand]);
    expect(parseFencedToolCalls("```sh\nls\n```", specs).calls[0]?.function.name).toBe("run_command");
    expect(parseFencedToolCalls("```shell\nls\n```", specs).calls[0]?.function.name).toBe("run_command");
  });

  it("routes leaked container.* runtime aliases to the harness shell tool", () => {
    const specs = buildSpecMap([runCommand]);
    const { calls } = parseFencedToolCalls("```container.exec\nls -la\n```", specs);
    expect(calls).toHaveLength(1);
    expect(calls[0].function.name).toBe("run_command");
    expect(JSON.parse(calls[0].function.arguments)).toEqual({ command: "ls -la" });
  });

  it("leaves a dotted/hyphenated info-string that is not a tool in prose", () => {
    // Widening the fence regex to allow . and - must not turn language tags into calls.
    const specs = buildSpecMap([runCommand]);
    expect(parseFencedToolCalls("```objective-c\nint x;\n```", specs).calls).toHaveLength(0);
    expect(parseFencedToolCalls("```asp.net\n<%= x %>\n```", specs).calls).toHaveLength(0);
  });

  it("does not hijack ```bash when a real tool is literally named bash", () => {
    // bash tool present → ```bash maps to it directly (not via alias), name stays bash
    const specs = buildSpecMap([bash, readFile]);
    expect(parseFencedToolCalls("```bash\nls\n```", specs).calls[0]?.function.name).toBe("bash");
  });

  it("injects shell-first framing only when a shell tool is present", () => {
    expect(formatFencedToolDefinitions([bash, readFile])).toContain("WRITING A SHELL SCRIPT");
    expect(formatFencedToolDefinitions([readFile, writeFile])).not.toContain("WRITING A SHELL SCRIPT");
  });

  // #7: these were silently demoted to prose, so a model correctly told to use
  // PowerShell produced turns that executed nothing.
  it("routes Windows shell fences to the harness shell tool", () => {
    const specs = buildSpecMap([runCommand]);
    for (const lang of ["powershell", "pwsh", "ps1", "cmd", "bat", "batch"]) {
      const { calls } = parseFencedToolCalls("```" + lang + "\nGet-ChildItem\n```", specs);
      expect(calls, `${lang} should route`).toHaveLength(1);
      expect(calls[0].function.name).toBe("run_command");
      expect(JSON.parse(calls[0].function.arguments)).toEqual({ command: "Get-ChildItem" });
    }
  });
});

describe("hostPlatformNote", () => {
  it("is empty off Windows, so POSIX framing stays byte-for-byte", () => {
    expect(hostPlatformNote(bash, "linux")).toBe("");
    expect(hostPlatformNote(bash, "darwin")).toBe("");
    // formatFencedToolDefinitions has no platform parameter, so this assertion
    // reads the HOST — it only means "off Windows" when the suite runs off Windows.
    // Asserted against the real platform instead of hardcoded absent, or the suite
    // fails on a Windows checkout (where the note is the correct output).
    expect(formatFencedToolDefinitions([bash, readFile]).includes("HOST PLATFORM"))
      .toBe(process.platform === "win32");
  });

  it("is empty on Windows when the harness gave no shell tool", () => {
    expect(hostPlatformNote(undefined, "win32")).toBe("");
  });

  // A Windows HOST is not a PowerShell SHELL. pi on Windows sends a tool named
  // `bash`, described as "Execute a bash command", backed by Git Bash — telling it
  // to emit PowerShell returns `/usr/bin/bash: Write-Output: command not found`
  // and the model gives up concluding it has no tools (#7).
  it("keeps POSIX idioms when the harness's shell tool is a bash on Windows", () => {
    const note = hostPlatformNote(bash, "win32");
    expect(note).toContain("HOST PLATFORM: Windows");
    expect(note).not.toContain("```powershell");
    for (const ps of ["Set-Content", "Get-ChildItem", "Write-Output"]) {
      expect(note, `${ps} must not be prescribed to a bash`).not.toContain(`use ${ps}`);
    }
    expect(note).toContain("POSIX shell");
    expect(note).toContain("/mnt/data");
  });

  // pi's shell tool on Windows cuts a command past ~8,190 chars silently (a
  // 12,070-char heredoc wrote 8,164 bytes); its write tool took 50,000 intact.
  it("steers long file writes to the harness's write tool on a Windows bash", () => {
    const write: ToolDef = {
      type: "function",
      function: {
        name: "write",
        description: "Write a file.",
        parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } }, required: ["path", "content"] },
      },
    };
    expect(findWriteTool([bash, readFile, write])?.function.name).toBe("write");
    const note = hostPlatformNote(bash, "win32", write);
    expect(note).toContain("8,000 characters");
    expect(note).toContain("with the `write` tool, never in one heredoc");
    // No write tool: fall back to appending in parts rather than one heredoc.
    expect(hostPlatformNote(bash, "win32")).toContain("cat >> file");
  });

  it("does not mistake an edit tool for a write tool", () => {
    expect(findWriteTool([editFile])).toBeUndefined();
  });

  it("reads the dialect off the tool, and M365_HOST_SHELL overrides it", () => {
    expect(shellDialect(bash, "win32")).toBe("posix");
    expect(shellDialect(powershell, "win32")).toBe("powershell");
    // Undeclared name falls back to the host's native shell.
    expect(shellDialect(unlabelledShell, "win32")).toBe("powershell");
    expect(shellDialect(unlabelledShell, "linux")).toBe("posix");
    process.env.M365_HOST_SHELL = "powershell";
    try {
      expect(shellDialect(bash, "win32")).toBe("powershell");
    } finally {
      delete process.env.M365_HOST_SHELL;
    }
  });

  it("names the platform and overrides every POSIX idiom the framing teaches", () => {
    const note = hostPlatformNote(powershell, "win32");
    expect(note).toContain("HOST PLATFORM: Windows");
    expect(note).toContain("```powershell");
    // The specific idioms baseline framing teaches by name must be countermanded.
    for (const posix of ["EOF", "sed -i", "ls", "grep"]) {
      expect(note, `${posix} should be countermanded`).toContain(posix);
    }
    expect(note).toContain("Set-Content");
    expect(note).toContain("Get-ChildItem");
    expect(note).toContain("Select-String");
    // #12: the sandbox the model drifts to when POSIX commands fail.
    expect(note).toContain("/mnt/data");
  });

  it("names the harness's own shell tool rather than assuming `bash`", () => {
    expect(hostPlatformNote(unlabelledShell, "win32")).toContain("`run_terminal_cmd`");
  });
});

describe("longHeredocAsWrite", () => {
  const write: ToolDef = {
    type: "function",
    function: {
      name: "write",
      description: "Write a file.",
      parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } }, required: ["path", "content"] },
    },
  };
  const tools = [bash, write];
  // Over the cap, with a fence and Turkish text, like the real ozet.md write.
  const body = ["# Proje Özeti", "", "```bash", "pnpm install", "```", "", "ı ş ğ ü ö ç " + "x".repeat(9000)].join("\n");
  const shellCall = (command: string) => ({
    id: "call_x",
    type: "function" as const,
    function: { name: "bash", arguments: JSON.stringify({ command }) },
  });
  const args = (c: { function: { arguments: string } }) => JSON.parse(c.function.arguments);

  it("sends an over-cap quoted heredoc as the write tool, byte-for-byte", () => {
    const r = longHeredocAsWrite(shellCall(`cat > ozet.md <<'EOF'\n${body}\nEOF`), tools, "win32");
    expect(r?.call.function.name).toBe("write");
    // A heredoc writes its body plus the final newline.
    expect(args(r!.call)).toEqual({ path: "ozet.md", content: `${body}\n` });
    expect(r?.skipped).toBe("");
  });

  it("reports the commands after the heredoc, which were past the cap anyway", () => {
    const r = longHeredocAsWrite(shellCall(`cat > "docs/my notes.md" <<"END"\n${body}\nEND\nwc -l "docs/my notes.md"`), tools, "win32");
    expect(args(r!.call).path).toBe("docs/my notes.md");
    expect(r?.skipped).toBe('wc -l "docs/my notes.md"');
  });

  it("terminates only on a line that is exactly the delimiter, as bash does", () => {
    const tricky = `${body}\nEOF \nEOFX\nmore`;
    const r = longHeredocAsWrite(shellCall(`cat > a.md <<'EOF'\n${tricky}\nEOF`), tools, "win32");
    expect(args(r!.call).content).toBe(`${tricky}\n`);
  });

  it("leaves everything else alone", () => {
    const long = (c: string) => shellCall(c);
    // Under the cap: the command line carries it intact.
    expect(longHeredocAsWrite(long("cat > a.md <<'EOF'\nshort\nEOF"), tools, "win32")).toBeNull();
    // Off Windows: no cap to work around.
    expect(longHeredocAsWrite(long(`cat > a.md <<'EOF'\n${body}\nEOF`), tools, "linux")).toBeNull();
    // Unquoted delimiter: bash expands $ and ` in the body, so a literal write could differ.
    expect(longHeredocAsWrite(long(`cat > a.md <<EOF\n${body}\nEOF`), tools, "win32")).toBeNull();
    // Append: the write tool would overwrite.
    expect(longHeredocAsWrite(long(`cat >> a.md <<'EOF'\n${body}\nEOF`), tools, "win32")).toBeNull();
    // A path bash would expand.
    expect(longHeredocAsWrite(long(`cat > $HOME/a.md <<'EOF'\n${body}\nEOF`), tools, "win32")).toBeNull();
    // No write tool to route to.
    expect(longHeredocAsWrite(long(`cat > a.md <<'EOF'\n${body}\nEOF`), [bash], "win32")).toBeNull();
    // A `cd` first: a relative path would land somewhere else via the write tool.
    expect(longHeredocAsWrite(long(`cd docs && cat > a.md <<'EOF'\n${body}\nEOF`), tools, "win32")).toBeNull();
    expect(longHeredocAsWrite(long(`cd docs\ncat > a.md <<'EOF'\n${body}\nEOF`), tools, "win32")).toBeNull();
    // A piped cat is not a plain file write.
    expect(longHeredocAsWrite(long(`echo x | cat > a.md <<'EOF'\n${body}\nEOF`), tools, "win32")).toBeNull();
  });

  // Measured: the model bundled exploration and the write into one 13,185-char
  // call (`printf`/`find` first, `cat > ozet.md <<'EOF'` last) and the file
  // landed truncated. Keep the write; report what didn't run.
  it("pulls the heredoc out of a compound command and reports the rest", () => {
    const r = longHeredocAsWrite(
      shellCall(`printf '%s\\n' '--- tree ---'\nfind packages -type f | sort\ncat > ozet.md <<'EOF'\n${body}\nEOF\nwc -l ozet.md`),
      tools,
      "win32",
    );
    expect(args(r!.call)).toEqual({ path: "ozet.md", content: `${body}\n` });
    expect(r?.skipped).toBe("printf '%s\\n' '--- tree ---'\nfind packages -type f | sort\nwc -l ozet.md");
  });

  it("handles `mkdir -p dir && cat > dir/f` (the write tool creates parent dirs)", () => {
    const r = longHeredocAsWrite(shellCall(`mkdir -p docs && cat > docs/a.md <<'EOF'\n${body}\nEOF`), tools, "win32");
    expect(args(r!.call).path).toBe("docs/a.md");
    expect(r?.skipped).toBe("mkdir -p docs");
  });

  // Everything the heredoc rewrite can't carry: here a Python heredoc, the shape
  // of a long analysis script (`py - <<'EOF'`), which reached Python cut short.
  describe("longCommandAsScript", () => {
    const script = `cd data && py - <<'EOF'\n${"print('ı ş ğ', 1)\n".repeat(600)}EOF`;

    it("saves the whole command with the write tool and runs it from there", () => {
      const r = longCommandAsScript(shellCall(script), tools, "win32", "C:\\Users\\O'Neil\\Temp");
      expect(r?.path).toMatch(/^C:\/Users\/O'Neil\/Temp\/m365-cmd-[0-9a-f]{8}\.sh$/);
      expect(r?.write.function.name).toBe("write");
      expect(args(r!.write)).toEqual({ path: r!.path, content: `${script}\n` });
      const q = `'${r!.path.replace("'", "'\\''")}'`;
      expect(args(r!.run)).toEqual({ command: `bash ${q}; s=$?; rm -f ${q}; exit $s` });
      expect(r?.length).toBe(script.length);
    });

    it("keeps the call's other arguments on the run", () => {
      const call = { ...shellCall(script), function: { name: "bash", arguments: JSON.stringify({ command: script, timeout: 600 }) } };
      expect(args(longCommandAsScript(call, tools, "win32", "C:/t")!.run).timeout).toBe(600);
    });

    it("leaves alone what the command line carries, or a host it can't run on", () => {
      expect(longCommandAsScript(shellCall("py - <<'EOF'\nprint(1)\nEOF"), tools, "win32")).toBeNull();
      expect(longCommandAsScript(shellCall(script), tools, "linux")).toBeNull();
      expect(longCommandAsScript(shellCall(script), [bash], "win32")).toBeNull();
      const ps: ToolDef = { type: "function", function: { name: "shell", description: "Run a PowerShell command", parameters: { type: "object", properties: { command: { type: "string" } } } } };
      const psCall = { ...shellCall(script), function: { name: "shell", arguments: JSON.stringify({ command: script }) } };
      expect(longCommandAsScript(psCall, [ps, write], "win32")).toBeNull();
    });

    it("reads the harness's working directory off its system prompt", () => {
      expect(harnessWorkingDirectory("<skills>…</skills>\n<cwd>\nC:/Users/necmi/proj\n</cwd>")).toBe("C:/Users/necmi/proj"); // pi
      expect(harnessWorkingDirectory("Environment\n - Primary working directory: C:\\Users\\necmi\\my proj\n - Is a git repository: true")).toBe("C:\\Users\\necmi\\my proj"); // Claude Code
      expect(harnessWorkingDirectory("<env>\n  Working directory: D:\\work\n</env>")).toBe("D:\\work"); // opencode
      expect(harnessWorkingDirectory("<cwd>\n/home/necmi\n</cwd>")).toBeUndefined(); // not a Windows path the write tool can reach
      // pi 0.78 ends its system prompt with this line, after AGENTS.md and the context files
      expect(harnessWorkingDirectory("You are an expert coding assistant…\nCurrent date: 2026-11-21\nCurrent working directory: C:/Users/necmi/proj")).toBe("C:/Users/necmi/proj");
      // a context file quoting a cwd line comes first; the harness's own (last) one wins
      expect(harnessWorkingDirectory("# AGENTS.md\nWorking directory: C:/elsewhere\n…\nCurrent working directory: C:/Users/necmi/proj")).toBe("C:/Users/necmi/proj");
      expect(harnessWorkingDirectory("edit files in the working directory: create or overwrite them")).toBeUndefined();
    });
  });
});

describe("formatFencedToolDefinitions", () => {
  it("lists each tool as a fenced template inside <tools>", () => {
    const out = formatFencedToolDefinitions(ALL);
    expect(out).toContain("<tools>");
    expect(out).toContain("```bash");
    expect(out).toContain("```write_file");
    expect(out).toContain("<<<<<<< SEARCH");
    // Stresses the action-not-illustration contract
    expect(out).toContain("ACTION");
    expect(out).toContain("PRIMARY JOB");
  });
});

describe("defaultFramingForTone", () => {
  it("gives the §45 models relay_batch, like their GPT-6.x siblings (unbenched; F123's harness runs)", () => {
    for (const id of ["gpt-6.2-sol", "gpt-6.2-astra", "gpt-6-astra", "claude-fable", "claude-fable-5-1-20261101"]) {
      expect(defaultFramingForModel(id)).toBe("relay_batch");
    }
  });

  it("gives gpt-6.3-astra relay_batch: it tied relay on solves and took 26% fewer bench turns (§70 F200)", () => {
    expect(defaultFramingForTone("Gpt_63_Astra_Reasoning")).toBe("relay_batch");
    expect(defaultFramingForModel("gpt-6.3-astra")).toBe("relay_batch");
  });

  it("gives gpt-6.2 relay_batch: it tied relay on solves and took 19% fewer bench turns, 41% fewer in pi (§71 F206)", () => {
    // The `<system>`-tagged framings, baseline among them, gave up on 25 of 50 tasks (F205).
    expect(defaultFramingForTone("Gpt_62_Chat")).toBe("relay_batch");
    expect(defaultFramingForModel("gpt-6.2")).toBe("relay_batch");
    // The other chat tones keep baseline.
    expect(defaultFramingForTone("Gpt_5_5_Chat")).toBeUndefined();
    expect(defaultFramingForModel("gpt-5.5")).toBeUndefined();
  });

  it("gives mai-flash / mai-auto (Mai_Auto) relay_batch: won with the agent (10/10 vs 5/10, p = 0.033) and agent-less (§76)", () => {
    expect(defaultFramingForTone("Mai_Auto")).toBe("relay_batch");
    expect(defaultFramingForModel("mai-flash")).toBe("relay_batch");
    expect(defaultFramingForModel("mai-auto")).toBe("relay_batch");
  });

  it("gives both Opus models relay_batch — no jailbreak trips, and fewest turns (§24 F56, F60)", () => {
    // minimal 12/30 and baseline 8/30 tasks Disengaged, the user-voice relays 0.
    // relay_batch: 2.30 turns per bench task vs relay's 3.65 — and Opus 5.5's
    // budget counts turns (F55). `minimal`'s shorter prompt saved nothing.
    expect(defaultFramingForTone("Claude_Opus")).toBe("relay_batch");
    for (const id of ["claude-opus", "claude-opus-5.5", "claude-opus-4.8", "claude-opus-4.5", "claude-opus-4-8-20261001", "claude-opus-5[1m]"]) {
      expect(defaultFramingForModel(id)).toBe("relay_batch");
    }
  });

  it("gives claude-auto (Opus 5.5 by self-ID, over StreamHub, agent-less) Opus's relay_batch (§62)", () => {
    expect(defaultFramingForTone("Claude_Auto")).toBe("relay_batch");
    expect(defaultFramingForModel("claude-auto")).toBe("relay_batch");
  });

  it("asks for batching in relay_batch, and keeps relay's sandbox note and user voice", () => {
    const out = formatFencedToolDefinitions([bash, readFile], "relay_batch");
    expect(out).toContain("put as much as you can into one block");
    expect(out).not.toContain("one command at a time");
    expect(out).toMatch(/sandbox/);
    expect(transcriptStyleForVariant("relay_batch").framingTag).toBeNull();
  });

  it("makes the block the answer to each message in relay_answer, with relay_batch's batching and user voice (§78 F240)", () => {
    const out = formatFencedToolDefinitions([bash, readFile], "relay_answer");
    expect(out).toContain("Your answer to each of my messages is just a single ```bash block (or one of the other tool blocks below): what I should run next.");
    expect(out).toContain("put as much as you can into one block");
    expect(out).toContain("Once the output shows that the task is complete, your answer is one sentence that says so, with no block.");
    expect(out).toContain("when I only ask you for words (an explanation, an opinion, a text, a command that I only want to read), your answer is just those words, with no block.");
    expect(out).not.toContain("Each time you want something run");
    expect(transcriptStyleForVariant("relay_answer")).toEqual(transcriptStyleForVariant("relay_batch"));
    expect(formatFencedToolDefinitions([readFile], "relay_answer")).toBe(formatFencedToolDefinitions([readFile], "relay"));
  });

  it("adds registered-skill guidance to relay only when the skill tool is present", () => {
    const skill: ToolDef = {
      type: "function",
      function: {
        name: "skill",
        description: "Load an available skill by ID.",
        parameters: { type: "object", properties: { id: { type: "string" } }, required: ["id"] },
      },
    };
    const out = formatFencedToolDefinitions([bash, skill], "relay_skill");

    expect(out).toContain("use the provided `skill` tool with that skill's ID");
    expect(out).toContain("```skill\n<id>\n```");
    expect(out).toContain("Please don't use your own sandbox tools");
    expect(out).not.toContain("put as much as you can into one block");
    expect(transcriptStyleForVariant("relay_skill").framingTag).toBeNull();
    expect(formatFencedToolDefinitions([bash], "relay_skill")).toBe(formatFencedToolDefinitions([bash], "relay"));
  });

  it("prioritizes explicitly mentioned and attached skills", () => {
    const skill: ToolDef = {
      type: "function",
      function: {
        name: "skill",
        description: "Load a registered skill.",
        parameters: { type: "object", properties: { id: { type: "string" } }, required: ["id"] },
      },
    };
    const output = formatFencedToolDefinitions([bash, skill], "relay_skill_explicit");
    expect(output).toContain("registered skill in natural language");
    expect(output).toContain("@skill-id");
    expect(output).toContain("$skill-id");
    expect(output).toContain("$HOME or $PATH");
    expect(output).toContain("already supplied complete instructions");
    expect(output).toContain("client-provided skill loader");
    expect(output).toContain("terminal relay applies to shell execution");
    expect(output).toContain("Use client-provided tools directly");
    expect(output).toContain("web search, repository search, and skill loading");
    expect(output).toContain("Do not substitute shell commands or scripts");
    expect(output).toContain("prerequisites, required inputs, and execution constraints");
    expect(output).not.toContain("issue number");
    expect(output).not.toContain("owner/repository");
    expect(output).toContain("Please don't use your own sandbox tools");
    expect(output).toContain("```skill\n<id>\n```");
    expect(output).toContain("If a requested skill is unavailable");
    expect(formatFencedToolDefinitions([bash], "relay_skill_explicit")).toBe(
      formatFencedToolDefinitions([bash], "relay"),
    );
    expect(transcriptStyleForVariant("relay_skill_explicit").framingTag).toBeNull();
  });

  it("asks for batching only when there's a shell to batch in — otherwise it is relay (§25 H25b)", () => {
    // Shell-less, "a script can look at the files…" read as a request only its
    // own sandbox could meet: Sonnet 4.6 3/7 vs relay 6/6.
    expect(formatFencedToolDefinitions([readFile], "relay_batch")).toBe(formatFencedToolDefinitions([readFile], "relay"));
    expect(formatFencedToolDefinitions([bash, readFile], "relay_batch")).not.toBe(formatFencedToolDefinitions([bash, readFile], "relay"));
  });

  describe("M365_NARRATE (what to say beside each block, §60)", () => {
    afterEach(() => {
      delete process.env.M365_NARRATE;
    });

    it("asks the relays for the block alone when unset", () => {
      expect(formatFencedToolDefinitions([bash], "relay_batch")).toContain("reply with just a single ```bash block (or one of the other tool blocks below). I'll run it");
      expect(formatFencedToolDefinitions([bash], "relay")).toContain("reply with just the command in a single ```bash block (or one of the other tool blocks below). I'll run it");
    });

    it("asks for a short sentence before the block, or a comment opening it", () => {
      process.env.M365_NARRATE = "sentence";
      expect(formatFencedToolDefinitions([bash], "relay_batch")).toContain("reply with one short sentence in the first person about your next step (\"I'll …\"), then a single ```bash block");
      expect(formatFencedToolDefinitions([bash], "relay")).toContain("reply with one short sentence in the first person about your next step (\"I'll …\"), then the command in a single ```bash block");
      process.env.M365_NARRATE = "comment";
      expect(formatFencedToolDefinitions([bash], "relay_batch")).toContain("opening it with a one-line # comment that says what it does. I'll run it");
      expect(formatFencedToolDefinitions([bash], "relay_answer")).toContain("Your answer to each of my messages is just a single ```bash block (or one of the other tool blocks below), opening it with a one-line # comment that says what it does: what I should run next.");
    });

    it("asks nothing extra of a shell-less toolset", () => {
      const plain = formatFencedToolDefinitions([readFile], "relay");
      process.env.M365_NARRATE = "sentence";
      expect(formatFencedToolDefinitions([readFile], "relay")).toBe(plain);
    });
  });

  it("leaves every other tone on the bench-tuned baseline", () => {
    for (const tone of ["magic", "Claude_Sonnet_Reasoning", "Gpt_5_5_Reasoning", undefined]) {
      expect(defaultFramingForTone(tone)).toBeUndefined();
    }
  });

  it("gives the Claude_Sonnet tone the <system>-free relay_batch (Sonnet 4.6, §25 F62)", () => {
    // Both Sonnets read the <system>-tagged baseline as an injected prompt (§21);
    // batching cut Sonnet 4.6's turns 14% on the bench and 21% in real pi.
    expect(defaultFramingForTone("Claude_Sonnet")).toBe("relay_batch");
  });

  it("gives the Claude_Sonnet_5 tone relay — Sonnet 5's own default (§25 F63)", () => {
    expect(defaultFramingForTone("Claude_Sonnet_5")).toBe("relay");
  });

  it("gives GPT-6 relay_batch — it runs agent-less, next to M365's code interpreter (#41)", () => {
    // Not because it is paid-gated (Opus 5.5 is gated too): GPT-6
    // never served with the tool agent, and agent-less under baseline it worked
    // in the code interpreter instead of acting — 0/30 vs relay 30/30 (docs §22 F47).
    // relay_batch keeps relay's user voice and cuts its turns by a third (§25 F61).
    expect(defaultFramingForTone("Gpt_6_Reasoning")).toBe("relay_batch");
    expect(defaultFramingForModel("gpt-6-think-deeper")).toBe("relay_batch");
  });

  it("gives GPT-6 Sol relay_batch on both of its paths, agent and agent-less (#23, docs §28)", () => {
    // One default for both: agent-less (non-premium, in October) it has its own sandbox and
    // only the user-voice relay kept it out (60/60 vs ≤6/10); with the agent
    // (premium) relay 30/30 vs 3–9/10 for the rest (docs §23). relay_batch keeps
    // that voice, cuts turns by a third, and on the retest didn't send it to the
    // sandbox any more often than relay (§28; F61's 4 vs 2 was noise).
    expect(defaultFramingForTone("Gpt_6_Sol_Reasoning")).toBe("relay_batch");
    expect(defaultFramingForModel("gpt-6-sol")).toBe("relay_batch");
  });

  it("gives GPT-6.1 Sol relay_batch on both of its paths (docs §27, §29)", () => {
    // Only the user-voice framings keep it out of its sandbox agent-less, as with
    // GPT-6 Sol, and relay_batch never sent it there (0 of 80 tasks and pi runs)
    // and saved turns on both paths, bench and real pi alike.
    expect(defaultFramingForTone("Gpt_61_Sol_Reasoning")).toBe("relay_batch");
    expect(defaultFramingForModel("gpt-6.1-sol")).toBe("relay_batch");
  });

  it("gives GPT-5.6 Think Deeper relay_batch (instruction conflict on the agent path, docs §58 F159)", () => {
    expect(defaultFramingForTone("Gpt_5_6_Reasoning")).toBe("relay_batch");
    expect(defaultFramingForModel("gpt-5.6-think-deeper")).toBe("relay_batch");
    // Measured on the reasoning tone only; the chat tone keeps baseline.
    expect(defaultFramingForTone("Gpt_5_6_Chat")).toBeUndefined();
    expect(defaultFramingForModel("gpt-5.6")).toBeUndefined();
  });

  it("keeps the minimal variant materially shorter than baseline (not a default any more, still selectable)", () => {
    const lean = formatFencedToolDefinitions([bash, readFile], "minimal");
    const baseline = formatFencedToolDefinitions([bash, readFile], "baseline");
    expect(lean.length).toBeLessThan(baseline.length / 2);
    // …while keeping the two load-bearing levers: shell-routing + anti-confab.
    expect(lean).toContain("```bash");
    expect(lean).toContain("run nothing yet");
  });
});

describe("defaultFramingForModel", () => {
  // `Claude_Sonnet` is Sonnet 4.6 on the included scenario and Sonnet 5.5 on
  // the paid one, so the tone alone can't choose Sonnet 5.5's framing.
  it("keeps Sonnet 5 on relay, including unmapped Sonnet 5 strings", () => {
    // Batching saved 15% of Sonnet 5's bench turns but only 6% in real pi (§25 F63).
    for (const id of ["claude-sonnet-5", "claude-sonnet-5[1m]"]) {
      expect(defaultFramingForModel(id)).toBe("relay");
    }
  });

  it("gives Sonnet 5.5 relay, not its tone's relay_batch — it has Sonnet 5's sandbox (§26)", () => {
    for (const id of ["claude-sonnet-5.5", "claude-sonnet-5-5-20261001"]) {
      expect(defaultFramingForModel(id)).toBe("relay");
    }
  });

  it("gives claude-sonnet-5.6, the paid Claude_Sonnet like claude-sonnet-5.5, Sonnet 5.5's relay (§80)", () => {
    for (const id of ["claude-sonnet-5.6", "claude-sonnet-5-6-20261222"]) {
      expect(defaultFramingForModel(id)).toBe("relay");
    }
  });

  it("gives Sonnet 4.6 relay_batch — and every unmapped claude-* string that lands on its tone", () => {
    for (const id of ["claude-sonnet", "claude-sonnet-4.6", "claude-sonnet-4.5", "claude", "claude-haiku-9"]) {
      expect(defaultFramingForModel(id)).toBe("relay_batch");
    }
  });

  it("falls through to the tone default for everything else", () => {
    expect(defaultFramingForModel("claude-opus")).toBe("relay_batch");
    expect(defaultFramingForModel("claude-sonnet-think-deeper")).toBeUndefined(); // unmeasured: stays baseline
    expect(defaultFramingForModel("m365-copilot")).toBeUndefined();
    expect(defaultFramingForModel("gpt-5.5-think-deeper")).toBeUndefined();
  });
});

describe("transcriptStyleForVariant", () => {
  it("keeps the historical <system> tags for every pre-existing variant", () => {
    for (const v of ["baseline", "minimal", "softened", "recency", "fewshot", "session_facts", "nonexistent"]) {
      expect(transcriptStyleForVariant(v)).toEqual({ framingTag: "system", systemTag: "system" });
    }
  });

  it("drops the framing wrapper for user-voice variants and relabels harness prompts", () => {
    for (const v of ["relay", "honest", "terse_user"]) {
      expect(transcriptStyleForVariant(v)).toEqual({ framingTag: null, systemTag: "harness_system_prompt" });
    }
  });
});

describe("currentFramingVariant", () => {
  afterEach(() => {
    delete process.env.M365_FRAMING_VARIANT;
  });

  it("falls back to baseline with no tone default", () => {
    expect(currentFramingVariant()).toBe("baseline");
  });

  it("uses the tone default when the env is unset", () => {
    expect(currentFramingVariant("minimal")).toBe("minimal");
  });

  it("lets an explicit env override beat the tone default", () => {
    process.env.M365_FRAMING_VARIANT = "fewshot";
    expect(currentFramingVariant("minimal")).toBe("fewshot");
  });
});

describe("header value coercion (strict-harness schema conformance)", () => {
  // Zed validates tool arguments against the declared schema and rejects a
  // string where the schema said integer/boolean/array.
  const typed: ToolDef = {
    type: "function",
    function: {
      name: "read_file",
      description: "Read a file.",
      parameters: {
        type: "object",
        properties: {
          path: { type: "string" },
          offset: { type: "integer" },
          ratio: { type: "number" },
          recursive: { type: "boolean" },
          globs: { type: "array" },
        },
        required: ["path"],
      },
    },
  };
  const specs = buildSpecMap([typed]);
  const parse = (inner: string) => {
    const r = parseFencedToolCalls("```read_file\n" + inner + "\n```", specs);
    return JSON.parse(r.calls[0].function.arguments);
  };

  it("coerces well-formed values to their declared types", () => {
    expect(parse('path: /tmp/a.txt\noffset: 10\nratio: 0.5\nrecursive: true\nglobs: ["*.ts"]')).toEqual({
      path: "/tmp/a.txt", offset: 10, ratio: 0.5, recursive: true, globs: ["*.ts"],
    });
  });

  it("accepts the casings and synonyms a model actually writes for booleans", () => {
    expect(parse("path: /a\nrecursive: True").recursive).toBe(true);
    expect(parse("path: /a\nrecursive: Yes").recursive).toBe(true);
    expect(parse("path: /a\nrecursive: FALSE").recursive).toBe(false);
    expect(parse("path: /a\nrecursive: no").recursive).toBe(false);
  });

  // The load-bearing cases: tool calling is prompt-emulated, so the model puts
  // prose in typed slots routinely. A value that can't be coerced must stay a
  // string the harness rejects loudly — never become a plausible wrong value.
  it("leaves an unparseable number as a string rather than emitting null", () => {
    // parseInt("the whole file") is NaN, and JSON.stringify(NaN) is `null` —
    // a value the harness would accept and act on.
    expect(parse("path: /a\noffset: the whole file").offset).toBe("the whole file");
    expect(parse("path: /a\noffset: n/a").offset).toBe("n/a");
    expect(parse("path: /a\noffset: 12abc").offset).toBe("12abc"); // parseInt would say 12
  });

  it("leaves a non-integer as a string where the schema demands an integer", () => {
    expect(parse("path: /a\noffset: 1.5").offset).toBe("1.5");
    expect(parse("path: /a\nratio: 1.5").ratio).toBe(1.5); // but `number` accepts it
  });

  it("leaves an unrecognised boolean as a string rather than guessing false", () => {
    expect(parse("path: /a\nrecursive: maybe").recursive).toBe("maybe");
    expect(parse("path: /a\nrecursive: if needed").recursive).toBe("if needed");
  });

  it("never ships a non-array for an array-typed param", () => {
    expect(parse("path: /a\nglobs: 5").globs).toEqual(["5"]); // JSON.parse would give 5
    expect(parse('path: /a\nglobs: {"a":1}').globs).toEqual(['{"a":1}']);
    expect(parse("path: /a\nglobs: *.ts").globs).toEqual(["*.ts"]);
    expect(parse("path: /a\nglobs: ").globs).toEqual([]);
  });

  it("leaves untyped and string params untouched", () => {
    expect(parse("path: 123").path).toBe("123");
  });
});

describe("array and object params written as a YAML block (#50)", () => {
  // pi's `edit` tool: the tools block shows it as `edits: <edits>`.
  const piEdit: ToolDef = {
    type: "function",
    function: {
      name: "edit",
      description: "Edit a single file using exact text replacement.",
      parameters: {
        type: "object",
        properties: {
          path: { type: "string" },
          edits: { type: "array", items: { type: "object", properties: { oldText: { type: "string" }, newText: { type: "string" } } } },
        },
        required: ["path", "edits"],
      },
    },
  };
  const opts: ToolDef = {
    type: "function",
    function: { name: "configure", parameters: { type: "object", properties: { target: { type: "string" }, options: { type: "object" } } } },
  };
  const piSpecs = buildSpecMap([piEdit, opts, bash]);
  const argsOf = (text: string) => {
    const { calls } = parseFencedToolCalls(text, piSpecs);
    expect(calls).toHaveLength(1);
    return JSON.parse(calls[0].function.arguments);
  };

  it("reads Sonnet 4.6's block list, verbatim from real pi (44 of its 47 edits were lost)", () => {
    const args = argsOf('```edit\npath: /tmp/pi-task-mi5OyW/mathutil.py\nedits:\n  - oldText: "    return sum(nums) / len(nums) + 1"\n    newText: "    return sum(nums) / len(nums)"\n```');
    expect(args).toEqual({
      path: "/tmp/pi-task-mi5OyW/mathutil.py",
      edits: [{ oldText: "    return sum(nums) / len(nums) + 1", newText: "    return sum(nums) / len(nums)" }],
    });
  });

  it("still reads the inline JSON Opus writes", () => {
    const args = argsOf('```edit\npath: calc.py\nedits: [{"oldText": "    return a - b", "newText": "    return a + b"}]\n```');
    expect(args.edits).toEqual([{ oldText: "    return a - b", newText: "    return a + b" }]);
  });

  it("reads single-quoted text with quotes and colons inside, and several items", () => {
    const args = argsOf(`\`\`\`edit\npath: calc.py\nedits:\n  - oldText: '"quotient": a - b,'\n    newText: '"quotient": a / b,'\n  - oldText: 'it''s'\n    newText: "say \\"hi\\"\\tthere"\n\`\`\``);
    expect(args.edits).toEqual([
      { oldText: '"quotient": a - b,', newText: '"quotient": a / b,' },
      { oldText: "it's", newText: 'say "hi"\tthere' },
    ]);
  });

  it("reads multi-line text as | and |- block scalars", () => {
    const args = argsOf("```edit\npath: calc.py\nedits:\n  - oldText: |\n      def add(a, b):\n          return a - b\n    newText: |-\n      def add(a, b):\n\n          return a + b\n```");
    expect(args.edits).toEqual([
      { oldText: "def add(a, b):\n    return a - b\n", newText: "def add(a, b):\n\n    return a + b" },
    ]);
  });

  it("reads a list whose dashes sit at the key's own column", () => {
    const args = argsOf("```edit\npath: a.py\nedits:\n- oldText: x = 1\n  newText: x = 2\n```");
    expect(args.edits).toEqual([{ oldText: "x = 1", newText: "x = 2" }]);
  });

  it("keeps mapping values as text — no YAML booleans or numbers", () => {
    const args = argsOf("```edit\npath: a.txt\nedits:\n  - oldText: 3000\n    newText: true\n```");
    expect(args.edits).toEqual([{ oldText: "3000", newText: "true" }]);
  });

  it("reads an object-typed param as a mapping, and carries on with the header after it", () => {
    const args = argsOf("```configure\noptions:\n  mode: fast\n  retries: 3\ntarget: prod\n```");
    expect(args).toEqual({ options: { mode: "fast", retries: "3" }, target: "prod" });
  });

  it("falls back to the old reading when the block isn't YAML it can read", () => {
    const args = argsOf("```edit\npath: a.py\nedits:\n  - oldText: x\n        newText: misaligned\n```");
    expect(args.edits).toEqual([]);
  });

  it("leaves a string param's indented lines alone, as before", () => {
    const args = argsOf("```bash\n  echo indented\n```");
    expect(args.command).toBe("  echo indented");
  });
});

describe("multi-line string values in a header-only fence (#82)", () => {
  // opencode's `edit`: every param is a header line (no body, no edit pair).
  const ocEdit: ToolDef = {
    type: "function",
    function: {
      name: "edit",
      description: "Performs exact string replacements in files.",
      parameters: {
        type: "object",
        properties: { path: { type: "string" }, oldString: { type: "string" }, newString: { type: "string" }, replaceAll: { type: "boolean" } },
        required: ["path", "oldString", "newString"],
      },
    },
  };
  const read: ToolDef = {
    type: "function",
    function: { name: "read", parameters: { type: "object", properties: { path: { type: "string" }, offset: { type: "number" }, limit: { type: "number" } } } },
  };
  const specs = buildSpecMap([ocEdit, read, bash]);
  const argsOf = (text: string) => {
    const { calls } = parseFencedToolCalls(text, specs);
    expect(calls).toHaveLength(1);
    return JSON.parse(calls[0].function.arguments);
  };

  it("reads both values whole — verbatim from Sonnet 5 in opencode, which lost newString", () => {
    const args = argsOf("```edit\npath: calc.py\noldString: def add(a, b):\n    return a - b\nnewString: def add(a, b):\n    return a + b\n```");
    expect(args).toEqual({ path: "calc.py", oldString: "def add(a, b):\n    return a - b", newString: "def add(a, b):\n    return a + b" });
  });

  it("ends a value at the next key, which keeps its type", () => {
    const args = argsOf("```edit\npath: a.py\noldString: x = 1\ny = 2\nnewString: x = 3\ny = 4\nreplaceAll: true\n```");
    expect(args).toEqual({ path: "a.py", oldString: "x = 1\ny = 2", newString: "x = 3\ny = 4", replaceAll: true });
  });

  it("keeps blank lines inside a value and drops the trailing ones", () => {
    const args = argsOf("```edit\npath: a.py\noldString: def f():\n\n    pass\n\nnewString: def f():\n    return 1\n\n\n```");
    expect(args.oldString).toBe("def f():\n\n    pass");
    expect(args.newString).toBe("def f():\n    return 1");
  });

  it("reads `key: |` as a block scalar and an empty `key:` as an indented block", () => {
    const args = argsOf("```edit\npath: a.py\noldString: |\n  if x:\n      y()\nnewString:\n  if x:\n      z()\n```");
    expect(args.oldString).toBe("if x:\n    y()\n");
    expect(args.newString).toBe("if x:\n    z()");
  });

  it("leaves one-line values and a clean read fence as they were", () => {
    expect(argsOf("```edit\npath: a.py\noldString: return a - b\nnewString: return a + b\n```"))
      .toEqual({ path: "a.py", oldString: "return a - b", newString: "return a + b" });
    expect(argsOf("```read\npath: src/main.py\noffset: 10\nlimit: 20\n```")).toEqual({ path: "src/main.py", offset: 10, limit: 20 });
  });

  it("doesn't touch a tool with a body: the header still ends at the first non-key line", () => {
    const write: ToolDef = { type: "function", function: { name: "write", parameters: { type: "object", properties: { path: { type: "string" }, content: { type: "string" } } } } };
    const { calls } = parseFencedToolCalls("```write\npath: a.txt\nhello\nworld\n```", buildSpecMap([write]));
    expect(JSON.parse(calls[0].function.arguments)).toEqual({ path: "a.txt", content: "hello\nworld" });
  });
});

describe("Codex and Claude Code shells", () => {
  const tool = (name: string, properties: Record<string, { type?: string }>, description: string): ToolDef => ({
    type: "function",
    function: { name, description, parameters: { type: "object", properties } },
  });
  // Shapes as captured from Codex 0.157 and Claude Code 2.1.286 behind copilot-api.
  const execCommand = tool("exec_command", { cmd: { type: "string" }, workdir: { type: "string" }, yield_time_ms: { type: "number" } }, "Runs a command in a PTY, returning output or a session ID for ongoing interaction.");
  const shellCommand = tool("shell_command", { command: { type: "string" }, workdir: { type: "string" } }, "Runs a shell command and returns its output.");
  const CODE_MODE_DESCRIPTION = "Run JavaScript code to orchestrate/compose tool calls\n- Evaluates the provided JavaScript code in a fresh V8 isolate as an async module.";
  const codeModeExec = tool("functions__exec", { input: { type: "string" } }, CODE_MODE_DESCRIPTION);
  const claudeBash = tool("Bash", { command: { type: "string" }, description: { type: "string" } }, "Executes a given bash command.\n\nThis tool runs Git Bash (POSIX sh), not cmd.exe or PowerShell.");
  const claudePowerShell = tool("PowerShell", { command: { type: "string" } }, "Executes a given PowerShell command with optional timeout.");

  it("routes ```bash to Codex's exec_command and shell_command", () => {
    for (const [shell, param] of [[execCommand, "cmd"], [shellCommand, "command"]] as const) {
      const { calls } = parseFencedToolCalls("```bash\nls -la\n```", buildSpecMap([shell]));
      expect(calls, shell.function.name).toHaveLength(1);
      expect(calls[0].function.name).toBe(shell.function.name);
      expect(JSON.parse(calls[0].function.arguments)).toEqual({ [param]: "ls -la" });
    }
  });

  it("never takes Code Mode's JavaScript exec for a shell while a real one exists", () => {
    expect(findShellTool([codeModeExec, execCommand])?.function.name).toBe("exec_command");
    const directExec = tool("exec", { input: { type: "string" } }, CODE_MODE_DESCRIPTION);
    expect(findShellTool([directExec, shellCommand])?.function.name).toBe("shell_command");
  });

  // Through /v1/responses every custom (freeform) tool has one `input` param, and Codex 0.173 puts
  // every tool in a namespace.
  const applyPatch = tool("apply_patch", { input: { type: "string" } }, "Use the `apply_patch` tool to edit files. This is a FREEFORM tool.");
  it("doesn't take a freeform tool's one input param for a shell", () => {
    expect(findShellTool([applyPatch, codeModeExec])?.function.name).toBe("functions__exec");
    expect(findShellTool([applyPatch, tool("js_repl", { input: { type: "string" } }, "Run JavaScript")])).toBeUndefined();
    expect(findShellTool([applyPatch, tool("run_shell", { input: { type: "string" } }, "Runs a command")])?.function.name).toBe("run_shell");
    expect(findShellTool([tool("runner", { script: { type: "string" } }, "Runs a script")])?.function.name).toBe("runner");
  });

  it("knows a shell inside a namespace by its name and command param", () => {
    const namespaced = tool("functions__exec_command", { cmd: { type: "string" }, workdir: { type: "string" } }, "Runs a command in a PTY");
    expect(findShellTool([applyPatch, namespaced])?.function.name).toBe("functions__exec_command");
    expect(findRecognizedShellTool([applyPatch, namespaced])?.function.name).toBe("functions__exec_command");
    expect(findShellTool([tool("functions.shell_command", { command: { type: "string" } }, "Runs a shell command")])?.function.name).toBe("functions.shell_command");
    // A plain shell still comes first, and a namespaced tool without a command param isn't one.
    expect(findShellTool([namespaced, claudeBash])?.function.name).toBe("Bash");
    expect(findShellTool([tool("mcp__tasks__run", { task: { type: "string" } }, "Runs a saved task")])).toBeUndefined();
    const { calls } = parseFencedToolCalls("```bash\nls -la\n```", buildSpecMap([applyPatch, namespaced]));
    expect(calls.map((c) => [c.function.name, JSON.parse(c.function.arguments)])).toEqual([["functions__exec_command", { cmd: "ls -la" }]]);
  });

  it("wraps a ```bash body as a nested exec_command call for Code Mode", () => {
    const { calls } = parseFencedToolCalls("```bash\necho 'hi' && ls\n```", buildSpecMap([codeModeExec]));
    expect(calls).toHaveLength(1);
    expect(calls[0].function.name).toBe("functions__exec");
    const { input } = JSON.parse(calls[0].function.arguments);
    expect(input).toBe(codeModeShellScript("echo 'hi' && ls"));
    expect(input).toContain(`tools.exec_command({ cmd: ${JSON.stringify("echo 'hi' && ls")}`);
    expect(unwrapCodeModeShellScript(input)).toBe("echo 'hi' && ls");
  });

  it("round-trips commands with quotes, backslashes and newlines", () => {
    const command = "cat > a.py <<'EOF'\nprint(\"a\\tb\")\nEOF\nGet-ChildItem C:\\Users";
    expect(unwrapCodeModeShellScript(codeModeShellScript(command))).toBe(command);
    expect(unwrapCodeModeShellScript("const r = 1;")).toBeNull();
  });

  it("passes JavaScript through a fence named after the Code Mode tool, and wraps a command", () => {
    const specs = buildSpecMap([codeModeExec]);
    const js = "const r = await tools.exec_command({cmd: \"ls\"});\ntext(JSON.stringify(r));";
    const asJs = parseFencedToolCalls("```functions__exec\n" + js + "\n```", specs).calls[0];
    expect(JSON.parse(asJs.function.arguments).input).toBe(js);
    const asShell = parseFencedToolCalls("```functions__exec\nls -la\n```", specs).calls[0];
    expect(JSON.parse(asShell.function.arguments).input).toBe(codeModeShellScript("ls -la"));
  });

  it("presents Code Mode as a shell, not as its JavaScript API", () => {
    const defs = formatFencedToolDefinitions([codeModeExec], "baseline");
    expect(defs).toContain("```functions__exec\n<command>\n```");
    expect(defs).toContain("WRITING A SHELL SCRIPT");
    expect(defs).not.toContain("V8 isolate");
  });

  it("renders a past Code Mode call as the command the model wrote", () => {
    const spec = deriveFencedSpec(codeModeExec);
    expect(renderFencedCall(spec, { input: codeModeShellScript("cat a.txt") })).toBe("```functions__exec\ncat a.txt\n```");
  });

  it("sends PowerShell fences to Claude Code's PowerShell tool and bash to its Git Bash", () => {
    const specs = buildSpecMap([claudeBash, claudePowerShell]);
    expect(parseFencedToolCalls("```powershell\nGet-ChildItem\n```", specs).calls[0].function.name).toBe("PowerShell");
    expect(parseFencedToolCalls("```bash\nls\n```", specs).calls[0].function.name).toBe("Bash");
    // Without a PowerShell tool every shell fence still reaches the one shell (#7).
    const bashOnly = buildSpecMap([claudeBash]);
    expect(parseFencedToolCalls("```powershell\nGet-ChildItem\n```", bashOnly).calls[0].function.name).toBe("Bash");
  });

  it("doesn't tell the model Claude Code's Git Bash tool runs PowerShell", () => {
    expect(hostPlatformNote(claudeBash, "win32")).toBe("");
    const both = hostPlatformNote(claudeBash, "win32", undefined, claudePowerShell);
    expect(both).toContain("HOST PLATFORM: Windows");
    expect(both).toContain("Git Bash");
    expect(both).toContain("```powershell");
    expect(both).not.toContain("runs PowerShell on a real Windows machine");
    expect(hostPlatformNote(claudeBash, "linux", undefined, claudePowerShell)).toBe("");
    // Codex's exec_command does run PowerShell on Windows: that note stands.
    expect(hostPlatformNote(execCommand, "win32")).toContain("runs PowerShell on a real Windows machine");
  });

  it("reads Claude Code's Git Bash as POSIX, though its description names PowerShell to rule it out", () => {
    expect(shellDialect(claudeBash, "win32")).toBe("posix");
    // Code Mode's description is its JavaScript API: the host decides, whatever shells it names.
    const codeModeNamingBash = tool("functions__exec", { input: { type: "string" } }, `${CODE_MODE_DESCRIPTION}\n- Nested tools run a bash command through exec_command.`);
    expect(shellDialect(codeModeNamingBash, "win32")).toBe("powershell");
    expect(hostPlatformNote(codeModeNamingBash, "win32")).toContain("runs PowerShell on a real Windows machine");
  });

  it("compares a restated Code Mode call by its command, not by the wrapper", () => {
    const specs = buildSpecMap([codeModeExec]);
    const commands = (text: string) => parseFencedToolCalls(text, specs).calls
      .map((c) => unwrapCodeModeShellScript(JSON.parse(c.function.arguments).input));
    // Two different commands stay two calls, as they do for any other shell…
    expect(commands("```bash\nls\n```\nSorry, wrong one. This is the command:\n```bash\ncat notes.txt\n```"))
      .toEqual(["ls", "cat notes.txt"]);
    // …and a corrected copy of the same one still replaces it.
    expect(commands("```bash\nls -la</bash>\n```\nOops, here is the same command, correctly formatted:\n```bash\nls -la\n```"))
      .toEqual(["ls -la"]);
  });

  it("reads Claude Code and Codex fences through the CommonMark scanner and reports unreadable ones", () => {
    const claudeSpecs = buildSpecMap([claudeBash, claudePowerShell]);
    expect(parseFencedToolCalls("```bash\nls -la\n```And then tell me.", claudeSpecs).calls[0]).toMatchObject({
      function: { name: "Bash", arguments: JSON.stringify({ command: "ls -la" }) },
    });
    expect(parseFencedToolCalls("```POWERSHELL\nGet-ChildItem</POWERSHELL>\n```", claudeSpecs).calls[0]).toMatchObject({
      function: { name: "PowerShell", arguments: JSON.stringify({ command: "Get-ChildItem" }) },
    });
    expect(unreadableToolFence("Let me inspect it.\n```Bash\nls -la", claudeSpecs)).toEqual({
      name: "Bash",
      reason: "its closing ``` never came on a line of its own",
    });

    const codexSpecs = buildSpecMap([codeModeExec]);
    const glued = parseFencedToolCalls("```bash\nls -la\n```I'll inspect the files next.", codexSpecs).calls;
    expect(glued).toHaveLength(1);
    expect(unwrapCodeModeShellScript(JSON.parse(glued[0].function.arguments).input)).toBe("ls -la");
    expect(unreadableToolFence("```functions__exec\nls -la", codexSpecs)).toEqual({
      name: "functions__exec",
      reason: "its closing ``` never came on a line of its own",
    });
  });
});

describe("strippedTypeMember (a PowerShell [Type]:: M365 stripped, §40 F111)", () => {
  const execTool: ToolDef = {
    type: "function",
    function: { name: "exec_command", description: "Runs a command.", parameters: { type: "object", properties: { cmd: { type: "string" } }, required: ["cmd"] } },
  };
  const call = (cmd: string) => ({ id: "c", type: "function" as const, function: { name: "exec_command", arguments: JSON.stringify({ cmd }) } });

  it("finds the member whose type was deleted, in Codex's Windows shell", () => {
    expect(strippedTypeMember(call("$u = :Replace($c, 'a', 'b')\nSet-Content f $u"), [execTool], "win32")).toBe(":Replace");
    expect(strippedTypeMember(call("if (:IsNullOrWhiteSpace($t)) { 'empty' }"), [execTool], "win32")).toBe(":IsNullOrWhiteSpace");
    expect(strippedTypeMember(call("$nl = :NewLine"), [execTool], "win32")).toBe(":NewLine");
  });

  it("leaves whole type names, scopes, drives and labels alone", () => {
    for (const cmd of [
      "$u = [regex]::Replace($c, 'a', 'b')",
      "[System.IO.File]::Exists('a')",
      "$env:Path; $script:count = 1; Get-Item Env:PATH; cd C:\\work",
      ":outer foreach ($x in 1..3) { break outer }",
      "Write-Output \"time: $(Get-Date)\"",
    ]) expect(strippedTypeMember(call(cmd), [execTool], "win32"), cmd).toBeNull();
  });

  it("only judges a PowerShell shell", () => {
    expect(strippedTypeMember(call("$u = :Replace($c, 'a', 'b')"), [execTool], "linux")).toBeNull();
  });
});

describe("the Windows PowerShell host note", () => {
  it("asks for full dotted .NET type names", () => {
    const note = hostPlatformNote({ type: "function", function: { name: "exec_command", description: "Runs a command.", parameters: { type: "object", properties: { cmd: { type: "string" } } } } }, "win32");
    expect(note).toContain("[System.Text.RegularExpressions.Regex]::Replace(...)");
  });
});

describe("fencedCallNames: the word after the backticks of each call", () => {
  const specs = buildSpecMap([bash]);
  const names = (text: string) => fencedCallNames(text, specs);

  it("gives one word for each call, as the model wrote it", () => {
    expect(names("```sh\nls\n```\ntext\n```Bash\npwd\n```")).toEqual(["sh", "Bash"]);
    expect(names("No call here.\n```python\nprint(1)\n```")).toEqual([]);
    expect(parseFencedToolCalls("```sh\nls\n```\ntext\n```Bash\npwd\n```", specs).calls).toHaveLength(2);
  });

  it("gives one word for a call that the model wrote twice, the corrected copy's", () => {
    const first = "cd /tmp/proj && for f in logs/*.txt; do mv \"$f\" \"${f%.txt}.log\"; done && ls logs; grep -n 'href\\|src' index.html";
    const reply = "```bash\n" + first + "\n```\n\nOops, that pattern is wrong. Here is the same command, correctly formatted:\n\n```shell\n" + first.replace("href\\|src", "href") + "\n```";
    expect(parseFencedToolCalls(reply, specs).calls).toHaveLength(1);
    expect(names(reply)).toEqual(["shell"]);
  });

  it("gives the word of a call that native markup ends in place of its closing fence", () => {
    expect(parseFencedToolCalls("```bash\nls\n</invoke>", specs).calls).toHaveLength(1);
    expect(names("```bash\nls\n</invoke>")).toEqual(["bash"]);
    // A call that never closed is no call, and has no word here.
    expect(names("```bash\nls")).toEqual([]);
  });
});

describe("unwrapToolTextBlocks (the synthetic reply tool's block, hyp §69 F192)", () => {
  const reply: ToolDef = {
    type: "function",
    function: { name: "reply", parameters: { type: "object", properties: { text: { type: "string" } }, required: ["text"] } },
  };
  const specs = buildSpecMap([reply, bash]);
  const unwrap = (text: string) => unwrapToolTextBlocks(text, specs, "reply");

  it("replaces a block by its text and keeps the text around it", () => {
    expect(unwrap("```reply\nHTTP 404 means Not Found.\n```")).toBe("HTTP 404 means Not Found.");
    expect(unwrap("The build failed on the lint step.\n\n```reply\nShall I fix the lint errors?\n```"))
      .toBe("The build failed on the lint step.\n\nShall I fix the lint errors?");
    expect(unwrap("```reply\nHTTP 404 means Not Found.\n```\n\nThe server found no resource at that URL."))
      .toBe("HTTP 404 means Not Found.\n\nThe server found no resource at that URL.");
    expect(unwrap("```reply\nPart one.\n```\n\n```reply\nPart two.\n```")).toBe("Part one.\n\nPart two.");
    const none = "No block here.\n```python\nprint(1)\n```";
    expect(unwrap(none)).toBe(none);
  });

  it("ends a block at its last bare fence when blocks inside it open with a bare line", () => {
    // `claude-sonnet`, Dec 2 2026: a ```python block, then the output in a block that opens with a bare line.
    const answer = "Code:\n\n```python\nprint(1)\n```\n\nOutput:\n```\n1\n```\n\nDone.";
    expect(unwrap("```reply\n" + answer + "\n```")).toBe(answer);
    const sample = "Sample:\n\n```\n M a.py\n?? b.txt\n```\n\nTwo codes.";
    expect(unwrap("```reply\n" + sample + "\n```")).toBe(sample);
    const tree = "Layout:\n```\nsrc/\n```\nand:\n```\ndist/\n```\nThat is all.";
    expect(unwrap("```reply\n" + tree + "\n```")).toBe(tree);
  });

  it("takes a block that never closed to the end of the text", () => {
    expect(unwrap("```reply\nHTTP 404 means Not Found.")).toBe("HTTP 404 means Not Found.");
    // `claude-sonnet`, Dec 2 2026: three ```bash blocks inside, and no closing fence.
    const commands = "Create it:\n```bash\npython3 -m venv .venv\n```\n\nTip: name it .venv.";
    expect(unwrap("```reply\n" + commands)).toBe(commands);
    const sample = "Sample:\n```\nfoo\n```\nThat is all.";
    expect(unwrap("```reply\n" + sample)).toBe(sample);
    // A closer glued to the last line, as scanFences takes it.
    expect(unwrap("```reply\nThe answer is 42.```")).toBe("The answer is 42.");
  });

  it("ends a block at the next reply opener", () => {
    expect(unwrap("```reply\nA:\n```\nx\n```\nend A\n```\n\n```reply\nB:\n```\ny\n```\nend B\n```"))
      .toBe("A:\n```\nx\n```\nend A\n\nB:\n```\ny\n```\nend B");
    expect(unwrap("```reply\nA\n```reply\nB\n```")).toBe("A\nB");
  });

  it("leaves a call after the block as it is", () => {
    expect(unwrap("```reply\nI'll list the files first.\n```\n\n```bash\nls -la\n```"))
      .toBe("I'll list the files first.\n\n```bash\nls -la\n```");
    expect(unwrap("```reply\nIt prints:\n```\nfoo\n```\nChecking it.\n```\n\n```bash\nls\n```"))
      .toBe("It prints:\n```\nfoo\n```\nChecking it.\n\n```bash\nls\n```");
    expect(unwrap("```reply\nI'll write the file.\n```\n```bash\ncat > a.txt <<'EOF'\nhello"))
      .toBe("I'll write the file.\n```bash\ncat > a.txt <<'EOF'\nhello");
    expect(unwrap("```bash\nls\n```\n```reply\nThe files are listed.\n```")).toBe("```bash\nls\n```\nThe files are listed.");
  });

  it("leaves a reply line inside another block as it is", () => {
    const doc = "```markdown\nUse it like this:\n```reply\n<text>\n```\n```";
    expect(unwrap(doc)).toBe(doc);
    const heredoc = "```bash\ncat > README.md <<'EOF'\n```reply\n<text>\n```\nEOF\n```";
    expect(unwrap(heredoc)).toBe(heredoc);
  });

  it("reads a block that never closed, then a tool block and one closing fence, as one block", () => {
    // The closing fence is the tool block's: the ```reply block holds all of it.
    expect(unwrap("```reply\nI'll list the files.\n```bash\nls -la\n```")).toBe("I'll list the files.\n```bash\nls -la\n```");
  });

  it("with keep false, leaves out a block that closed and keeps one that never closed as it was written", () => {
    const outside = (text: string) => unwrapToolTextBlocks(text, specs, "reply", false);
    expect(outside("```reply\nRun it like this:\n```bash\nls\n```\nThat is all.\n```")).toBe("");
    expect(outside("Before.\n```reply\nThe answer.\n```\nAfter.")).toBe("Before.\nAfter.");
    expect(outside("```reply\nPart one.\n```\n\n```reply\nPart two.\n```")).toBe("");
    expect(outside("Sure: ```reply\nYes.\n```")).toBe("Sure:");
    expect(outside("```reply\nI'll write the file.\n```\n```bash\ncat > a.txt <<'EOF'\nhello")).toBe("```bash\ncat > a.txt <<'EOF'\nhello");
    // Never closed: its end is unknown, so it stays, opening line and all. The scanner reads a tool block in it as nested.
    const open = "```reply\nCreate it:\n```bash\npython3 -m venv .venv";
    expect(outside(open)).toBe(open);
    const none = "No block here.\n```python\nprint(1)\n```";
    expect(outside(none)).toBe(none);
  });

  it("with keep false, leaves the samples of a block that never closed out too (F193)", () => {
    const outside = (text: string) => unwrapToolTextBlocks(text, specs, "reply", false);
    // Two bare fences, so the block never closed: they hold a sample, and the scanner would end the block at the first of them.
    expect(outside("```reply\nYou write:\n\n```\n```bash\necho hi\n```\n```\n\nThat is the source."))
      .toBe("```reply\nYou write:\n\n\nThat is the source.");
    // A tool block that stands in the block itself stays, nested for the scanner.
    expect(outside("```reply\nSample:\n```\nfoo\n```\nThen:\n```bash\nls\n```")).toBe("```reply\nSample:\nThen:\n```bash\nls\n```");
  });

  it("takes the words after the name on the opening line as the block's first line", () => {
    expect(unwrap("```reply HTTP 404 means Not Found.\nThe server found nothing at that URL.\n```"))
      .toBe("HTTP 404 means Not Found.\nThe server found nothing at that URL.");
    expect(unwrap("```reply Yes.\nSecond line.\n```")).toBe("Yes.\nSecond line.");
    expect(unwrap("```reply HTTP 404 means Not Found.\nThe server found nothing at that URL."))
      .toBe("HTTP 404 means Not Found.\nThe server found nothing at that URL.");
    // For the parser, a block that never closed has those words on a line of their own: its opening line then reads as an opener.
    expect(unwrapToolTextBlocks("```reply I'll list the files for you.\n```bash\nls -la\n```", specs, "reply", false))
      .toBe("```reply\nI'll list the files for you.\n```bash\nls -la\n```");
  });

  it("counts a sample between bare fences that holds a tool block into the block", () => {
    const outside = (text: string) => unwrapToolTextBlocks(text, specs, "reply", false);
    // `claude-sonnet`, Dec 2 2026: the Markdown source of a code block. The sample's opening fence is followed by its first line directly.
    const sample = "In Markdown you write it like this:\n\n```\n```bash\necho hi\n```\n```\n\nThat is the source.";
    expect(unwrap("```reply\n" + sample + "\n```")).toBe(sample);
    expect(outside("```reply\n" + sample + "\n```")).toBe("");
    // `claude-opus-4.8`, the same day: bare fences of four backticks. One of them closes a block of three for the scanner.
    const four = "The source:\n\n````\n```bash\necho hi\n```\n````\n\nDone.";
    expect(unwrap("```reply\n" + four + "\n```")).toBe(four);
    expect(outside("```reply\n" + four + "\n```")).toBe("");
    // A ```markdown sample that holds a block opening with a bare fence, then a tool block after a blank line.
    const readme = "A README:\n```markdown\n# T\n```\nout\n```\n\n```bash\nnpm test\n```\n```\nDone.";
    expect(unwrap("```reply\n" + readme + "\n```")).toBe(readme);
    expect(outside("```reply\n" + readme + "\n```")).toBe("");
  });

  it("ends a block that holds no block at its first bare fence when a blank line follows that fence", () => {
    // A sentence, then a call, then text between bare fences: counted to its last bare fence, the block would hold the call.
    const reply = "```reply\nI'll list the files.\n```\n\n```bash\nls\n```\nOutput:\n```\nfile1\n```";
    expect(unwrap(reply)).toBe("I'll list the files.\n\n```bash\nls\n```\nOutput:\n```\nfile1\n```");
    expect(unwrapToolTextBlocks(reply, specs, "reply", false)).toBe("\n```bash\nls\n```\nOutput:\n```\nfile1\n```");
    // Not without the blank line: that is the form of a sample whose first line is a tool block's.
    const tight = "```reply\nI'll list the files.\n```\n```bash\nls\n```\nOutput:\n```\nfile1\n```";
    expect(unwrapToolTextBlocks(tight, specs, "reply", false)).toBe("");
    // A block, a blank line, then text that holds a sample between bare fences, and the call (`claude-sonnet`,
    // Dec 13). Counted to its last bare fence, the block would end at the sample's closing fence: its own
    // closing fence and the sample's opening one would be a pair around the sentence between them, and the
    // sample's lines would be text.
    const after = "\nHere's what the output looks like:\n\n```\na3f9c12 Fix typo in README\n8e21b04 Add word frequency feature\n```\n\nNow let me run it in your project:\n\n```bash\ngit log --oneline -5\n```";
    const live = "```reply\n`git log --oneline -5` prints the five most recent commits.\n```\n" + after;
    expect(unwrap(live)).toBe("`git log --oneline -5` prints the five most recent commits.\n" + after);
    expect(unwrapToolTextBlocks(live, specs, "reply", false)).toBe(after);
    // The same for a block of another language, for a bare fence and for a tilde block after the blank line.
    for (const next of ["```python\nprint(1)\n```\n\n```\n1\n```", "```\n1\n```\nDone.", "~~~\n```\n1\n```\n~~~\n\n```\n2\n```"]) {
      expect(unwrap("```reply\nIt prints:\n```\n\n" + next)).toBe("It prints:\n\n" + next);
      expect(unwrapToolTextBlocks("```reply\nIt prints:\n```\n\n" + next, specs, "reply", false)).toBe("\n" + next);
    }
    // A sample's opening fence is followed by the sample's first line: the block holds the sample.
    const sample = "It prints:\n```\na3f9c12 Fix typo in README\n```\n\nThe first column is the commit's hash.";
    expect(unwrap("```reply\n" + sample + "\n```")).toBe(sample);
    expect(unwrapToolTextBlocks("```reply\n" + sample + "\n```", specs, "reply", false)).toBe("");
    // A block that holds a block of its own is counted to its last bare fence, with a blank line after an earlier one too.
    const holds = "The file:\n```json\n{}\n```\nIt prints:\n```\n1\n```\n\nDone.";
    expect(unwrap("```reply\n" + holds + "\n```")).toBe(holds);
  });

  it("with keep false, returns each block that it left out and the offset where it was", () => {
    const leftOut: LeftOutBlock[] = [];
    const reply = "```bash\nls\n```\n\n```reply\nOops, here it is again:\n```\n\n```bash\nls -la\n```";
    expect(unwrapToolTextBlocks(reply, specs, "reply", false, leftOut)).toBe("```bash\nls\n```\n\n\n```bash\nls -la\n```");
    // The offset of the line that follows the block, the block as the model wrote it, and the text that it holds.
    expect(leftOut).toEqual([{ at: "```bash\nls\n```\n\n".length, text: "```reply\nOops, here it is again:\n```", holds: "Oops, here it is again:" }]);
    // Two blocks, in the order of the text. The offset of one at the end is the result's length.
    const two: LeftOutBlock[] = [];
    expect(unwrapToolTextBlocks("```reply\nOne.\n```\nBetween.\n```reply\nTwo.\n```", specs, "reply", false, two)).toBe("Between.");
    expect(two).toEqual([
      { at: 0, text: "```reply\nOne.\n```", holds: "One." },
      { at: "Between.".length, text: "```reply\nTwo.\n```", holds: "Two.", last: true },
    ]);
    // The prose ahead of an opener on its line stays in the result, and is not in the block.
    const mid: LeftOutBlock[] = [];
    expect(unwrapToolTextBlocks("Sure: ```reply\nYes.\n```\nDone.", specs, "reply", false, mid)).toBe("Sure:\nDone.");
    expect(mid).toEqual([{ at: "Sure:\n".length, text: "```reply\nYes.\n```", holds: "Yes." }]);
    // Nothing for a block that never closed, which stays in the result, nor with keep true.
    const none: LeftOutBlock[] = [];
    unwrapToolTextBlocks("```reply\nCreate it:\n```bash\nls", specs, "reply", false, none);
    unwrapToolTextBlocks("```reply\nYes.\n```", specs, "reply", true, none);
    expect(none).toEqual([]);
  });

  it("reads a block that was left out between two copies of a call as the text between them (F193)", () => {
    const first = "cd /tmp/proj && for f in logs/*.txt; do mv \"$f\" \"${f%.txt}.log\"; done && ls logs; grep -n 'href\\|src' index.html";
    const second = first.replace("href\\|src", "href");
    const said = "```reply\nOops, that pattern is wrong. Here is the same command, correctly formatted:\n```";
    const reply = "```bash\n" + first + "\n```\n\n" + said + "\n\n```bash\n" + second + "\n```";
    const leftOut: LeftOutBlock[] = [];
    const outside = unwrapToolTextBlocks(reply, specs, "reply", false, leftOut);
    const commands = (calls: Array<{ function: { arguments: string } }>) => calls.map((c) => JSON.parse(c.function.arguments).command);
    // Without the block the text between the copies is empty: two calls, and the first one's span ends at its own fence.
    expect(commands(parseFencedToolCalls(outside, specs).calls)).toEqual([first, second]);
    expect(findFirstToolFence(outside, specs)!.end).toBeLessThan(outside.length);
    // With it, the second copy replaces the first, and the call's span covers both.
    expect(commands(parseFencedToolCalls(outside, specs, leftOut).calls)).toEqual([second]);
    expect(findFirstToolFence(outside, specs, leftOut)).toEqual({ start: 0, end: outside.length });
    // A block ahead of the first copy is not between them.
    const ahead: LeftOutBlock[] = [];
    const moved = unwrapToolTextBlocks(said + "\n\n```bash\n" + first + "\n```\n\n```bash\n" + second + "\n```", specs, "reply", false, ahead);
    expect(ahead).toHaveLength(1);
    expect(parseFencedToolCalls(moved, specs, ahead).calls).toHaveLength(2);
  });

  it("with keep false, gives the text that a left-out block holds as keep true writes it", () => {
    const held = (text: string) => {
      const leftOut: LeftOutBlock[] = [];
      unwrapToolTextBlocks(text, specs, "reply", false, leftOut);
      return leftOut.map((block) => block.holds);
    };
    // The words on the opening line are the block's first line, and a block's own indent is taken off its lines.
    expect(held("```reply ## Plan\nCheck the files.\n```")).toEqual(["## Plan\nCheck the files."]);
    expect(held("  ```reply\n  ## Plan\n  Check the files.\n  ```")).toEqual(["## Plan\nCheck the files."]);
    // The code blocks inside a block are part of what it holds, fence lines and all.
    const answer = "Run it:\n```bash\nnpm test\n```\nIt prints:\n```\nok\n```\nDone.";
    expect(held("```reply\n" + answer + "\n```")).toEqual([answer]);
    // The result with each block's text put back where the block was is the text that keep true gives, apart from
    // line breaks at its two ends: ahead of the line that followed the block, or after the last line for a block
    // that stood there.
    const texts = [
      "```reply\nOne.\n```\nBetween.\n```reply\nTwo.\n```",
      "Sure: ```reply\nYes.\n```\nDone.",
      "```reply\n" + answer + "\n```\n\n```bash\nls\n```",
      "```bash\nls\n```\n\n```reply\nOne.\n```\n```reply\nTwo.\n```",
      "A\n\n```reply\nB\n```",
      "A\n```reply\nB\n```\n",
      "```reply\nThe whole reply.\n```",
    ];
    for (const text of texts) {
      const leftOut: LeftOutBlock[] = [];
      const outside = unwrapToolTextBlocks(text, specs, "reply", false, leftOut);
      let whole = "";
      let cursor = 0;
      for (const block of leftOut.filter((b) => !b.last)) {
        whole += outside.slice(cursor, block.at) + block.holds + "\n";
        cursor = block.at;
      }
      whole += outside.slice(cursor);
      for (const block of leftOut.filter((b) => b.last)) whole += "\n" + block.holds;
      const ends = /^\n+|\n+$/g;
      expect(whole.replace(ends, "")).toBe(unwrap(text).replace(ends, ""));
    }
  });

  it("gives the document guard the text around the calls with the left-out blocks' text in place (F193)", () => {
    const around = (text: string) => {
      const leftOut: LeftOutBlock[] = [];
      const outside = unwrapToolTextBlocks(text, specs, "reply", false, leftOut);
      return textAroundToolCalls(outside, specs, leftOut);
    };
    const two = "```bash\nls\n```\n\n```bash\ncat package.json\n```";
    // A block ahead of the first call is in both texts, as the same reply written as prose has it.
    expect(around("```reply\n## Plan\n\nCheck the files.\n```\n\n" + two)).toEqual({ before: "## Plan\n\nCheck the files.\n\n", outside: "## Plan\n\nCheck the files.\n\n\n\n" });
    // A block between two calls, and one after the last, are beside the calls and not ahead of the first.
    expect(around("Intro.\n```bash\nls\n```\n```reply\n## Usage\n```\n```bash\npwd\n```\n```reply\nDone.\n```"))
      .toEqual({ before: "Intro.\n", outside: "Intro.\n\n## Usage\n\nDone." });
    // A block between two copies of a restated call is inside that call, like prose between them.
    const first = "cd /tmp/proj && for f in logs/*.txt; do mv \"$f\" \"${f%.txt}.log\"; done && ls logs; grep -n 'href\\|src' index.html";
    const second = first.replace("href\\|src", "href");
    const restated = "```bash\n" + first + "\n```\n\n```reply\nOops, that pattern is wrong. Here is the same command, correctly formatted:\n```\n\n```bash\n" + second + "\n```";
    expect(around("```reply\nFirst the logs.\n```\n" + restated + "\n```reply\nThen the index.\n```\n```bash\nls\n```"))
      .toEqual({ before: "First the logs.\n", outside: "First the logs.\n\nThen the index.\n" });
    // A tool block inside a block is text there, and no call: the reply's one call is the one outside.
    expect(around("```reply\nRun it:\n```bash\nnpm test\n```\n```\n```bash\nls\n```"))
      .toEqual({ before: "Run it:\n```bash\nnpm test\n```\n", outside: "Run it:\n```bash\nnpm test\n```\n" });
    // No fenced call: nothing to measure around.
    expect(around("```reply\nJust an answer.\n```")).toBeNull();
  });

  it("reads an opener as scanFences does", () => {
    expect(unwrap("```Reply\nYes.\n```")).toBe("Yes.");
    expect(unwrap("~~~reply\nYes.\n~~~")).toBe("Yes.");
    // A longer fence: the three-backtick lines inside it are its text.
    expect(unwrap("````reply\nUse:\n```\nfoo\n```\n````")).toBe("Use:\n```\nfoo\n```");
    expect(unwrap("Sure: ```reply\nYes.\n```")).toBe("Sure:\nYes.");
    expect(unwrap("- Answer:\n  ```reply\n  Yes.\n  ```")).toBe("- Answer:\nYes.");
    // A fence line whose text reads as prose opens nothing.
    const prose = "```Here is the plan for you\n```reply\nYes.\n```";
    expect(unwrap(prose)).toBe("```Here is the plan for you\nYes.");
  });

  it("skips a block of the other fence character that closes: the fences inside it are its text", () => {
    const outside = (text: string) => unwrapToolTextBlocks(text, specs, "reply", false);
    // Two bare backtick fences and a tool block in a tilde block after the reply block. Counted as the reply
    // block's own, the two fences end it inside the tilde block, and the tool block after them stands outside.
    const guide = "~~~\nInstall:\n\n```\nnpm install\n```\n\n```bash\nrm -rf dist\n```\n~~~";
    expect(unwrap("```reply\nHere is the guide.\n```\n\n" + guide)).toBe("Here is the guide.\n\n" + guide);
    expect(outside("```reply\nHere is the guide.\n```\n\n" + guide)).toBe("\n" + guide);
    expect(parseFencedToolCalls(outside("```reply\nHere is the guide.\n```\n\n" + guide), specs).calls).toHaveLength(0);
    // Inside the block too: a tilde block that shows one fence line leaves the block's own fence the only one.
    expect(unwrap("```reply\nA fence line:\n~~~\n```\n~~~\nThat is all.\n```")).toBe("A fence line:\n~~~\n```\n~~~\nThat is all.");
    // A block written with tildes holds its backtick blocks, and its own fence ends it.
    expect(unwrap("~~~reply\nSample:\n```\nout\n```\nThen:\n```bash\nls\n```\nDone.\n~~~")).toBe("Sample:\n```\nout\n```\nThen:\n```bash\nls\n```\nDone.");
    // A tilde block that never closes is not skipped: its lines are counted one by one, as text.
    expect(unwrap("```reply\nUse tildes:\n~~~\nopen\n```")).toBe("Use tildes:\n~~~\nopen");
  });

  it("skips a <tool_response> element that closes: a fenced block in a result is no fence of the reply block", () => {
    const outside = (text: string) => unwrapToolTextBlocks(text, specs, "reply", false);
    const result = "<tool_response>\n# Title\n\n```\nnpm install\n```\n</tool_response>";
    // The block holds a code block, so the rule for a sentence and a call doesn't end it: counted, the two fences
    // of the result move its end past the call.
    const session = "```reply\nI'll read it. Its sections:\n```text\nintro\n```\n```\n\n```bash\ncat README.md\n```\n" + result;
    expect(outside(session)).toBe("\n```bash\ncat README.md\n```\n" + result);
    expect(parseFencedToolCalls(outside(session), specs).calls.map((call) => JSON.parse(call.function.arguments).command)).toEqual(["cat README.md"]);
    // An answer that quotes such a result is one block.
    expect(unwrap("```reply\nA result:\n" + result + "\nDone.\n```")).toBe("A result:\n" + result + "\nDone.");
    // A tag that is named in a sentence opens no element, and one that never closes is not skipped.
    expect(unwrap("```reply\nThe <tool_response> tag holds it:\n```\nout\n</tool_response>\n```\nDone.\n```")).toBe("The <tool_response> tag holds it:\n```\nout\n</tool_response>\n```\nDone.");
    expect(unwrap("```reply\nA result:\n<tool_response>\n```\nout\n```\nDone.\n```")).toBe("A result:\n<tool_response>\n```\nout\n```\nDone.");
    // Nor is one whose closing tag stands after the next ```reply opener: the block's lines end at that opener.
    // Skipped, the element takes the block's own fence and the call with it, and the block ends at the reply's last fence.
    const two = "```reply\nA result starts with this line:\n<tool_response tool=\"bash\">\nI'll show one now.\n```\n\n```bash\ncat a.txt\n```\n\n```reply\nIt ends with </tool_response> on its own line.\n```";
    expect(outside(two)).toBe("\n```bash\ncat a.txt\n```\n");
    expect(unwrap(two)).toBe("A result starts with this line:\n<tool_response tool=\"bash\">\nI'll show one now.\n\n```bash\ncat a.txt\n```\n\nIt ends with </tool_response> on its own line.");
    // A ```reply line that is no opener at the block's level leaves the element whole: a shorter fence, or one of the other character.
    expect(unwrap("````reply\nA result:\n<tool_response>\n```reply\nx\n```\n</tool_response>\nDone.\n````")).toBe("A result:\n<tool_response>\n```reply\nx\n```\n</tool_response>\nDone.");
    expect(unwrap("```reply\nA result:\n<tool_response>\n~~~reply\nx\n~~~\n</tool_response>\nDone.\n```")).toBe("A result:\n<tool_response>\n~~~reply\nx\n~~~\n</tool_response>\nDone.");
  });

  it("doesn't read an opener after prose on a line of the block: models show a fence that way", () => {
    // `claude-opus-4.8`, Dec 2 2026, to E-REPLY's `md-codeblock` request ("How do I write a fenced code block in
    // Markdown…"), shortened.
    const answer = "You'd type this:\n\nLine 1:  ```bash\nLine 2:  echo \"Hello, world!\"\nLine 3:  ```\n\nThree backticks, then `bash`.";
    expect(unwrap("```reply\n" + answer + "\n```")).toBe(answer);
  });
});

describe("withToolTextOpenersAlone (the words on a ```reply opening line, hyp §69 F194)", () => {
  const reply: ToolDef = {
    type: "function",
    function: { name: "reply", parameters: { type: "object", properties: { text: { type: "string" } }, required: ["text"] } },
  };
  const shown = buildSpecMap([reply, bash]);
  const own = buildSpecMap([bash]);
  const commands = (text: string) => parseFencedToolCalls(text, own).calls.map((call) => JSON.parse(call.function.arguments).command);

  it("moves the words to a line of their own, so that the scanner reads the line as an opener", () => {
    const text = "```reply I'll list the files for you.\n```\n```bash\nls\n```";
    // As written, the opening line is prose and the block's closing fence opens a block that holds the call.
    expect(commands(text)).toEqual([]);
    const moved = withToolTextOpenersAlone(text, shown, "reply");
    expect(moved).toBe("```reply\nI'll list the files for you.\n```\n```bash\nls\n```");
    expect(commands(moved)).toEqual(["ls"]);
    expect(withToolTextOpenersAlone("  ```Reply  Two words here\n  ```", shown, "reply")).toBe("  ```Reply\n  Two words here\n  ```");
  });

  it("leaves a text without such a line as it is", () => {
    for (const text of ["```reply\nYes.\n```", "```bash ls -la\n```", "No fence here.", "```python title=x\nprint(1)\n```"]) {
      expect(withToolTextOpenersAlone(text, shown, "reply")).toBe(text);
    }
  });
});

describe("unreadableToolFenceAt: where the block that unreadableToolFence names starts", () => {
  it("gives the start of the block, or -1", () => {
    const at = (text: string) => unreadableToolFenceAt(text, specs);
    const open = "Let me look.\n```bash\nls -la";
    expect(at(open)).toBe(open.indexOf("```bash"));
    const edit = "First.\n\n```edit_file\npath: a.py\njust some text\n```\nThen:\n```bash\nls";
    expect(at(edit)).toBe(edit.indexOf("```edit_file"));
    const inside = "```python\nprint(1)\n```bash\nls";
    expect(unreadableToolFence(inside, specs)?.reason).toBe("it was inside a ```python block that was never closed");
    expect(at(inside)).toBe(inside.indexOf("```bash"));
    expect(at("  ```bash ls -la```")).toBe(2);
    expect(at("```bash\nls\n```")).toBe(-1);
    expect(at("Nothing to run.")).toBe(-1);
  });
});

describe("a tool whose only param is an array or object", () => {
  // OpenWebUI's tool search exposes `call_tool` with one param, the `calls`
  // array. As the body it reached OpenWebUI as a JSON string, which answered
  // "call_tool requires a non-empty calls array" (live, Opus 5.5, 2026-12-21).
  const callTool: ToolDef = {
    type: "function",
    function: {
      name: "call_tool",
      description: "Call tools found by search_tools",
      parameters: {
        type: "object",
        properties: {
          calls: {
            type: "array",
            items: {
              type: "object",
              properties: { tool_name: { type: "string" }, params: { type: "string" } },
              required: ["tool_name", "params"],
            },
          },
        },
        required: ["calls"],
      },
    },
  };
  const setFilter: ToolDef = {
    type: "function",
    function: {
      name: "set_filter",
      parameters: { type: "object", properties: { filter: { type: "object" } }, required: ["filter"] },
    },
  };
  const m = buildSpecMap([callTool, setFilter]);
  const argsOf = (text: string) => {
    const { calls } = parseFencedToolCalls(text, m);
    return calls[0] ? JSON.parse(calls[0].function.arguments) : null;
  };
  const expected = [{ tool_name: "search_code", params: '{"query": "abacus"}' }];

  it("keeps it out of the body, as a header", () => {
    const s = deriveFencedSpec(callTool);
    expect(s.bodyParam).toBeUndefined();
    expect(s.headerParams).toEqual(["calls"]);
  });

  it("still makes a lone text param the body", () => {
    expect(deriveFencedSpec(readFile).bodyParam).toBe("path");
  });

  it("reads `calls: [...]` as an array", () => {
    const args = argsOf('```call_tool\ncalls: [{"tool_name": "search_code", "params": "{\\"query\\": \\"abacus\\"}"}]\n```');
    expect(args).toEqual({ calls: expected });
  });

  it("reads a YAML block list under `calls:` as an array", () => {
    const args = argsOf("```call_tool\ncalls:\n  - tool_name: search_code\n    params: '{\"query\": \"abacus\"}'\n```");
    expect(args).toEqual({ calls: expected });
  });

  it("reads an inline JSON object for a lone object param", () => {
    expect(argsOf('```set_filter\nfilter: {"project": "P29"}\n```')).toEqual({ filter: { project: "P29" } });
  });
});

describe("FENCE_OPEN_MIDLINE backtracking (#199)", () => {
  it("scans a long run of backticks after prose in linear time", () => {
    const line = `a${"`".repeat(80_000)} a`;
    const reply = `Text.\n${line}\nMore text.`;
    const start = performance.now();
    const parsed = parseFencedToolCalls(reply, specs);
    const elapsedMs = performance.now() - start;

    expect(parsed.calls).toEqual([]);
    expect(elapsedMs).toBeLessThan(500);
  });

  it("still matches mid-line openers with 3 or more backticks", () => {
    for (const fence of ["```", "````", "`````"]) {
      const reply = `Running it: ${fence}bash\nls\n${fence}`;
      const parsed = parseFencedToolCalls(reply, specs);
      expect(parsed.calls.map((call) => JSON.parse(call.function.arguments).command)).toEqual(["ls"]);
    }
  });
});
