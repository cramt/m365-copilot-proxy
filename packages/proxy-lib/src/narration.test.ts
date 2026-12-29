import { describe, expect, it } from "vitest";
import { toolTurnNarration } from "./narration.js";

describe("toolTurnNarration", () => {
  it("takes the text before the first tool block", () => {
    expect(toolTurnNarration("I'll list the files first.\n\n```bash\nls\n```")).toBe("I'll list the files first.");
  });

  it("else takes the comment lines that open the block, not a shebang or later comments", () => {
    expect(toolTurnNarration("```powershell\n# Read-only first pass: map each form\n# to its pages.\nGet-ChildItem\n# later\n```"))
      .toBe("Read-only first pass: map each form to its pages.");
    expect(toolTurnNarration("```bash\n#!/bin/sh\nls\n```")).toBeNull();
  });

  it("has none for a bare command, or text only after the block, which was written before the call ran", () => {
    expect(toolTurnNarration("```bash\nls\n```\n\nThe files are a.txt and b.txt.")).toBeNull();
    expect(toolTurnNarration("No tool call here.")).toBeNull();
  });

  it("keeps the whole answer but still caps a long shell comment", () => {
    const answer = "word ".repeat(400).trim();
    expect(toolTurnNarration(answer + "\n```bash\nls\n```")).toBe(answer);
    const narration = toolTurnNarration("```bash\n# " + answer + "\nls\n```")!;
    expect(narration.length).toBeLessThanOrEqual(801);
    expect(narration.endsWith("word…")).toBe(true);
  });

  const tools = [{ type: "function" as const, function: { name: "bash", description: "run", parameters: { type: "object", properties: { command: { type: "string" } }, required: ["command"] } } }];

  const listing = "\n```bash\nls\n```";

  it("keeps explanations and examples that mention running a command (#201)", () => {
    for (const answer of [
      "Here is how to join two columns:\n```text\npaste -d, a.txt b.txt\n```\nChecking your data files now.",
      "~~~markdown\nQuick start.\nOpen a terminal. You can copy this.\n~~~\nChecking package.json now:",
      "When you run `git log`, Git prints the commits.\n\nHere's a sample:\n```\na3f9c12 Fix typo\n```\nNow let's run it:",
      "You can copy the output.\n\nI'll check the files.",
      "The `paste` command joins columns.",
    ]) expect(toolTurnNarration(answer + listing, tools)).toBe(answer);
  });

  const nested = "A fenced example:\n```markdown\n```sh\necho example\n```\n```";

  it("removes a prose citation after a nested example (#201)", () => {
    const answer = nested + "\n\nChecking the folder.";
    expect(toolTurnNarration(answer + " [1](https://contoso-my.sharepoint.com/a.pdf)" + listing, tools)).toBe(answer);
  });

  it("keeps links in a bare block following a nested example (#201)", () => {
    const answer = nested + "\nOutput:\n```\nSee [1](https://example.com) for details.\n```\nChecking now:";
    expect(toolTurnNarration(answer + listing, tools)).toBe(answer);
  });

  it("drops instructions after nested examples in the caller's prefix (#201)", () => {
    for (const example of [nested, "~~~md\n~~~~sh\necho example\n~~~~\n~~~"]) {
      const ahead = example + "\nOpen PowerShell in the project folder first.\n";
      expect(toolTurnNarration(listing, tools, ahead + listing, ahead)).toBe(example);
    }
  });

  it("does not join words across inline code into an instruction (#201)", () => {
    const answer = "You `don't` run it directly — I will check the script first.";
    expect(toolTurnNarration(answer + listing, tools)).toBe(answer);
  });

  it("drops only the instruction after an answer or a closing fence (#201)", () => {
    const example = "Here is the output:\n```text\nName Size\n```";
    for (const advice of ["Run this to list the files.", "Open PowerShell in the project folder first."]) {
      expect(toolTurnNarration(example + "\n" + advice + listing, tools)).toBe(example);
      expect(toolTurnNarration("The folder is empty.\n\n" + advice + listing, tools)).toBe("The folder is empty.");
      expect(toolTurnNarration(advice + listing, tools)).toBeNull();
    }
  });

  it("removes citations only from prose, preserving Markdown links in code (#201)", () => {
    const link = "[1](https://example.com)";
    const example = ["````markdown", "```", "See " + link + " for details.", "```", "````"].join("\r\n");
    const inline = "Try `" + link + "` or ``a ` " + link + "``.";
    const answer = "Links: " + link + "\r\n" + example + "\r\n" + inline + " " + link;
    expect(toolTurnNarration(answer + listing, tools)).toBe("Links:\r\n" + example + "\r\n" + inline);
    const tilde = "~~~md\n" + link + "\n~~~";
    expect(toolTurnNarration(tilde + listing, tools)).toBe(tilde);
  });

  it("drops M365's citation links, and falls back to the comments when that was all", () => {
    expect(toolTurnNarration("Your forms differ, so let's find the records. [1](https://contoso-my.sharepoint.com/personal/u/Documents/a.pdf)\n\n```bash\nls\n```", tools))
      .toBe("Your forms differ, so let's find the records.");
    expect(toolTurnNarration("[1](https://contoso-my.sharepoint.com/a.pdf)\n```bash\n# List the records\nls\n```", tools)).toBe("List the records");
  });

  it("keeps examples before the tool block, including an example with no trailing prose", () => {
    expect(toolTurnNarration("It prints a table like this:\n```text\nName Size\n```\nChecking the folder now.\n```bash\nls\n```", tools))
      .toBe("It prints a table like this:\n```text\nName Size\n```\nChecking the folder now.");
    expect(toolTurnNarration("```python\n# an example only\nprint(1)\n```\n```bash\n# List the files\nls\n```", tools)).toBe("```python\n# an example only\nprint(1)\n```");
  });

  it("reads the prose from the reply that answered the user when a re-ask produced the call", () => {
    const again = "Resending it as asked.\n\n```bash\n# List everything\nls -la\n```";
    expect(toolTurnNarration(again, tools, "I'll list the files first.\n\n```bash\nls -la\n```")).toBe("I'll list the files first.");
    expect(toolTurnNarration(again, tools, "```bash\nls -la\n```")).toBe("List everything");
  });

  it("reads the prose from the text ahead of the call when the caller has it, and looks for no call in the reply (§69 F193)", () => {
    const call = "```bash\n# List the files\nls\n```";
    // The reply with its ```reply blocks replaced by their text: its first tool block is an example from a block.
    const said = "An example:\n```bash\nnpm test\n```\n\nNow the listing.\n" + call;
    expect(toolTurnNarration(call, tools, said)).toBe("An example:");
    expect(toolTurnNarration(call, tools, said, "An example:\n```bash\nnpm test\n```\n\nNow the listing.\n")).toBe("An example:\n```bash\nnpm test\n```\n\nNow the listing.");
    // The usual rules read that text: a citation is dropped, and text that tells the user to run the block.
    expect(toolTurnNarration(call, tools, said, "Checking the folder. [1](https://contoso-my.sharepoint.com/a.pdf)\n")).toBe("Checking the folder.");
    expect(toolTurnNarration(call, tools, said, "Run this to list the files.\n")).toBe("List the files");
    expect(toolTurnNarration(call, tools, said, "")).toBe("List the files");
    expect(toolTurnNarration("No call here.", tools, said, "Now the listing.\n")).toBeNull();
  });

  it("drops text that tells the user to run the block themselves — the harness runs it (§64 F183)", () => {
    const block = "\n\n```bash\nls\n```";
    for (const said of [
      "`npm test` never started because the runner couldn't open the project folder; run this in your own PowerShell window to check access.",
      "The runner couldn't open its starting folder, so nothing ran; open **Windows PowerShell** from the Start menu and paste this read-only check there.",
      "You should open a terminal and check access.",
      "You open **Windows PowerShell** first.",
      "Run this to list the files in the current directory and show which is largest.",
      "The runner couldn't open the project folder, so open PowerShell in a project checkout you can access.",
      "I'll need you to open PowerShell in an accessible copy of the project and run this block.",
    ]) expect(toolTurnNarration(said + block, tools)).toBeNull();
    expect(toolTurnNarration("Open PowerShell in the project folder first.\n```bash\n# Check access to the project\nls\n```", tools)).toBe("Check access to the project");
    for (const said of [
      "You open with three backticks and an optional language tag.",
      "I'll fix the parser, then run the tests.",
      "I'll check whether your own PowerShell session can open the project before diagnosing `npm test`.",
      "Your two configs differ; this opens the local record so you can check whose entry it is.",
    ]) expect(toolTurnNarration(said + block, tools)).toBe(said);
  });
});
