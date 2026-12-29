import { firstToolCallSpan } from "@m365-copilot/core";

type Tools = Parameters<typeof firstToolCallSpan>[1];

/** Only the fallback from shell comments is abbreviated. The answer may precede the call. */
const COMMENT_MAX_CHARS = 800;

/** A fence opening a line: three or more backticks or tildes, then its info string. */
const FENCE_OPENER = /^[ \t]*(?:`{3,}|~{3,})[^\n]*\n/m;
/** A shell comment line (not a `#!` shebang). */
const COMMENT_LINE = /^[ \t]*#(?!!)[ \t]?(.*)$/;
/** M365's citation of what it grounded a sentence in: a bare number linking to the
 *  source, such as a file its own search found in the user's OneDrive
 *  (`[1](https://…sharepoint-df.com/personal/…)`, §64 F181). */
const CITATION = /[ \t]*\[\d{1,3}\]\(\s*<?https?:\/\/[^\s)>]*>?\s*\)/g;
/** Text that tells the user to run the block themselves: "paste this into…", "; run
 *  this in your own PowerShell window", "open PowerShell from the Start menu and…".
 *  The harness runs the block, so as its commentary that's wrong. The relays'
 *  "I'll run it" framing invites it after a failed run (§64 F183). First-person
 *  plans ("I'll fix it, then run the tests") don't match. */
const RUN_IT_YOURSELF: readonly RegExp[] = [
  /\bpaste\b/i,
  /\bstart menu\b/i,
  /\bneed you to\b/i,
  /\byou(?:'ll| will| can| could| need to| should| may want to)?\s+(?:run|paste|copy|execute)\b/i,
  /(?:^|[.;:!?]\s+|,\s*so\s+|\bso\s+)(?:please\s+)?(?:run|copy|execute) (?:this|it|that|the (?:block|command|script|check))\b/i,
  /(?:^|[.;:!?]\s+|,\s*so\s+|\bso\s+|\byou(?:'ll| will| can| could| need to| should| may want to)?\s+)(?:please\s+)?open (?:a |an |the |your )?(?:new |own |local )?(?:\*\*)?(?:windows )?(?:powershell|terminal|command prompt)\b/i,
];

function tellsUserToRunIt(text: string): boolean {
  return RUN_IT_YOURSELF.some((re) => re.test(text));
}

/** Strip citations in prose, keeping inline code verbatim and out of the
 *  instruction check. Backtick runs must match even in a multi-line span. */
function cleanParagraph(text: string): { content: string; prose: string } {
  const content: string[] = [];
  const prose: string[] = [];
  let from = 0;
  for (const span of text.matchAll(/(?<!`)(`+)(?!`)[\s\S]*?(?<!`)\1(?!`)/g)) {
    const before = text.slice(from, span.index).replace(CITATION, "");
    content.push(before, span[0]);
    prose.push(before);
    from = span.index + span[0].length;
  }
  const rest = text.slice(from).replace(CITATION, "");
  return { content: content.join("") + rest, prose: [...prose, rest].join(" ").trim() };
}

/** Only the final paragraph outside a fenced example can be an instruction
 *  to run the call. Keep earlier paragraphs and the examples themselves. */
function answerBeforeCall(text: string): string {
  const output: string[] = [];
  const paragraph: string[] = [];
  let fence: string | undefined;
  for (const line of text.trimEnd().split("\n")) {
    if (fence) {
      const close = /^ {0,3}(`{3,}|~{3,})[ \t]*\r?$/.exec(line)?.[1];
      if (close && close[0] === fence[0] && close.length >= fence.length) fence = undefined;
      output.push(line);
      continue;
    }
    const open = /^ {0,3}(`{3,}|~{3,})(.*)\r?$/.exec(line);
    if (open && (open[1][0] === "~" || !open[2].includes("`"))) fence = open[1];
    if (!fence && line.trim()) {
      paragraph.push(line);
      continue;
    }
    if (paragraph.length) {
      output.push(cleanParagraph(paragraph.join("\n")).content);
      paragraph.length = 0;
    }
    output.push(line);
  }
  const { content, prose } = cleanParagraph(paragraph.join("\n"));
  if (!tellsUserToRunIt(prose)) output.push(content);
  return output.join("\n").trim();
}

function cappedComment(text: string): string {
  if (text.length <= COMMENT_MAX_CHARS) return text;
  const cut = text.slice(0, COMMENT_MAX_CHARS);
  const space = cut.lastIndexOf(" ");
  return `${(space > COMMENT_MAX_CHARS / 2 ? cut.slice(0, space) : cut).trimEnd()}…`;
}

/**
 * What the model says it's doing on a tool turn, for the client to show beside
 * the call, as Codex shows its own models' commentary: the answer, including examples, before
 * the first tool block, or else the comment lines that open it (`# Map each form
 * to its pages`). Claude models wrote a sentence before the block on most calls and
 * GPT-6.2 Astra opened its commands with a comment (§60 F165). The text after the
 * block isn't used: it's written before the call has run. M365's citation links
 * are dropped, and so is text that tells the user to run the block themselves
 * (tellsUserToRunIt): the harness runs it. Null when there's none.
 *
 * `tools` finds the block by the parser's rule, so an example block ahead of it
 * (```text, ```python) isn't taken for it. `saidIn` is the reply to read the prose
 * from when the call came from the proxy's re-ask of a damaged or unreadable call:
 * the re-ask's answer talks to the proxy ("Resending with the full .NET type
 * name…"), the first reply to the user (§64 F181).
 *
 * `ahead` is the text of `saidIn` ahead of its own first call, when the caller read
 * that call itself: the prose is then read from it, and no call is looked for in
 * `saidIn`. With the synthetic `reply` tool `saidIn` is the reply with its
 * ```reply blocks replaced by their text, and an example inside a block is a tool
 * block of that text, as the call is (handler.ts parseReply, §69 F193).
 */
export function toolTurnNarration(reply: string, tools?: Tools, saidIn: string = reply, ahead: string | null = null): string | null {
  const block = toolBlock(reply, tools);
  if (!block) return null;
  const lead = (): number => (saidIn === reply ? block.start : ((toolBlock(saidIn, tools) ?? firstFence(saidIn))?.start ?? saidIn.length));
  const said = answerBeforeCall(ahead ?? saidIn.slice(0, lead()));
  if (said) return said;
  const comments = openingComments(reply.slice(block.start, block.end));
  return comments && !tellsUserToRunIt(comments) ? cappedComment(comments) : null;
}

/** The first tool block: by the parser's rule when the tools are known, else the first fence. */
function toolBlock(reply: string, tools?: Tools): { start: number; end: number } | null {
  return tools && tools.length > 0 ? firstToolCallSpan(reply, tools) : firstFence(reply);
}

function firstFence(text: string): { start: number; end: number } | null {
  const opener = FENCE_OPENER.exec(text);
  return opener ? { start: opener.index, end: text.length } : null;
}

/** The comment lines that open a block, whose first line is its fence. */
function openingComments(block: string): string | null {
  const comments: string[] = [];
  for (const line of block.split("\n").slice(1)) {
    const comment = COMMENT_LINE.exec(line.replace(/\r$/, ""));
    if (!comment) break;
    if (comment[1].trim()) comments.push(comment[1].trim());
  }
  return comments.length > 0 ? comments.join(" ") : null;
}
