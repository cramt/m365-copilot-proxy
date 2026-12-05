import { readFileSync } from "node:fs";
import { basename, join } from "node:path";
import type { FlagSpec } from "./args.js";
import { usageError } from "./errors.js";
import { readInputs, type InputFile } from "./inputs.js";
import { jsonLine } from "./io.js";
import { EFFORTS, type Effort } from "./models.js";
import type { Command } from "./registry.js";
import {
  LARGE_DIFF_BYTES,
  REVIEW_SKILL_NAME,
  changedFileContents,
  diffStats,
  excludeHint,
  findReviewSkill,
  flatName,
  gitChange,
  reviewPrompt,
  reviewSkillFiles,
  sensitivePaths,
  stdinChange,
  uploadNames,
  type Skipped,
} from "./review.js";
import { dryRunReport, reportRun, runOnRuntime } from "./run-task.js";
import type { RuntimeMode } from "./runtime.js";

const REVIEW_FLAGS: FlagSpec[] = [
  { name: "stdin", type: "boolean", description: "Review the diff piped in (e.g. from `gh pr diff 12`) instead of running git diff" },
  { name: "focus", type: "string", placeholder: "<text>", description: "What the reviewer should look at closely" },
  { name: "skill", type: "string", placeholder: "<dir>", description: `The review skill's directory (default: the ${REVIEW_SKILL_NAME} your coding agents have installed)` },
  { name: "context", type: "boolean", default: true, description: "Send the changed files as they are after the change, to read around each hunk (--no-context: the diff only)" },
  { name: "allow-secrets", type: "boolean", description: "Send a change that touches files that look like secrets (.env, keys, credentials)" },
  { name: "input", short: "i", type: "list", placeholder: "<path>", description: "Send another file the reviewer should read" },
  { name: "backend", short: "b", type: "string", choices: ["code", "cowork"], default: "code", placeholder: "<code|cowork>", description: "Where the review runs" },
  { name: "model", short: "m", type: "string", placeholder: "<id>", description: "The runtime's model (default: the best it lists, Fable when listed, else Opus 5.5)" },
  { name: "effort", type: "string", choices: EFFORTS, placeholder: "<level>", description: "Reasoning effort: low, medium, high, xhigh (default), max" },
  { name: "fast", type: "boolean", description: "The default model's Fast variant: same model, faster, twice the credits" },
  { name: "session", short: "s", type: "string", placeholder: "<id>", description: "Review again in this review's task, after fixes: it says which findings are fixed" },
  { name: "background", type: "boolean", description: "Queue the review and print its ID; read it with `agent status <id> --wait`" },
  { name: "rm", type: "boolean", description: "Delete the task once the review is in (it's kept for follow-ups otherwise)" },
  { name: "timeout", type: "number", default: 30, placeholder: "<minutes>", description: "How long to follow the review before leaving it to the server" },
];

export const reviewCommand: Command = {
  name: "review",
  summary: "Review a code change on Copilot's Code agent, following your code-review skill; prints the review",
  args: "[git diff args]",
  flags: REVIEW_FLAGS,
  examples: [
    "m365-copilot-api review                       # what's uncommitted (git diff HEAD)",
    "m365-copilot-api review main...HEAD           # this branch",
    'm365-copilot-api review HEAD~1 --focus "the lock handling in ledger.py"',
    "gh pr diff 183 | m365-copilot-api review --stdin -o json",
    'm365-copilot-api review --session "$ID"       # after fixing: which findings are fixed',
    "m365-copilot-api review -- --cached           # git's own flags after --",
  ],
  async run(ctx) {
    const { io, args } = ctx;
    const session = (args.flags.session as string | undefined)?.trim();
    let mode = args.flags.backend as RuntimeMode;
    if (session && !args.given.has("backend")) mode = session.split(":").pop()?.startsWith("code-") ? "code" : "cowork";
    const background = args.flags.background === true;
    if (background && args.flags.rm === true) throw usageError("--rm can't be used with --background: the task is still running when this process ends");
    const fromStdin = args.flags.stdin === true;
    if (fromStdin && args.positionals.length) throw usageError("give git diff arguments or --stdin, not both");
    const skillDir = findReviewSkill(io.cwd, io.home, args.flags.skill as string | undefined);

    const change = fromStdin ? stdinChange(await io.readStdin()) : gitChange(io.cwd, args.positionals);
    if (!change.diff.trim()) {
      throw usageError(`nothing to review: ${change.source} is empty`, "Name what to review (`m365-copilot-api review main...HEAD`), or pipe a diff in with --stdin.");
    }
    if (args.flags["allow-secrets"] !== true) {
      if (fromStdin && change.files.length === 0) {
        throw usageError("can't tell which files this diff touches, so it can't be checked for secrets before it goes to Microsoft 365", "Pass --allow-secrets to send it anyway.");
      }
      const secrets = sensitivePaths(change);
      if (secrets.length) {
        throw usageError(
          `the change touches files that look like secrets, which would go to Microsoft 365: ${secrets.join(", ")}`,
          fromStdin ? "Leave them out of the diff you pipe in, or pass --allow-secrets if they hold none." : excludeHint(args.positionals, secrets),
        );
      }
    }
    if (Buffer.byteLength(change.diff, "utf8") > LARGE_DIFF_BYTES) {
      io.stderr(`m365-copilot-api: the diff is ${(Buffer.byteLength(change.diff, "utf8") / 1048576).toFixed(1)} MB; generated or vendored files (lock files, bundles) can be left out with ':(exclude)<path>' pathspecs after --.\n`);
    }
    if (change.untracked.length) {
      io.stderr(`m365-copilot-api: ${change.untracked.length} new file${change.untracked.length === 1 ? " isn't" : "s aren't"} tracked by git, so not in the diff: ${change.untracked.slice(0, 5).join(", ")}${change.untracked.length > 5 ? ", …" : ""} (\`git add -N <path>\` includes one).\n`);
    }

    // A follow-up round's files go up beside the earlier rounds', so they need names of their own.
    const round = session ? `${new Date().toISOString().replace(/[-:T]/g, "").slice(0, 14)}__` : "";
    const { added, removed } = diffStats(change.diff);
    const context = args.flags.context !== false ? changedFileContents(change) : { files: [], skipped: [] as Skipped[] };
    const skillName = skillDir ? basename(skillDir) : null;
    const skillRels = skillDir ? reviewSkillFiles(skillDir, change.files.map((f) => f.path), added + removed) : [];
    const diffFile: InputFile = { path: "change.diff", name: "change.diff", type: "text/plain", bytes: Buffer.from(change.diff, "utf8") };
    const skillFiles: InputFile[] = skillDir
      ? skillRels.map((rel) => ({ path: join(skillDir, ...rel.split("/")), name: `${skillName}__${flatName(rel)}`, type: "text/markdown", bytes: readFileSync(join(skillDir, ...rel.split("/"))) }))
      : [];
    const extra = readInputs(args.flags.input as string[], io.cwd);
    const all: InputFile[] = [diffFile, ...context.files, ...skillFiles, ...extra];
    const uploads = uploadNames(all, round);
    const names = new Map(all.map((f, i) => [f, uploads[i].name]));
    const nameOf = (f: InputFile) => names.get(f) ?? f.name;
    const notSent: Skipped[] = [...context.skipped, ...change.untracked.map((path) => ({ path, why: "new, and not tracked by git yet" }))];
    const prompt = reviewPrompt({
      change,
      diffName: nameOf(diffFile),
      context: context.files.map((f) => ({ name: nameOf(f), path: f.repoPath })),
      skipped: notSent,
      skill: skillDir && skillName ? { name: skillName, files: skillFiles.map((f, i) => ({ name: nameOf(f), rel: skillRels[i] })) } : null,
      extra: extra.map(nameOf),
      focus: args.flags.focus as string | undefined,
      round: round || undefined,
    });

    if (!ctx.dryRun && ctx.format === "text") {
      const bytes = uploads.reduce((n, f) => n + f.bytes.length, 0);
      io.stderr(`m365-copilot-api: reviewing ${change.files.length} file${change.files.length === 1 ? "" : "s"} (+${added} −${removed}) on ${mode}${skillName ? ` with ${skillName}` : ""}: sending the diff, ${context.files.length} changed file${context.files.length === 1 ? "" : "s"} and ${skillFiles.length} guide${skillFiles.length === 1 ? "" : "s"} (${Math.ceil(bytes / 1024).toLocaleString("en-US")} KB)\n`);
    }
    if (!skillDir) io.stderr(`m365-copilot-api: no ${REVIEW_SKILL_NAME} found in your agents' skills directories; the reviewer gets a short built-in checklist instead (--skill <dir> names one).\n`);

    const report = await runOnRuntime(ctx, {
      mode,
      prompt,
      files: uploads,
      model: args.flags.model as string | undefined,
      effort: args.flags.effort as Effort | undefined,
      fast: args.flags.fast === true,
      session,
      background,
      deleteAfter: args.flags.rm === true,
      timeoutMinutes: args.flags.timeout as number,
      stream: ctx.format === "text" && !background,
      quietUploads: true,
    });
    if (ctx.dryRun) {
      dryRunReport(ctx);
      return 0;
    }
    const review = {
      source: change.source,
      files_changed: change.files.length,
      lines_added: added,
      lines_removed: removed,
      sent: uploads.map((f) => f.name),
      not_sent: notSent,
      skill: skillDir,
    };
    if (ctx.format === "json") io.stdout(jsonLine({ ...report, review }));
    else reportRun(ctx, report, { background });
    return background || report.status === "completed" ? 0 : 1;
  },
};
