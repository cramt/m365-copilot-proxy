import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import type { InputFile } from "./inputs.js";
import {
  binaryPaths,
  changedFileContents,
  excludeArgs,
  findReviewSkill,
  flatName,
  gitChange,
  parseRawDiff,
  reviewSkillFiles,
  scanDiff,
  secretPaths,
  sensitivePaths,
  stdinChange,
  uniqueNames,
  uploadNames,
} from "./review.js";

const dirs: string[] = [];
afterAll(() => { for (const d of dirs) rmSync(d, { recursive: true, force: true }); });

function tempDir(prefix: string): string {
  const d = mkdtempSync(join(tmpdir(), `m365-copilot-api-${prefix}-`));
  dirs.push(d);
  return d;
}

function write(root: string, files: Record<string, string>): void {
  for (const [rel, text] of Object.entries(files)) {
    mkdirSync(dirname(join(root, rel)), { recursive: true });
    writeFileSync(join(root, rel), text);
  }
}

/** A scratch repository, with git's defaults rather than the developer's (signing, line endings). */
function repo(): { dir: string; g: (...args: string[]) => void } {
  const dir = tempDir("repo");
  const g = (...args: string[]) => void execFileSync("git", ["-c", "user.name=t", "-c", "user.email=t@example.com", "-c", "core.autocrlf=false", "-c", "commit.gpgsign=false", ...args], { cwd: dir, stdio: "pipe" });
  g("init", "-q");
  return { dir, g };
}

const ZERO = "0".repeat(40);
const SHA_A = "a".repeat(40);
const SHA_B = "b".repeat(40);
const text = (f: InputFile) => Buffer.from(f.bytes).toString("utf8");

describe("review", () => {
  it("reads git's raw listing: each path after the change, its old name, and the blob it has then (none for the working tree)", () => {
    const raw = [
      `:100644 100644 ${SHA_A} ${SHA_B} M`, "src/app.ts",
      `:000000 100644 ${ZERO} ${ZERO} A`, "src/new.py",
      `:100644 100644 ${SHA_A} ${SHA_B} R087`, ".env", "notes.txt",
      `:100644 000000 ${SHA_A} ${ZERO} D`, "gone.md",
      "",
    ].join("\0");
    expect(parseRawDiff(raw)).toEqual([
      { path: "src/app.ts", status: "M", sha: SHA_B, mode: "100644" },
      { path: "src/new.py", status: "A", sha: null, mode: "100644" },
      { path: "notes.txt", oldPath: ".env", status: "R", sha: SHA_B, mode: "100644" },
      { path: "gone.md", status: "D", sha: null, mode: "000000" },
    ]);
  });

  it("reads a piped diff's paths whatever its prefixes, quoting or origin, and counts the lines inside its hunks", () => {
    const paths = (diff: string) => scanDiff(diff).files.map((f) => [f.path, f.oldPath ?? null, f.status]);
    const git = [
      "diff --git a/src/app.ts b/src/app.ts", "index 1..2 100644", "--- a/src/app.ts", "+++ b/src/app.ts", "@@ -1,2 +1,2 @@", " keep", "-old", "+new",
      "diff --git a/gone.md b/gone.md", "deleted file mode 100644", "--- a/gone.md", "+++ /dev/null", "@@ -1 +0,0 @@", "-bye",
      "diff --git a/.env b/notes.txt", "similarity index 100%", "rename from .env", "rename to notes.txt",
      "",
    ].join("\n");
    expect(paths(git)).toEqual([["src/app.ts", null, "M"], ["gone.md", null, "D"], ["notes.txt", ".env", "M"]]);
    expect(scanDiff(git)).toMatchObject({ added: 1, removed: 2 });
    expect(paths("diff --git c/.env w/.env\n--- c/.env\n+++ w/.env\n@@ -1 +1 @@\n-A=1\n+A=2\n")).toEqual([[".env", null, "M"]]); // diff.mnemonicPrefix
    expect(paths("diff --git .env .env\n--- .env\n+++ .env\n@@ -1 +1 @@\n-A=1\n+A=2\n")).toEqual([[".env", null, "M"]]); // --no-prefix
    expect(paths('diff --git "a/\\351\\205\\215\\347\\275\\256/.env" "b/\\351\\205\\215\\347\\275\\256/.env"\n')).toEqual([["配置/.env", null, "M"]]);
    // `diff -u` output: a removed `-- comment` line is a hunk line, not a header.
    const plain = ["--- old/schema.sql\t2026-12-04 10:00:00", "+++ new/schema.sql\t2026-12-04 10:01:00", "@@ -1,2 +1,2 @@", "--- drop this", "+-- keep this", " select 1;", ""].join("\n");
    expect(paths(plain)).toEqual([["new/schema.sql", "old/schema.sql", "M"]]);
    expect(scanDiff(plain)).toMatchObject({ added: 1, removed: 1 });
    // A hunk that promises more lines than it has doesn't hide the next file's headers.
    const joined = ["diff --git a/a.ts b/a.ts", "--- a/a.ts", "+++ b/a.ts", "@@ -1,3 +1,3 @@", "-x", "+y", "--- a/.env", "+++ b/.env", "@@ -1 +1 @@", "-A=1", "+A=2", ""].join("\n");
    expect(paths(joined)).toEqual([["a.ts", null, "M"], [".env", null, "M"]]);
  });

  it("reads which files git counts as binary from --numstat -z, renames included", () => {
    expect(binaryPaths(["3\t1\tsrc/a.ts", "-\t-\tassets/logo.png", "-\t-\t", "old.bin", "new.bin", "2\t0\t", "x.ts", "y.ts", ""].join("\0"))).toEqual(["assets/logo.png", "new.bin"]);
  });

  it("flags paths that look like secrets, and not code named after them", () => {
    const flagged = [".env", "config/.env.production", ".envrc", "deploy/prod.env", "certs/server.key", "deploy/prod.pem", "AuthKey.p8", "infra/main.tfvars", "terraform.tfstate", "home/id_ed25519_sk", ".npmrc", ".pgpass", "local.settings.json", "kubeconfig", "msal-cache.json"];
    const fine = [".env.example", "src/env.ts", "keys/id_rsa.pub", "src/credentials.ts", "docs/secrets.md"];
    expect(secretPaths([...flagged, ...fine])).toEqual(flagged);
  });

  it("counts both names of a rename when either looks like a secret, and leaves filtered files to the file reader", () => {
    const change = stdinChange("diff --git a/.env b/notes.txt\nrename from .env\nrename to notes.txt\n");
    expect(sensitivePaths(change)).toEqual([".env", "notes.txt"]);
    expect(sensitivePaths({ ...change, files: [{ path: "nb.ipynb", status: "M", sha: null, mode: null }], filtered: { "nb.ipynb": "nbstripout" } })).toEqual([]);
  });

  it("builds the exclude pathspecs that leave flagged files out of the same change", () => {
    expect(excludeArgs([], [".env"])).toEqual(["HEAD", "--", ":/", ":(top,exclude).env"]);
    expect(excludeArgs(["main...HEAD"], ["a.pem"])).toEqual(["main...HEAD", "--", ":/", ":(top,exclude)a.pem"]);
    expect(excludeArgs(["--", "src/"], ["src/.env"])).toEqual(["HEAD", "--", "src/", ":(top,exclude)src/.env"]);
  });

  it("makes upload names OneDrive takes, unique even ignoring case", () => {
    expect(flatName("docs/what?.md")).toBe("docs__what_.md");
    const long = flatName(`${"deep/".repeat(60)}file.ts`);
    expect(long.length).toBeLessThanOrEqual(180);
    expect(long).toMatch(/^[0-9a-f]{8}__.*__file\.ts$/);
    const f = (name: string): InputFile => ({ path: name, name, type: "text/plain", bytes: Buffer.from("") });
    expect(uniqueNames([f("README.md"), f("readme.md"), f("README.md")]).map((u) => u.name)).toEqual(["README.md", "2-readme.md", "3-README.md"]);
    // A follow-up round's prefix stays in front, repeats too.
    expect(uploadNames([f("change.diff"), f("change.diff")], "20261205000809__").map((u) => u.name)).toEqual(["20261205000809__change.diff", "20261205000809__2-change.diff"]);
  });

  it("sends the skill's SKILL.md, its assets, and the guides for the change's languages, plus the big-change guides past 400 lines", () => {
    const skill = tempDir("skill");
    write(skill, Object.fromEntries(["SKILL.md", "assets/pr-review-template.md", "reference/typescript.md", "reference/react.md", "reference/python.md", "reference/security-review-guide.md", "reference/architecture-review-guide.md"].map((p) => [p, p])));
    expect(reviewSkillFiles(skill, ["src/a.ts", "ui/b.tsx"], 10)).toEqual(["SKILL.md", "assets/pr-review-template.md", "reference/typescript.md", "reference/react.md", "reference/security-review-guide.md"]);
    expect(reviewSkillFiles(skill, ["tool.py"], 401)).toEqual(["SKILL.md", "assets/pr-review-template.md", "reference/python.md", "reference/security-review-guide.md", "reference/architecture-review-guide.md"]);
  });

  it("finds the review skill an agent has installed, or the one --skill names", () => {
    const home = tempDir("home");
    write(home, { ".codex/skills/code-review-skill/SKILL.md": "codex's", ".claude/skills/code-review-skill/SKILL.md": "claude's" });
    const project = tempDir("project");
    expect(findReviewSkill(project, home)).toBe(join(home, ".claude", "skills", "code-review-skill"));
    expect(findReviewSkill(project, home, join(home, ".codex/skills/code-review-skill/SKILL.md"))).toBe(join(home, ".codex", "skills", "code-review-skill"));
    expect(() => findReviewSkill(project, home, "nowhere")).toThrow(/no SKILL\.md/);
    expect(findReviewSkill(project, tempDir("empty-home"))).toBeNull();
  });

  // About twenty git processes each, slow to start on Windows.
  it("sends a committed range's files as committed, the working tree's when the diff ends there, and reads pathspecs from the folder it runs in", () => {
    const { dir, g } = repo();
    write(dir, { "src/a.ts": "one\n", "docs/readme.md": "doc\n" });
    g("add", ".");
    g("commit", "-q", "-m", "first");
    write(dir, { "src/a.ts": "two\n", "src/b.py": "print(1)\n", "docs/readme.md": "doc 2\n" });
    g("add", ".");
    g("commit", "-q", "-m", "second: two, and b");
    write(dir, { "src/a.ts": "three\n" });

    const committed = gitChange(dir, ["HEAD~1..HEAD"]);
    expect(committed.files.map((f) => [f.path, f.status, f.sha?.length])).toEqual([["docs/readme.md", "M", 40], ["src/a.ts", "M", 40], ["src/b.py", "A", 40]]);
    expect(committed.commits).toContain("second: two, and b");
    expect(committed.source).toContain("`git diff HEAD~1..HEAD`");
    expect(changedFileContents(committed).files.map((f) => [f.name, f.repoPath, text(f)])).toEqual([["docs__readme.md", "docs/readme.md", "doc 2\n"], ["src__a.ts", "src/a.ts", "two\n"], ["src__b.py", "src/b.py", "print(1)\n"]]);

    // From src/, `-- .` means src/; the paths stay relative to the top.
    expect(gitChange(join(dir, "src"), ["HEAD~1", "HEAD", "--", "."]).files.map((f) => f.path)).toEqual(["src/a.ts", "src/b.py"]);

    const uncommitted = gitChange(dir, []);
    expect(uncommitted.diff).toContain("+three");
    expect(uncommitted.commits).toBe("");
    expect(changedFileContents(uncommitted).files.map(text)).toEqual(["three\n"]);
  }, 60_000);

  it("finds what shouldn't go up unasked: new untracked files, a renamed secret under both its names, and git-crypt checkouts", () => {
    const { dir, g } = repo();
    write(dir, { ".env": "TOKEN=1\n", ".gitattributes": "config/*.json filter=git-crypt\n", "config/prod.json": "{}\n", "src/a.ts": "one\n" });
    g("add", ".");
    g("commit", "-q", "-m", "first");
    g("mv", ".env", "notes.txt");
    write(dir, { "config/prod.json": "{\"key\": 1}\n", "src/new.ts": "new\n" });

    const change = gitChange(dir, []);
    expect(change.untracked).toEqual(["src/new.ts"]);
    expect(change.files.find((f) => f.path === "notes.txt")).toMatchObject({ oldPath: ".env", status: "R" });
    const flagged = sensitivePaths(change);
    expect(flagged).toEqual([".env", "notes.txt"]);
    // The refusal's own hint leaves the secret out under both names.
    const without = gitChange(dir, excludeArgs([], flagged));
    expect(sensitivePaths(without)).toEqual([]);
    expect(without.diff).not.toContain("TOKEN");
    // A git-crypt file's checkout is decrypted: only what git stores may go up.
    expect(change.filtered).toEqual({ "config/prod.json": "git-crypt" });
    expect(changedFileContents(change).skipped).toContainEqual({ path: "config/prod.json", why: "git filters it (git-crypt), and only its checkout is at hand" });
  }, 60_000);

  it("sets binary files aside before choosing, so they don't use up the file limit", () => {
    const { dir, g } = repo();
    write(dir, { "src/app.ts": "one\n" });
    g("add", ".");
    g("commit", "-q", "-m", "first");
    for (let i = 0; i < 101; i++) writeFileSync(join(dir, `icon-${String(i).padStart(3, "0")}.png`), Buffer.from([0x89, 0x50, 0x4e, 0x47, 0, 0, i]));
    write(dir, { "src/app.ts": "two\n" });
    g("add", ".");
    g("commit", "-q", "-m", "icons");
    const { files, skipped } = changedFileContents(gitChange(dir, ["HEAD~1..HEAD"]));
    expect(files.map((f) => f.repoPath)).toEqual(["src/app.ts"]);
    expect(skipped.filter((s) => s.why === "binary")).toHaveLength(101);
  }, 60_000);
});
