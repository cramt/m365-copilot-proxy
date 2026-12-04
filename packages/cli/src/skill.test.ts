import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { COMMANDS } from "./main.js";
import { SKILL_MD, installSkill, selectHarnesses } from "./skill.js";

const dirs: string[] = [];
const tempDir = () => {
  const d = mkdtempSync(join(tmpdir(), "m365-copilot-api-skill-"));
  dirs.push(d);
  return d;
};
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

describe("install-skill", () => {
  it("writes one SKILL.md per directory, shared by the agents that read it, then reports unchanged and updated", () => {
    const base = tempDir();
    const first = installSkill(base, false, selectHarnesses([]), false);
    expect(first.map((t) => [t.path.slice(base.length + 1).replace(/\\/g, "/"), t.agents, t.status])).toEqual([
      [".claude/skills/m365-copilot-api/SKILL.md", ["claude-code"], "installed"],
      [".agents/skills/m365-copilot-api/SKILL.md", ["codex", "github-copilot", "pi"], "installed"],
    ]);
    expect(readFileSync(first[0].path, "utf8")).toBe(SKILL_MD);
    expect(installSkill(base, false, selectHarnesses(["claude-code"]), false)[0].status).toBe("unchanged");
    writeFileSync(first[0].path, "old");
    expect(installSkill(base, false, selectHarnesses(["claude-code"]), false)[0].status).toBe("updated");
  });

  it("uses each agent's home directory under --global, and writes nothing on a dry run", () => {
    const home = tempDir();
    const [target] = installSkill(home, true, selectHarnesses(["github-copilot"]), true);
    expect(target.path.slice(home.length + 1).replace(/\\/g, "/")).toBe(".copilot/skills/m365-copilot-api/SKILL.md");
    expect(target.status).toBe("would install");
    expect(() => readFileSync(target.path)).toThrow();
  });

  it("refuses an agent it doesn't know", () => {
    expect(() => selectHarnesses(["claude-code,vim"])).toThrow(/unknown agent "vim"/);
    expect(selectHarnesses(["all"]).length).toBeGreaterThan(4);
  });

  it("documents every command the CLI has", () => {
    for (const c of COMMANDS.filter((c) => c.name !== "version" && c.name !== "install-skill")) {
      expect(SKILL_MD, c.name).toContain(`m365-copilot-api ${c.name}`);
    }
  });
});
