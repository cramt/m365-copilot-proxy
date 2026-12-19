import { describe, it, expect, afterEach } from "vitest";
import { spawn } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import { envFlag, optionalEnvFlag, parseEnvFlag, setEnvFlagWarningSink, warnOnStderr } from "./env-flags.js";

describe("parseEnvFlag", () => {
  it("reads 1, true, on and yes as on, in any case and with space around it", () => {
    for (const raw of ["1", "true", "TRUE", " on ", "yes", "Yes"]) expect(parseEnvFlag(raw)).toBe(true);
  });

  it("reads 0, false, off and no as off", () => {
    for (const raw of ["0", "false", "False", " off ", "no"]) expect(parseEnvFlag(raw)).toBe(false);
  });

  it("names neither for unset, empty and anything else", () => {
    for (const raw of [undefined, "", "   ", "2", "maybe", "enabled"]) expect(parseEnvFlag(raw)).toBeUndefined();
  });
});

describe("envFlag", () => {
  const env: Record<string, string | undefined> = {};

  it("is off when the variable is unset or empty, or when a default says otherwise", () => {
    expect(envFlag("M365_TEST_FLAG_UNSET", false, env)).toBe(false);
    expect(envFlag("M365_TEST_FLAG_UNSET", true, env)).toBe(true);
    env.M365_TEST_FLAG_EMPTY = "";
    expect(envFlag("M365_TEST_FLAG_EMPTY", true, env)).toBe(true);
  });

  it("is off for the values that say off, not on as a bare truthiness test would read them (#197)", () => {
    for (const raw of ["0", "false", "off", "no"]) {
      env.M365_TEST_FLAG_OFF = raw;
      expect(envFlag("M365_TEST_FLAG_OFF", false, env)).toBe(false);
      expect(envFlag("M365_TEST_FLAG_OFF", true, env)).toBe(false);
    }
  });

  it("is on for the values that say on", () => {
    for (const raw of ["1", "true", "on", "yes"]) {
      env.M365_TEST_FLAG_ON = raw;
      expect(envFlag("M365_TEST_FLAG_ON", false, env)).toBe(true);
    }
  });

  it("falls back to the default for a value that says neither, and says so once", () => {
    const written: string[] = [];
    setEnvFlagWarningSink((message) => written.push(message));
    try {
      env.M365_TEST_FLAG_ODD = "sometimes";
      expect(envFlag("M365_TEST_FLAG_ODD", false, env)).toBe(false);
      expect(envFlag("M365_TEST_FLAG_ODD", false, env)).toBe(false);
      expect(written).toHaveLength(1);
      expect(written[0]).toContain('M365_TEST_FLAG_ODD="sometimes"');
      expect(written[0]).toContain("1/true/on/yes or 0/false/off/no");
    } finally {
      setEnvFlagWarningSink(warnOnStderr);
      delete env.M365_TEST_FLAG_ODD;
    }
  });
});

describe("optionalEnvFlag", () => {
  const env: Record<string, string | undefined> = {};

  it("stays three-way: unset and unreadable are both undefined, so a caller can tell them from off", () => {
    expect(optionalEnvFlag("M365_TEST_OPT_UNSET", env)).toBeUndefined();
    env.M365_TEST_OPT_UNSET = "";
    expect(optionalEnvFlag("M365_TEST_OPT_UNSET", env)).toBeUndefined();
    env.M365_TEST_OPT_UNSET = "0";
    expect(optionalEnvFlag("M365_TEST_OPT_UNSET", env)).toBe(false);
    env.M365_TEST_OPT_UNSET = "true";
    expect(optionalEnvFlag("M365_TEST_OPT_UNSET", env)).toBe(true);
  });
});

describe("the proxy's own variables", () => {
  afterEach(() => {
    delete process.env.M365_TEST_PROXY_FLAG;
  });

  it("reads process.env by default", () => {
    process.env.M365_TEST_PROXY_FLAG = "0";
    expect(envFlag("M365_TEST_PROXY_FLAG")).toBe(false);
    process.env.M365_TEST_PROXY_FLAG = "yes";
    expect(envFlag("M365_TEST_PROXY_FLAG")).toBe(true);
  });
});

describe("the warning, in a process of its own (#203)", () => {
  const fixture = fileURLToPath(new URL("./test-fixtures/unreadable-flag.mjs", import.meta.url));
  const unreadable = (name: string, value: string) =>
    `${name}="${value}" is not an on/off value (use 1/true/on/yes or 0/false/off/no); ignoring it`;
  const warnings = [unreadable("M365_TRACE", "sometimes"), unreadable("M365_FIXTURE_FLAG", "maybe")];
  const dirs: string[] = [];

  afterEach(() => {
    while (dirs.length) rmSync(dirs.pop()!, { recursive: true, force: true });
  });

  /**
   * Runs the fixture with the debug log on and an unreadable M365_TRACE. With
   * `reader` false, this side closes its end of the fixture's stderr before the
   * fixture writes to it, as a launcher does that exits once the proxy has
   * printed its ready line: every later write to that stderr fails with EPIPE.
   */
  function run(reader: boolean): Promise<{ code: number | null; stderr: string; log: string }> {
    const dir = mkdtempSync(join(tmpdir(), "m365-flag-"));
    dirs.push(dir);
    const log = join(dir, "debug.log");
    const env = { ...process.env, M365_DEBUG: "1", M365_TRACE: "sometimes", M365_LOG_STDOUT: "", M365_LOG_FILE: log };
    return new Promise((resolve, reject) => {
      const child = spawn(process.execPath, ["--no-warnings", fixture], { env, stdio: ["ignore", "ignore", "pipe"] });
      let stderr = "";
      if (reader) child.stderr.setEncoding("utf8").on("data", (chunk: string) => { stderr += chunk; });
      else child.stderr.destroy();
      child.on("error", reject);
      child.on("close", (code) => resolve({ code, stderr, log: existsSync(log) ? readFileSync(log, "utf8") : "" }));
    });
  }

  it("is one line on stderr and one in the debug log for each variable", async () => {
    const { code, stderr, log } = await run(true);
    expect(code).toBe(0);
    expect(stderr.split("\n").filter((line) => line.startsWith("[m365-copilot-proxy] ")))
      .toEqual(warnings.map((warning) => `[m365-copilot-proxy] ${warning}`));
    for (const warning of warnings) expect(log).toContain(`[WARN] [config] ${warning}\n`);
    expect(log).toContain("reached the last line");
  }, 30_000);

  // Written through process.stderr, the first warning ended this process with an
  // uncaught EPIPE, and the standalone server stopped answering requests.
  it("leaves the process running when the reader of its stderr has exited", async () => {
    const { code, log } = await run(false);
    expect(code).toBe(0);
    for (const warning of warnings) expect(log).toContain(`[WARN] [config] ${warning}\n`);
    expect(log).toContain("reached the last line");
  }, 30_000);
});

describe("every read of an on/off variable goes through the helper (#197)", () => {
  const packages = fileURLToPath(new URL("../..", import.meta.url));
  /** The sources under `dir`: no tests, declarations, dependencies or build output. */
  const sources = (dir: string): string[] => readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) return entry.name === "node_modules" || entry.name === "dist" || entry.name.startsWith(".") ? [] : sources(path);
    return entry.name.endsWith(".ts") && !entry.name.endsWith(".test.ts") && !entry.name.endsWith(".d.ts") ? [path] : [];
  });

  it("has no direct process.env read of a variable that the helper reads elsewhere", () => {
    const files = sources(packages).map((file) => ({ file: relative(packages, file), text: readFileSync(file, "utf8") }));
    const names = new Set(files.flatMap(({ text }) => [...text.matchAll(/\b(?:envFlag|optionalEnvFlag)\(["'](M365_[A-Z0-9_]+)["']/g)].map((m) => m[1])));
    expect(names.size).toBeGreaterThan(20);
    const direct = files.flatMap(({ file, text }) =>
      [...text.matchAll(/\benv(?:\.|\[["'])(M365_[A-Z0-9_]+)/g)].filter((m) => names.has(m[1])).map((m) => `${file}: ${m[1]}`));
    expect(direct).toEqual([]);
  });
});
