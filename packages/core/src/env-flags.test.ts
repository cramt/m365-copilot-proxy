import { describe, it, expect, afterEach, vi } from "vitest";
import { envFlag, optionalEnvFlag, parseEnvFlag } from "./env-flags.js";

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
    const stderr = vi.spyOn(process.stderr, "write").mockImplementation((chunk: unknown) => {
      written.push(String(chunk));
      return true;
    });
    try {
      env.M365_TEST_FLAG_ODD = "sometimes";
      expect(envFlag("M365_TEST_FLAG_ODD", false, env)).toBe(false);
      expect(envFlag("M365_TEST_FLAG_ODD", false, env)).toBe(false);
      expect(written).toHaveLength(1);
      expect(written[0]).toContain('M365_TEST_FLAG_ODD="sometimes"');
      expect(written[0]).toContain("1/true/on/yes or 0/false/off/no");
    } finally {
      stderr.mockRestore();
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
