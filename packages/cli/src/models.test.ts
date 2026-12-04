import { runtimeModelFor } from "@m365-copilot/core";
import { describe, expect, it } from "vitest";
import { pickEffort, pickRuntimeModel, type RuntimeModel } from "./models.js";

const model = (id: string, efforts = ["low", "medium", "high", "xhigh", "max"]): RuntimeModel => ({ id, supported_effort_levels: efforts });
// The runtime's catalog on Dec 3 2026 (GET /v1/models).
const DEC_3 = ["gpt-6.2-sol-substrate", "gpt-6.2-sol-fast", "gpt-6.2-astra", "opus-5.5", "opus-5.5-fast", "sonnet-5.5"].map((id) => model(id));

describe("pickRuntimeModel", () => {
  it("defaults to Opus 5.5 while the catalog lists it, else the strongest model it lists", () => {
    expect(pickRuntimeModel(DEC_3)).toBe("opus-5.5");
    expect(pickRuntimeModel([...DEC_3, model("fable-5.2")])).toBe("opus-5.5");
    expect(pickRuntimeModel([model("fable-5.2"), ...DEC_3.filter((m) => !m.id.startsWith("opus"))])).toBe("fable-5.2");
    expect(pickRuntimeModel(DEC_3.filter((m) => !m.id.startsWith("opus")))).toBe("gpt-6.2-astra");
  });

  it("picks the Fast variant under --fast only when the catalog has one", () => {
    expect(pickRuntimeModel(DEC_3, undefined, true)).toBe("opus-5.5-fast");
    expect(pickRuntimeModel([model("sonnet-5.5")], undefined, true)).toBe("sonnet-5.5");
  });

  it("falls back to Opus 5.5 without a catalog", () => {
    expect(pickRuntimeModel(null)).toBe("opus-5.5");
  });

  it("maps a named model to the runtime's ID, with or without the proxy's backend suffix", () => {
    expect(pickRuntimeModel(DEC_3, "claude-sonnet-5.5", false, runtimeModelFor)).toBe("sonnet-5.5");
    expect(pickRuntimeModel(DEC_3, "claude-opus-5.5(cowork)_640k_credit", false, runtimeModelFor)).toBe("opus-5.5");
    expect(pickRuntimeModel(DEC_3, "gpt-6.2-astra", false, runtimeModelFor)).toBe("gpt-6.2-astra");
  });
});

describe("pickEffort", () => {
  it("keeps an effort the model supports and lowers one it doesn't to the most it takes", () => {
    expect(pickEffort(model("opus-5.5"), "max")).toEqual({ effort: "max", lowered: false });
    expect(pickEffort(model("gpt-6.2-sol-substrate", ["low", "medium", "high", "xhigh"]), "max")).toEqual({ effort: "xhigh", lowered: true });
    expect(pickEffort(undefined)).toEqual({ effort: "xhigh", lowered: false });
  });
});
