import { afterEach, describe, expect, it } from "vitest";
import {
  enabledBackends,
  formatModelId,
  formatWindow,
  isRuntimeBackend,
  listModelEntries,
  officeAgentFor,
  enabledOfficeAgents,
  resolveModelRoute,
} from "./backends.js";
import { getAvailableModels } from "./copilot.js";
import { EXCEL_AGENT, EXCEL_MODELS } from "./excel-agent.js";
import { POWERPOINT_AGENT, POWERPOINT_MODELS } from "./powerpoint-agent.js";
import { WORD_AGENT, WORD_MODELS } from "./word-agent.js";

afterEach(() => {
  delete process.env.M365_BACKENDS;
  delete process.env.M365_DEFAULT_BACKEND;
});

describe("model IDs with a backend", () => {
  it("names the backend, the measured window and credits", () => {
    expect(formatModelId({ base: "gpt-6.2-sol", backend: "chat", window: 272_000, credits: false })).toBe("gpt-6.2-sol(chat)_272k");
    expect(formatModelId({ base: "gpt-6.2-sol", backend: "cowork", window: 800_000, credits: true })).toBe("gpt-6.2-sol(cowork)_800k_credit");
    expect(formatModelId({ base: "gpt-5.5", backend: "chat", credits: false })).toBe("gpt-5.5(chat)");
    expect(formatWindow(1_000_000)).toBe("1m");
  });

  it("keeps an ID without a backend on Chat, unchanged", () => {
    expect(resolveModelRoute("gpt-6.2-sol")).toEqual({ requested: "gpt-6.2-sol", backend: "chat", model: "gpt-6.2-sol" });
    expect(resolveModelRoute("claude-opus-5[1m]").model).toBe("claude-opus-5[1m]");
  });

  it("routes on the parentheses and ignores the suffixes after them", () => {
    process.env.M365_BACKENDS = "chat,cowork,code";
    expect(resolveModelRoute("gpt-6.2-sol(chat)_272k")).toMatchObject({ backend: "chat", model: "gpt-6.2-sol" });
    expect(resolveModelRoute("gpt-6.1-sol(cowork)_1m_credit")).toMatchObject({ backend: "cowork", model: "gpt-6.1-sol", runtimeModel: "gpt-6.1-sol-substrate" });
    // The runtime's own ID works too, and an ID the table doesn't know goes through as sent.
    expect(resolveModelRoute("opus-5.5(code)")).toMatchObject({ backend: "code", model: "claude-opus-5.5", runtimeModel: "opus-5.5" });
    expect(resolveModelRoute("gpt-7(cowork)")).toMatchObject({ backend: "cowork", model: "gpt-7", runtimeModel: "gpt-7" });
  });

  it("refuses a credit-spending backend that M365_BACKENDS doesn't enable, but always serves Chat", () => {
    process.env.M365_BACKENDS = "chat";
    expect(resolveModelRoute("gpt-6.2-sol(cowork)").error).toMatch(/M365_BACKENDS/);
    process.env.M365_BACKENDS = "cowork";
    expect(resolveModelRoute("gpt-6.2-sol(chat)").error).toBeUndefined();
    expect(resolveModelRoute("gpt-6.2-sol(code)").error).toMatch(/code backend isn't enabled/);
  });

  it("sends an ID without a backend to M365_DEFAULT_BACKEND when that backend serves the model", () => {
    process.env.M365_BACKENDS = "chat,cowork";
    process.env.M365_DEFAULT_BACKEND = "cowork";
    expect(resolveModelRoute("claude-sonnet-5.5")).toMatchObject({ backend: "cowork", runtimeModel: "sonnet-5.5" });
    expect(resolveModelRoute("claude-sonnet-5")).toMatchObject({ backend: "chat", model: "claude-sonnet-5" });
    // A default backend that isn't enabled changes nothing.
    process.env.M365_DEFAULT_BACKEND = "code";
    expect(resolveModelRoute("claude-sonnet-5.5").backend).toBe("chat");
  });

  it("takes the default backend from its caller instead, read once for a whole list", () => {
    process.env.M365_DEFAULT_BACKEND = "cowork";
    expect(resolveModelRoute("claude-sonnet-5.5", "chat").backend).toBe("chat");
    delete process.env.M365_DEFAULT_BACKEND;
    expect(resolveModelRoute("claude-sonnet-5.5", "cowork")).toMatchObject({ backend: "cowork", runtimeModel: "sonnet-5.5" });
    expect(resolveModelRoute("claude-sonnet-5", "cowork").backend).toBe("chat");
    expect(resolveModelRoute("claude-sonnet-5.5(code)", "cowork").backend).toBe("code"); // a named backend wins
  });

  it("reads M365_BACKENDS leniently, and lists all six backends by default", () => {
    expect(enabledBackends()).toEqual(["chat", "cowork", "code", "word", "excel", "ppt"]);
    process.env.M365_BACKENDS = " Cowork, chat,cowork,bogus ";
    expect(enabledBackends()).toEqual(["cowork", "chat"]);
    process.env.M365_BACKENDS = "bogus";
    expect(enabledBackends()).toEqual(["chat"]);
  });

  it("lists only what the runtime's catalog has, when it's given", () => {
    const ids = listModelEntries(["cowork"], ["opus-5.5", "sonnet-5.5", "gpt-7"]).map(formatModelId);
    expect(ids).toEqual(["claude-opus-5.5(cowork)_640k_credit", "claude-sonnet-5.5(cowork)_640k_credit", "gpt-7(cowork)_credit"]);
    expect(listModelEntries(["cowork"], null).length).toBeGreaterThan(3); // no catalog: the whole table
  });

  it("names the runtime's Opus 5.6 and Sonnet 5.6 by their Chat names, with the 5.5 models' window until theirs is measured (§80)", () => {
    process.env.M365_BACKENDS = "chat,cowork,code";
    const ids = listModelEntries(["cowork"], ["opus-5.5", "opus-5.6", "sonnet-5.6"]).map(formatModelId);
    expect(ids).toEqual(["claude-opus-5.6(cowork)_640k_credit", "claude-opus-5.5(cowork)_640k_credit", "claude-sonnet-5.6(cowork)_640k_credit"]);
    expect(resolveModelRoute("claude-opus-5.6(code)")).toMatchObject({ backend: "code", model: "claude-opus-5.6", runtimeModel: "opus-5.6" });
    expect(resolveModelRoute("sonnet-5.6(cowork)")).toMatchObject({ backend: "cowork", model: "claude-sonnet-5.6", runtimeModel: "sonnet-5.6" });
    expect(listModelEntries(["chat"]).map(formatModelId)).toContain("claude-sonnet-5.6(chat)_640k");
  });

  it("lists gpt-6.3-astra on Chat with the GPT-6.x window and _credit: the web picker marks it as using credits (§73)", () => {
    const ids = listModelEntries(["chat"]).map(formatModelId);
    expect(ids).toContain("gpt-6.3-astra(chat)_272k_credit");
    expect(ids).toContain("gpt-6.2-astra(chat)_272k_credit");
  });

  it("lists gpt-6.2 on Chat with the GPT-6.x window and without _credit: the selector's GPT-6.2 item carries no credits mark (§71)", () => {
    const ids = listModelEntries(["chat"]).map(formatModelId);
    expect(ids).toContain("gpt-6.2(chat)_272k");
    expect(resolveModelRoute("gpt-6.2(chat)_272k")).toMatchObject({ backend: "chat", model: "gpt-6.2" });
  });

  it("lists mai-flash on Chat without a measured window or _credit (§76)", () => {
    const ids = listModelEntries(["chat"]).map(formatModelId);
    expect(ids).toContain("mai-flash(chat)");
    expect(resolveModelRoute("mai-flash(chat)")).toMatchObject({ backend: "chat", model: "mai-flash" });
  });

  it("lists only real Chat models, and every listed ID routes back to its entry", () => {
    process.env.M365_BACKENDS = "chat,cowork,code,word,excel,ppt";
    const chatIds = new Set(getAvailableModels());
    expect(new Set(listModelEntries().map((entry) => entry.backend)).size).toBe(6);
    for (const entry of listModelEntries()) {
      if (entry.backend === "chat") expect(chatIds).toContain(entry.base);
      else if (isRuntimeBackend(entry.backend)) expect(entry.credits).toBe(true);
      expect(resolveModelRoute(formatModelId(entry))).toMatchObject({ backend: entry.backend, model: entry.base });
    }
  });
});

describe("Word's agent as a backend", () => {
  it("routes a (word) ID to Word's model of that name, and any other ID as it is sent", () => {
    expect(resolveModelRoute("claude-opus-5.5(word)")).toEqual({ requested: "claude-opus-5.5(word)", backend: "word", model: "claude-opus-5.5" });
    expect(resolveModelRoute("Claude-Sonnet-5.5(WORD)_640k")).toMatchObject({ backend: "word", model: "claude-sonnet-5.5" });
    // The ID Word's turns send names the same model.
    expect(resolveModelRoute("Opus55(word)")).toMatchObject({ backend: "word", model: "claude-opus-5.5" });
    expect(resolveModelRoute("GPT55(word)")).toMatchObject({ backend: "word", model: "gpt-5.5" });
    expect(resolveModelRoute("NotAModel123(word)")).toMatchObject({ backend: "word", model: "NotAModel123" });
    expect(resolveModelRoute("claude-opus-5.5(word)").runtimeModel).toBeUndefined();
  });

  it("names Word's models as the `chat` backend's are named, and an ID without a backend stays that backend's", () => {
    const chatIds = new Set(getAvailableModels());
    // The `chat` backend's Fable is `claude-fable` and `claude-fable-5.1`.
    expect(WORD_MODELS.map((m) => m.base).filter((base) => !chatIds.has(base))).toEqual(["claude-fable-5.2"]);
    for (const base of ["claude-opus-4.8", "gpt-5.6", "gpt-5.5"]) {
      expect(resolveModelRoute(`${base}(word)`)).toMatchObject({ backend: "word", model: base });
      expect(resolveModelRoute(base)).toMatchObject({ backend: "chat", model: base });
    }
  });

  it("refuses a (word) ID when M365_BACKENDS doesn't list word, and says what its turns spend", () => {
    process.env.M365_BACKENDS = "chat,cowork";
    const route = resolveModelRoute("claude-opus-5.5(word)");
    expect(route.error).toMatch(/word backend isn't enabled/);
    expect(route.error).toMatch(/allowances of Word's Copilot agent/);
    expect(resolveModelRoute("gpt-6.2-sol(code)").error).toMatch(/Copilot credits/);
  });

  it("takes an ID without a backend under M365_DEFAULT_BACKEND=word when Word has the model", () => {
    process.env.M365_DEFAULT_BACKEND = "Word";
    expect(resolveModelRoute("claude-opus-5.5")).toMatchObject({ backend: "word", model: "claude-opus-5.5" });
    process.env.M365_DEFAULT_BACKEND = "word";
    expect(resolveModelRoute("claude-opus-5.5")).toMatchObject({ backend: "word", model: "claude-opus-5.5" });
    expect(resolveModelRoute("auto")).toMatchObject({ backend: "word", model: "auto" });
    expect(resolveModelRoute("claude-sonnet-5")).toMatchObject({ backend: "chat", model: "claude-sonnet-5" });
    // The ID Word's turns send isn't a model name of the proxy's: it stays on the `chat` backend.
    expect(resolveModelRoute("Opus55").backend).toBe("chat");
  });

  it("lists Word's models with the ID their turns send and the turn each was seen to answer, which no ID names, and _credit on the ones billed by credits", () => {
    const entries = listModelEntries(["word"]);
    expect(entries.map((e) => e.base)).toEqual(WORD_MODELS.map((m) => m.base));
    expect(entries.find((e) => e.base === "claude-opus-5.5")).toMatchObject({ backend: "word", credits: false, officeModel: "Opus55", window: 620_000 });
    expect(entries.map(formatModelId)).toEqual([
      "claude-sonnet-5.5(word)",
      "claude-opus-5.5(word)",
      "claude-fable-5.2(word)_credit",
      "gpt-6.2-sol(word)",
      "gpt-6.2-astra(word)_credit",
      "gpt-6.3-astra(word)_credit",
      "gpt-6.1-sol(word)",
      "auto(word)",
      "claude-opus-5(word)",
      "claude-opus-4.8(word)",
      "gpt-5.6(word)",
      "gpt-5.5(word)",
    ]);
    // An ID with its suffix routes as the bare one does.
    expect(resolveModelRoute("claude-fable-5.2(word)_credit")).toEqual({ requested: "claude-fable-5.2(word)_credit", backend: "word", model: "claude-fable-5.2" });
  });
});

describe("Excel's agent as a backend", () => {
  it("routes an (excel) ID to Excel's model of that name, and any other ID as it is sent", () => {
    expect(resolveModelRoute("claude-opus-5.5(excel)")).toEqual({ requested: "claude-opus-5.5(excel)", backend: "excel", model: "claude-opus-5.5" });
    expect(resolveModelRoute("GPT-6.2-Sol(EXCEL)")).toMatchObject({ backend: "excel", model: "gpt-6.2-sol" });
    // The ID Excel's turns send names the same model, and it isn't the ID that Word's turns send for that name.
    expect(resolveModelRoute("ClaudeSlot6(excel)")).toMatchObject({ backend: "excel", model: "claude-opus-5.5" });
    expect(resolveModelRoute("Opus55(excel)")).toMatchObject({ backend: "excel", model: "Opus55" });
    expect(resolveModelRoute("ClaudeSlot6(word)")).toMatchObject({ backend: "word", model: "ClaudeSlot6" });
    expect(resolveModelRoute("NotAModel123(excel)")).toMatchObject({ backend: "excel", model: "NotAModel123" });
  });

  it("names Excel's models as the models of the `chat` backend and of Word's agent are named", () => {
    const chatIds = new Set(getAvailableModels());
    const wordBases = new Set(WORD_MODELS.map((m) => m.base));
    // The `chat` backend's Fable is `claude-fable` and `claude-fable-5.1`; Word's agent has a Fable 5.2 too.
    expect(EXCEL_MODELS.map((m) => m.base).filter((base) => !chatIds.has(base))).toEqual(["claude-fable-5.2"]);
    expect(EXCEL_MODELS.map((m) => m.base).filter((base) => !chatIds.has(base) && !wordBases.has(base))).toEqual([]);
    for (const base of ["gpt-6.1-sol", "gpt-5.6", "gpt-5.5"]) {
      expect(resolveModelRoute(`${base}(excel)`)).toMatchObject({ backend: "excel", model: base });
      expect(resolveModelRoute(base)).toMatchObject({ backend: "chat", model: base });
    }
  });

  it("refuses an (excel) ID when M365_BACKENDS doesn't list excel, and says what its turns spend", () => {
    process.env.M365_BACKENDS = "chat,word";
    const route = resolveModelRoute("claude-opus-5.5(excel)");
    expect(route.error).toMatch(/excel backend isn't enabled/);
    expect(route.error).toMatch(/allowances of Excel's Copilot agent/);
    expect(resolveModelRoute("claude-opus-5.5(word)").error).toBeUndefined();
  });

  it("takes an ID without a backend under M365_DEFAULT_BACKEND=excel when Excel has the model", () => {
    process.env.M365_DEFAULT_BACKEND = "excel";
    expect(resolveModelRoute("gpt-6.2-sol")).toMatchObject({ backend: "excel", model: "gpt-6.2-sol" });
    expect(resolveModelRoute("auto")).toMatchObject({ backend: "excel", model: "auto" });
    expect(resolveModelRoute("claude-opus-4.8")).toMatchObject({ backend: "chat", model: "claude-opus-4.8" });
  });

  it("lists Excel's models with the ID their turns send, and _credit on the ones billed by credits", () => {
    const entries = listModelEntries(["excel"]);
    expect(entries.map((e) => e.base)).toEqual(EXCEL_MODELS.map((m) => m.base));
    expect(entries.find((e) => e.base === "claude-opus-5.5")).toMatchObject({ backend: "excel", credits: false, officeModel: "ClaudeSlot6" });
    expect(entries.map(formatModelId)).toEqual([
      "claude-fable-5.1(excel)_credit",
      "claude-fable-5.2(excel)_credit",
      "claude-sonnet-5.5(excel)",
      "claude-opus-5.5(excel)",
      "gpt-6.2-sol(excel)",
      "auto(excel)",
      "gpt-6.1-sol(excel)",
      "claude-opus-5(excel)",
      "gpt-5.6(excel)",
      "gpt-5.5(excel)",
    ]);
    expect(resolveModelRoute("claude-fable-5.1(excel)_credit")).toEqual({ requested: "claude-fable-5.1(excel)_credit", backend: "excel", model: "claude-fable-5.1" });
  });
});

describe("PowerPoint's agent as a backend", () => {
  it("routes a (ppt) ID to PowerPoint's model of that name, and any other ID as it is sent", () => {
    expect(resolveModelRoute("claude-opus-5.5(ppt)")).toEqual({ requested: "claude-opus-5.5(ppt)", backend: "ppt", model: "claude-opus-5.5" });
    expect(resolveModelRoute("auto(ppt)")).toEqual({ requested: "auto(ppt)", backend: "ppt", model: "auto" });
    expect(resolveModelRoute("Claude-Sonnet-5.6(PPT)")).toMatchObject({ backend: "ppt", model: "claude-sonnet-5.6" });
    // The ID that PowerPoint's turns send names the same model, and it isn't the ID that the turns of Word's agent or of Excel's agent send for that name.
    expect(resolveModelRoute("Opus55Med(ppt)")).toMatchObject({ backend: "ppt", model: "claude-opus-5.5" });
    expect(resolveModelRoute("Opus55(ppt)")).toMatchObject({ backend: "ppt", model: "Opus55" });
    expect(resolveModelRoute("ClaudeSlot6(ppt)")).toMatchObject({ backend: "ppt", model: "ClaudeSlot6" });
    expect(resolveModelRoute("Opus55Med(word)")).toMatchObject({ backend: "word", model: "Opus55Med" });
    expect(resolveModelRoute("NotAModel123(ppt)")).toMatchObject({ backend: "ppt", model: "NotAModel123" });
    expect(resolveModelRoute("claude-opus-5.5(ppt)").runtimeModel).toBeUndefined();
  });

  it("names PowerPoint's models as the models of the `chat` backend are named, and an ID without a backend stays on that backend", () => {
    const chatIds = new Set(getAvailableModels());
    expect(POWERPOINT_MODELS.map((m) => m.base).filter((base) => !chatIds.has(base))).toEqual([]);
    for (const base of ["claude-sonnet-5.6", "gpt-6.2-sol", "gpt-6.3-astra"]) {
      expect(resolveModelRoute(`${base}(ppt)`)).toMatchObject({ backend: "ppt", model: base });
      expect(resolveModelRoute(base)).toMatchObject({ backend: "chat", model: base });
    }
  });

  it("refuses a (ppt) ID when M365_BACKENDS doesn't list ppt, and says what its turns spend", () => {
    process.env.M365_BACKENDS = "chat,word,excel";
    const route = resolveModelRoute("claude-opus-5.5(ppt)");
    expect(route.error).toMatch(/ppt backend isn't enabled/);
    expect(route.error).toMatch(/allowances of PowerPoint's Copilot agent/);
    expect(resolveModelRoute("claude-opus-5.5(excel)").error).toBeUndefined();
  });

  it("takes an ID without a backend under M365_DEFAULT_BACKEND=ppt when PowerPoint has the model", () => {
    process.env.M365_DEFAULT_BACKEND = "ppt";
    expect(resolveModelRoute("claude-sonnet-5.6")).toMatchObject({ backend: "ppt", model: "claude-sonnet-5.6" });
    expect(resolveModelRoute("auto")).toMatchObject({ backend: "ppt", model: "auto" });
    expect(resolveModelRoute("claude-opus-4.8")).toMatchObject({ backend: "chat", model: "claude-opus-4.8" });
    // The ID that PowerPoint's turns send isn't one of the proxy's model names: it stays on the `chat` backend.
    expect(resolveModelRoute("Opus55Med").backend).toBe("chat");
  });

  it("sends an ID with (powerpoint), which names no backend, to the `chat` backend as it is, also when M365_DEFAULT_BACKEND is set", () => {
    // The backend of PowerPoint's agent has the name `ppt`.
    expect(resolveModelRoute("claude-opus-5.5(ppt)").backend).toBe("ppt");
    for (const id of ["claude-opus-5.5(powerpoint)", "auto(PowerPoint)", "gpt-6.2-astra(powerpoint)_credit"]) {
      delete process.env.M365_DEFAULT_BACKEND;
      expect(resolveModelRoute(id)).toEqual({ requested: id, backend: "chat", model: id });
      for (const backend of ["cowork", "code", "word", "excel", "ppt", "powerpoint"]) {
        process.env.M365_DEFAULT_BACKEND = backend;
        expect(resolveModelRoute(id), backend).toEqual({ requested: id, backend: "chat", model: id });
      }
    }
  });

  it("lists PowerPoint's models with the ID their turns send, and _credit on the ones billed by credits", () => {
    const entries = listModelEntries(["ppt"]);
    expect(entries.map((e) => e.base)).toEqual(POWERPOINT_MODELS.map((m) => m.base));
    expect(entries.find((e) => e.base === "claude-opus-5.5")).toMatchObject({ backend: "ppt", credits: false, officeModel: "Opus55Med" });
    expect(entries.map(formatModelId)).toEqual([
      "claude-sonnet-5.5(ppt)",
      "claude-sonnet-5.6(ppt)",
      "claude-opus-5.5(ppt)",
      "gpt-6.2-sol(ppt)",
      "auto(ppt)",
      "gpt-6.2-astra(ppt)_credit",
      "gpt-6.3-astra(ppt)_credit",
    ]);
    expect(resolveModelRoute("gpt-6.2-astra(ppt)_credit")).toEqual({ requested: "gpt-6.2-astra(ppt)_credit", backend: "ppt", model: "gpt-6.2-astra" });
  });
});

describe("the Office apps' agents among the backends", () => {
  it("officeAgentFor: the app behind a backend, and nothing for `chat` or the agent runtime's backends", () => {
    expect(officeAgentFor("word")).toBe(WORD_AGENT);
    expect(officeAgentFor("excel")).toBe(EXCEL_AGENT);
    expect(officeAgentFor("ppt")).toBe(POWERPOINT_AGENT);
    for (const backend of ["chat", "cowork", "code", "powerpoint", "outlook", "constructor", ""]) expect(officeAgentFor(backend)).toBeUndefined();
  });

  it("enabledOfficeAgents: the apps whose backends M365_BACKENDS lists", () => {
    expect(enabledOfficeAgents()).toEqual([WORD_AGENT, EXCEL_AGENT, POWERPOINT_AGENT]);
    process.env.M365_BACKENDS = "chat,cowork";
    expect(enabledOfficeAgents()).toEqual([]);
    process.env.M365_BACKENDS = "word";
    expect(enabledOfficeAgents()).toEqual([WORD_AGENT]);
    process.env.M365_BACKENDS = "excel,word";
    expect(enabledOfficeAgents()).toEqual([EXCEL_AGENT, WORD_AGENT]);
    process.env.M365_BACKENDS = "ppt,chat,excel";
    expect(enabledOfficeAgents()).toEqual([POWERPOINT_AGENT, EXCEL_AGENT]);
  });
});
