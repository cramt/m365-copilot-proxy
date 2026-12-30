import { meteredBudgetOf, PRIORITY_ACCESS_FALLBACK_ENV } from "./copilot.js";
import { createLogger } from "./log.js";
import type { MeteredBudget } from "./priority-access.js";
import { officeAgentModelFor, type OfficeAgentApp } from "./office-agent.js";
import { EXCEL_AGENT } from "./excel-agent.js";
import { POWERPOINT_AGENT } from "./powerpoint-agent.js";
import { WORD_AGENT } from "./word-agent.js";

const log = createLogger("backends");

// --- Which M365 surface a model runs on ---------------------------------------
//
// `chat` is Microsoft 365 Copilot Chat (Chathub or StreamHub, session.ts): what
// the proxy has always used. `cowork` and `code` are the web app's Cowork and
// Code tabs. Both run on the Copilot agent runtime (aether.ts), which reads a
// longer turn than Chat does (GPT-6.2 Sol answered about 885k tokens in one
// turn, Chat's GPT-6.x about 272k) and isn't under Chat's per-user throttle,
// but every turn is charged to the account's Copilot credits (docs/hypotheses.md
// §48). `word` is Word for the web's Copilot pane, whose agent runs on AugLoop's
// OfficeAgent workflow (office-agent.ts, word-agent.ts): a premium account's
// turns on its Opus 5.5, Opus 5, Opus 4.8, Sonnet 5.5 and GPT-6.2 Sol count on
// allowances of Word's own, apart from the `chat` backend's (docs/hypotheses.md
// §78). `excel` is Excel for the web's pane, on the same workflow
// (excel-agent.ts), with Excel's own picker and allowances (§82). `ppt` is
// PowerPoint for the web's pane, whose agent runs on another workflow of
// AugLoop (powerpoint-agent.ts), with its own picker and allowances (§85). That
// backend's name is short because a user types a backend's name: in a model ID,
// in M365_BACKENDS and M365_DEFAULT_BACKEND, and after the scripts' `--app` and
// `--only`. The module, the allowances (`powerpoint-sonnet-5.5`) and their
// fields in a response's `usage` (`x_m365_powerpoint_*`), which no user types,
// have the app's whole name.
//
// A model ID names its backend in parentheses, then the tokens one turn has been
// seen to carry and whether turns cost credits: `gpt-6.2-sol(chat)_272k`,
// `gpt-6.2-sol(cowork)_885k_credit`. An Office app's ID doesn't name the tokens,
// because an ID is permanent and that number can change: `claude-opus-5.5(word)`,
// `claude-fable-5.2(excel)_credit`. Only the parentheses route; the rest is
// information, so a client may send `gpt-6.2-sol(cowork)` or an ID with stale
// suffixes. An ID without parentheses is a Chat model, as before, unless
// M365_DEFAULT_BACKEND moves it.

/** The backends that are an Office app's Copilot agent (office-agent.ts). */
export type OfficeBackend = "word" | "excel" | "ppt";
export type Backend = "chat" | "cowork" | "code" | OfficeBackend;
export const BACKENDS: readonly Backend[] = ["chat", "cowork", "code", "word", "excel", "ppt"];

/** The backends that run on the Copilot agent runtime (aether.ts). */
export type RuntimeBackend = "cowork" | "code";
export function isRuntimeBackend(backend: Backend): backend is RuntimeBackend {
  return backend === "cowork" || backend === "code";
}

/** Each Office app's backend, and what its pane sends that is the app's own. */
const OFFICE_AGENTS: ReadonlyMap<string, OfficeAgentApp> = new Map([WORD_AGENT, EXCEL_AGENT, POWERPOINT_AGENT].map((app) => [app.backend, app]));

/** The Office app behind a backend, when the backend is an app's Copilot agent. */
export function officeAgentFor(backend: string): OfficeAgentApp | undefined {
  return OFFICE_AGENTS.get(backend);
}

/** The Office apps whose backends M365_BACKENDS enables. */
export function enabledOfficeAgents(): OfficeAgentApp[] {
  return enabledBackends().map(officeAgentFor).filter((app): app is OfficeAgentApp => app !== undefined);
}

function isBackend(name: string): name is Backend {
  return (BACKENDS as readonly string[]).includes(name);
}

/**
 * The backends whose models `/v1/models` lists (M365_BACKENDS, a comma list;
 * default all of them). A request may name `cowork`, `code`, `word`, `excel` or
 * `ppt` only when it's listed: `M365_BACKENDS=chat` keeps a proxy off the
 * credit-charged runtime and off the allowances of Word, Excel and PowerPoint.
 * Requests for the `chat` backend are always served, and an ID without a backend
 * stays on that backend unless M365_DEFAULT_BACKEND moves it (defaultBackend).
 */
export function enabledBackends(): Backend[] {
  const raw = process.env.M365_BACKENDS?.trim();
  if (!raw) return [...BACKENDS];
  const out: Backend[] = [];
  for (const name of raw.split(",").map((s) => s.trim().toLowerCase()).filter(Boolean)) {
    if (!isBackend(name)) {
      log.info(`M365_BACKENDS: unknown backend "${name}" ignored (known: ${BACKENDS.join(", ")})`);
      continue;
    }
    if (!out.includes(name)) out.push(name);
  }
  return out.length > 0 ? out : ["chat"];
}

/**
 * Where a model ID without a `(backend)` goes (M365_DEFAULT_BACKEND, default
 * `chat`), when that backend is enabled and serves the model; anything else
 * stays on Chat.
 */
export function defaultBackend(): Backend {
  const name = process.env.M365_DEFAULT_BACKEND?.trim().toLowerCase();
  if (!name || name === "chat") return "chat";
  if (!isBackend(name)) {
    log.info(`M365_DEFAULT_BACKEND: unknown backend "${name}" ignored`);
    return "chat";
  }
  if (!enabledBackends().includes(name)) {
    log.info(`M365_DEFAULT_BACKEND=${name} isn't in M365_BACKENDS; model IDs without a backend stay on chat`);
    return "chat";
  }
  return name;
}

/** One model on one backend, as `/v1/models` lists it. */
export interface ModelEntry {
  /** The proxy's model ID, without suffixes: a model ID of the `chat` backend, that backend's name for an agent-runtime model, or an Office app's model ID (word-agent.ts, excel-agent.ts, powerpoint-agent.ts). */
  base: string;
  backend: Backend;
  /** Tokens (o200k) one turn has been seen to carry; absent when not measured. */
  window?: number;
  /** Turns are charged to the account's Copilot credits. */
  credits: boolean;
  /** The agent runtime's ID for the model (`cowork` and `code`). */
  runtimeModel?: string;
  /** The ID an Office app's agent takes for the model: its turn's `selectedModel` (`word`, `excel`) or `agentModelType` (`ppt`). */
  officeModel?: string;
}

// Chat models, one per model rather than per alias. Windows from docs/
// hypotheses.md §47: GPT-6.x answered ~252k tokens in one turn and refused
// ~291k (its standard 272k window); GPT-6 Think Deeper 81k and not 97k; the
// Claude models 2M characters (~645k tokens, Sonnet 5 refused 2.6M; Sonnet 5.5
// and Fable refused ~806k tokens); GPT-6.3 Astra read ~1M tokens in one turn
// but kept ~272k across turns (§73 F213). Opus 5.5, Sonnet 4.6, Sonnet 5.6 and
// GPT-6.2 weren't measured and take their family's number; GPT-5.x has none.
// "Uses credits" is the web picker's mark, and StreamHub bills those turns (§45
// F122). The picker listed GPT-6.3 Astra with it on 2026-12-15 (§73), and its
// GPT-6.2 item carries none in the selector's reply (§71 F201).
const CHAT_MODELS: ReadonlyArray<{ base: string; window?: number; credits?: boolean }> = [
  { base: "gpt-6.3-astra", window: 272_000, credits: true },
  { base: "gpt-6.2", window: 272_000 },
  { base: "gpt-6.2-sol", window: 272_000 },
  { base: "gpt-6.2-astra", window: 272_000, credits: true },
  { base: "gpt-6.1-sol", window: 272_000 },
  { base: "gpt-6-sol", window: 272_000 },
  { base: "gpt-6-astra", window: 272_000, credits: true },
  { base: "gpt-6-think-deeper", window: 80_000 },
  { base: "gpt-5.6-think-deeper" },
  { base: "gpt-5.6" },
  { base: "gpt-5.5-think-deeper" },
  { base: "gpt-5.5" },
  { base: "claude-opus-5.5", window: 640_000 },
  { base: "claude-opus-4.8", window: 640_000 },
  { base: "claude-sonnet-5.6", window: 640_000 },
  { base: "claude-sonnet-5.5", window: 640_000 },
  { base: "claude-sonnet-5", window: 640_000 },
  { base: "claude-sonnet-4.6", window: 640_000 },
  { base: "claude-fable", window: 640_000, credits: true },
  { base: "mai-flash" },
  { base: "m365-copilot" },
];

// The agent runtime's models (`GET /v1/models`, the same list for Cowork and
// Code), under the Chat names of the same models. Windows measured on Cowork,
// one needle turn each (§48): every GPT model answered 2.0M characters (~806k
// tokens). GPT-6.2 Sol on the `llmapi` bucket (`gpt-6.2-sol-substrate`, which
// replaced `gpt-6.2-sol` in the catalog on Nov 19) answered 885,233 o200k
// tokens and refused 891,591, on Cowork and Code alike; GPT-6.2 Astra and Sol
// Fast refused 891,591 too, so every GPT model takes 885k. Opus 5.5 and Sonnet
// 5.5 answered 1.6M characters (~645k), and Sonnet 5.5 refused 2.0M. The Fast
// variants serve the same models faster and take their numbers. Code is the
// same runtime. On 2026-12-22 the catalog listed Opus 5.6 and Sonnet 5.6, with
// no Fast variant, and no longer Sonnet 5.5, which it still serves (§80 F244).
// Their windows aren't measured, so they carry the 5.5 models' 640k (H80a): with
// none, `/v1/models` would advertise 1,000,000 tokens.
const RUNTIME_MODELS: ReadonlyArray<{ base: string; runtimeModel: string; window?: number }> = [
  { base: "gpt-6.2-sol", runtimeModel: "gpt-6.2-sol", window: 885_000 },
  { base: "gpt-6.2-sol-substrate", runtimeModel: "gpt-6.2-sol-substrate", window: 885_000 },
  { base: "gpt-6.2-sol-fast", runtimeModel: "gpt-6.2-sol-fast", window: 885_000 },
  { base: "gpt-6.2-astra", runtimeModel: "gpt-6.2-astra", window: 885_000 },
  { base: "gpt-6.1-sol", runtimeModel: "gpt-6.1-sol-substrate", window: 885_000 },
  { base: "gpt-5.5", runtimeModel: "gpt-5.5", window: 885_000 },
  { base: "claude-opus-5.6", runtimeModel: "opus-5.6", window: 640_000 },
  { base: "claude-opus-5.5", runtimeModel: "opus-5.5", window: 640_000 },
  { base: "claude-opus-5.5-fast", runtimeModel: "opus-5.5-fast", window: 640_000 },
  { base: "claude-sonnet-5.6", runtimeModel: "sonnet-5.6", window: 640_000 },
  { base: "claude-sonnet-5.5", runtimeModel: "sonnet-5.5", window: 640_000 },
];

/** The agent runtime's entry for a model, by its Chat name or its runtime ID. */
function runtimeEntry(model: string): (typeof RUNTIME_MODELS)[number] | undefined {
  const id = model.trim().toLowerCase();
  return RUNTIME_MODELS.find((m) => m.base === id || m.runtimeModel === id);
}

/** The agent runtime's ID for a model: its table entry's, or the ID itself for one the table doesn't know. */
export function runtimeModelFor(model: string): string {
  return runtimeEntry(model)?.runtimeModel ?? model.trim();
}

// An Office app's models are those of its own table (word-agent.ts WORD_MODELS,
// excel-agent.ts EXCEL_MODELS, powerpoint-agent.ts POWERPOINT_MODELS), named as
// the models of the `chat` backend are: the name doesn't say which model
// answers. The ones billed by Copilot credits carry `_credit`, and the app's
// model contract says whether the account may use them (docs/hypotheses.md §78).

/** `272k`, `640k`, `1m`. */
export function formatWindow(tokens: number): string {
  return tokens >= 1_000_000 && tokens % 1_000_000 === 0 ? `${tokens / 1_000_000}m` : `${Math.round(tokens / 1000)}k`;
}

/**
 * The ID `/v1/models` lists for an entry: `<base>(<backend>)[_<window>][_credit]`,
 * an Office app's without the window (see the notes at the top of this file).
 */
export function formatModelId(entry: ModelEntry): string {
  const window = entry.window && !officeAgentFor(entry.backend) ? `_${formatWindow(entry.window)}` : "";
  return `${entry.base}(${entry.backend})${window}${entry.credits ? "_credit" : ""}`;
}

/**
 * Every model on the given backends (default: the enabled ones), in listing
 * order. With the runtime's live catalog (aether.ts `runtimeCatalog`), Cowork
 * and Code list only what it has now, and a model the table doesn't know under
 * its runtime ID, without a window; without one, the whole table.
 */
export function listModelEntries(backends: readonly Backend[] = enabledBackends(), catalog?: readonly string[] | null): ModelEntry[] {
  const runtime = catalog
    ? [
        ...RUNTIME_MODELS.filter((m) => catalog.includes(m.runtimeModel)),
        ...catalog.filter((id) => !RUNTIME_MODELS.some((m) => m.runtimeModel === id)).map((id) => ({ base: id, runtimeModel: id, window: undefined })),
      ]
    : RUNTIME_MODELS;
  const out: ModelEntry[] = [];
  for (const backend of backends) {
    if (backend === "chat") {
      for (const m of CHAT_MODELS) out.push({ base: m.base, backend, window: m.window, credits: !!m.credits });
    } else if (officeAgentFor(backend)) {
      for (const m of officeAgentFor(backend)!.models) out.push({ base: m.base, backend, window: m.window, credits: !!m.credits, officeModel: m.selectedModel });
    } else {
      for (const m of runtime) out.push({ base: m.base, backend, window: m.window, credits: true, runtimeModel: m.runtimeModel });
    }
  }
  return out;
}

/** What a requested model ID resolves to. */
export interface ModelRoute {
  /** The ID the request named; responses echo it. */
  requested: string;
  backend: Backend;
  /**
   * The model behind the suffixes. On Chat, a model ID as getToneForModel and
   * the rest of the Chat routing take it; on the agent runtime, the model's Chat
   * name when the table knows it (framing defaults key on it); on an Office app,
   * its name in the app's table; else the ID as sent.
   */
  model: string;
  /** The agent runtime's model ID (`cowork` and `code`). */
  runtimeModel?: string;
  /** Set when the request can't be served: the backend isn't enabled. */
  error?: string;
}

// `<base>(<backend>)` and any `_<tag>` suffixes after it.
const SUFFIXED_ID = new RegExp(`^(.+?)\\((${BACKENDS.join("|")})\\)((?:_[a-z0-9.]+)*)$`, "i");

/** What a backend's turns spend, for the refusal of one that isn't enabled. */
function backendCost(backend: Backend): string {
  const app = officeAgentFor(backend);
  return app ? `its turns can count on the allowances of ${app.name}'s Copilot agent` : "its turns spend Copilot credits";
}

/**
 * Route a requested model ID to its backend (see the notes at the top of this file).
 * `fallback` is where an ID without a backend goes; a caller routing many IDs at once
 * passes `defaultBackend()` read once, so a bad M365_DEFAULT_BACKEND is logged once.
 */
export function resolveModelRoute(requested: string, fallback?: Backend): ModelRoute {
  const id = requested.trim();
  const m = SUFFIXED_ID.exec(id);
  if (!m) {
    const bare = fallback ?? defaultBackend();
    const app = officeAgentFor(bare);
    if (app) {
      if (app.models.some((m) => m.base === id.toLowerCase())) return officeRoute(requested, bare, app, id);
    } else if (bare !== "chat" && runtimeEntry(id)) return runtimeRoute(requested, bare, id);
    return { requested, backend: "chat", model: id };
  }
  const backend = m[2].toLowerCase() as Backend;
  const base = m[1].trim();
  if (backend === "chat") return { requested, backend, model: base };
  if (!enabledBackends().includes(backend)) {
    return {
      requested,
      backend,
      model: base,
      error: `The ${backend} backend isn't enabled, so ${requested} can't be served: ${backendCost(backend)}. Add it to M365_BACKENDS (now "${enabledBackends().join(",")}").`,
    };
  }
  const app = officeAgentFor(backend);
  return app ? officeRoute(requested, backend, app, base) : runtimeRoute(requested, backend, base);
}

function runtimeRoute(requested: string, backend: Backend, base: string): ModelRoute {
  const entry = runtimeEntry(base);
  return { requested, backend, model: entry?.base ?? base, runtimeModel: entry?.runtimeModel ?? base };
}

/** An Office app's route for a model: its name in the app's table, or the ID as sent for one the table doesn't know. */
function officeRoute(requested: string, backend: Backend, app: OfficeAgentApp, base: string): ModelRoute {
  return { requested, backend, model: officeAgentModelFor(app, base).base };
}

/**
 * The model to serve a metered request with once its priority-access budget is
 * used up, instead of a 429: `M365_OPUS_FALLBACK_MODEL` for Opus 5.5 (typically
 * `claude-opus-4.8`), `M365_SONNET_FALLBACK_MODEL` for the paid Sonnet (typically
 * `claude-sonnet-5`). Opt-in, because it swaps the model: the response's
 * `model` field then names the one that answered. Ignored when it names a
 * metered model itself or a different backend. Lives here and not in copilot.ts:
 * copilot.ts importing backends.ts closes a cycle through office-agent.ts.
 * Null for a budget with no such variable.
 */
export function priorityAccessFallbackModel(budget: MeteredBudget): string | null {
  const name = PRIORITY_ACCESS_FALLBACK_ENV[budget];
  const v = name ? process.env[name]?.trim() : undefined;
  if (!v) return null;
  // A fallback reuses the Chat session, even when bare requests default elsewhere.
  const route = resolveModelRoute(v, "chat");
  if (route.backend !== "chat") {
    log.info(`${name} ignored: priority-access fallback requires Chat, got ${route.backend}`);
    return null;
  }
  // Known tags were stripped by resolveModelRoute. A typo left on a GPT
  // model would silently select the default tone instead.
  if (/\([^()]+\)(?:_[a-z0-9.]+)*$/i.test(route.model)) {
    log.info(`${name} ignored: unrecognized fallback backend`);
    return null;
  }
  return meteredBudgetOf(route.model) ? null : route.model;
}
