import { z } from "zod/v4";

// Which model a command runs on when the user names none.
//
// Cowork and Code charge Copilot credits against a monthly budget (1,000,000 on
// the account this was built on). Their default is Opus 5.5 while the runtime's
// live catalog lists it (else the strongest model it lists), at effort xhigh:
// two steps above the runtime's own default (medium), for work such as code
// reviews where depth is worth the credits. Chat defaults to GPT-5.5 Think
// Deeper, the proxy's own default: every account reaches it, and its turns draw
// nothing. The stronger Chat models are metered: each turn of Opus 5.5 (40 a
// day, 75 a week), Sonnet 5.5 (80 / 150) or, on a premium account, GPT-6.2 Sol
// (40 / 75) draws a priority-access allowance, and GPT-6.2 Astra and Fable spend
// credits (docs/hypotheses.md §24 F55, §26, §66 F186).

export const CHAT_DEFAULT_MODEL = "gpt-5.5-think-deeper";

/**
 * Chat models whose turns draw a daily and weekly allowance beyond those the proxy meters
 * itself (core's meteredBudgetOf: Opus 5.5, Sonnet 5.5): GPT-6.2 Sol, on every route of a
 * premium account (docs/hypotheses.md §66 F186).
 */
export const CHAT_ALSO_METERED: Readonly<Record<string, "gpt-6.2-sol">> = { "gpt-6.2-sol": "gpt-6.2-sol" };

/**
 * The default first, then the rest strongest first. Opus 5.5 stays the default when a new
 * model appears in the catalog (`-m` takes any). A Fast variant is the same model served
 * faster at twice the credits: `--fast` picks it.
 */
export const RUNTIME_PREFERENCE: readonly RegExp[] = [
  /^opus-5\.5$/,
  /fable/i,
  /^gpt-6\.2-astra$/,
  /^sonnet-5\.5$/,
  /^gpt-6\.2-sol(-substrate)?$/,
];

export const EFFORTS = ["low", "medium", "high", "xhigh", "max"] as const;
export type Effort = (typeof EFFORTS)[number];
export const DEFAULT_EFFORT: Effort = "xhigh";

export const RuntimeModel = z.object({
  id: z.string().min(1),
  display_name: z.string().optional(),
  description: z.string().optional(),
  provider: z.string().optional(),
  orchestrator_type: z.string().optional(),
  default_effort_level: z.string().optional(),
  supported_effort_levels: z.array(z.string()).optional(),
  llm_health_bucket: z.string().optional(),
  fast_mode: z.boolean().optional(),
  usage_multiplier: z.number().optional(),
}).passthrough();
export type RuntimeModel = z.infer<typeof RuntimeModel>;

export const RuntimeCatalog = z.object({
  models: z.array(RuntimeModel).default([]),
  auto_health_buckets: z.array(z.string()).optional(),
}).passthrough();
export type RuntimeCatalog = z.infer<typeof RuntimeCatalog>;

/**
 * The model a runtime command runs on: the one named (`toRuntimeId` maps Chat
 * names such as `claude-opus-5.5` to the runtime's `opus-5.5`: core's
 * runtimeModelFor), else the first of RUNTIME_PREFERENCE the catalog lists, its
 * Fast variant under `fast`. Without a catalog (dry runs, an unreachable
 * `/v1/models`) the fallback is Opus 5.5.
 */
export function pickRuntimeModel(
  catalog: readonly RuntimeModel[] | null,
  named?: string,
  fast = false,
  toRuntimeId: (model: string) => string = (m) => m,
): string {
  if (named?.trim()) return toRuntimeId(named.trim().replace(/\((chat|cowork|code)\).*$/i, ""));
  const ids = (catalog ?? []).map((m) => m.id);
  for (const pattern of RUNTIME_PREFERENCE) {
    const base = ids.find((id) => pattern.test(id) && !/-fast$/.test(id));
    if (!base) continue;
    if (fast && ids.includes(`${base}-fast`)) return `${base}-fast`;
    return base;
  }
  const anyModel = ids.find((id) => fast || !/-fast$/.test(id)) ?? ids[0];
  return anyModel ?? (fast ? "opus-5.5-fast" : "opus-5.5");
}

/**
 * The effort to send: the one asked for, lowered to the most the model
 * supports (GPT-6.2 Sol stops at xhigh) when the catalog says what that is.
 */
export function pickEffort(model: RuntimeModel | undefined, asked: Effort = DEFAULT_EFFORT): { effort: Effort; lowered: boolean } {
  const supported = (model?.supported_effort_levels ?? []).filter((e): e is Effort => (EFFORTS as readonly string[]).includes(e));
  if (supported.length === 0 || supported.includes(asked)) return { effort: asked, lowered: false };
  const rank = EFFORTS.indexOf(asked);
  const below = supported.filter((e) => EFFORTS.indexOf(e) <= rank).sort((a, b) => EFFORTS.indexOf(b) - EFFORTS.indexOf(a));
  return { effort: below[0] ?? supported[0], lowered: true };
}
