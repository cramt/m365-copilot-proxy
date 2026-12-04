import { jsonLine } from "./io.js";
import { loadCore } from "./lazy.js";
import { CHAT_ALSO_METERED, CHAT_DEFAULT_MODEL, DEFAULT_EFFORT, pickRuntimeModel } from "./models.js";
import { VERSION, type Command } from "./registry.js";
import { HARNESSES, harnessIds, installSkill, selectHarnesses } from "./skill.js";

export const modelsCommand: Command = {
  name: "models",
  summary: "The models each backend runs, and the defaults",
  args: "",
  flags: [{ name: "live", type: "boolean", description: "Ask the agent runtime for its catalog now (it changes; no credits spent)" }],
  examples: ["m365-copilot-api models", "m365-copilot-api models --live -o json"],
  async run(ctx) {
    const { io } = ctx;
    const { listModelEntries, formatWindow, meteredBudgetOf, METERED_BUDGETS } = await loadCore();
    // A metered Chat model's turns each draw a small daily and weekly allowance (the budget's label).
    const allowanceOf = (id: string): string | null => {
      const budget = meteredBudgetOf(id) ?? CHAT_ALSO_METERED[id] ?? null;
      return budget ? METERED_BUDGETS[budget].label : null;
    };
    const chat = listModelEntries(["chat"]).map((m) => ({ id: m.base, window: m.window ?? null, credits: m.credits, allowance: allowanceOf(m.base) }));
    if (ctx.args.flags.live !== true || ctx.dryRun) {
      const runtime = listModelEntries(["cowork"], null).map((m) => ({ id: m.runtimeModel ?? m.base, alias: m.base, window: m.window ?? null }));
      if (ctx.format === "json") {
        io.stdout(jsonLine({ chat: { default: CHAT_DEFAULT_MODEL, models: chat }, runtime: { default: pickRuntimeModel(null), default_effort: DEFAULT_EFFORT, models: runtime, live: false } }));
        return 0;
      }
      io.stdout(`Chat (default ${CHAT_DEFAULT_MODEL}; "allowance": each turn draws a small daily and weekly allowance, "credits": Copilot credits):\n`);
      for (const m of chat) io.stdout(`  ${m.id.padEnd(24)} ${m.window ? `${formatWindow(m.window)} tokens` : ""}${m.credits ? "  credits" : ""}${m.allowance ? `  allowance (${m.allowance})` : ""}\n`);
      io.stdout(`Cowork / Code (credits; default the best listed, Fable, else ${pickRuntimeModel(null)}, at effort ${DEFAULT_EFFORT}). Run --live for what's listed now:\n`);
      for (const m of runtime) io.stdout(`  ${m.id.padEnd(24)} ${m.window ? `${formatWindow(m.window)} tokens` : ""}\n`);
      return 0;
    }
    const catalog = await ctx.runtime().catalog();
    const best = pickRuntimeModel(catalog.models);
    const rows = catalog.models.map((m) => ({
      id: m.id,
      name: m.display_name ?? m.id,
      provider: m.provider ?? null,
      efforts: m.supported_effort_levels ?? [],
      credit_multiplier: m.usage_multiplier ?? null,
      fast: m.fast_mode ?? false,
      orchestrator: m.orchestrator_type ?? null,
      default: m.id === best,
    }));
    if (ctx.format === "json") {
      io.stdout(jsonLine({ chat: { default: CHAT_DEFAULT_MODEL, models: chat }, runtime: { default: best, default_effort: DEFAULT_EFFORT, models: rows, live: true } }));
      return 0;
    }
    io.stdout(`Cowork / Code, live (default ${best}, effort ${DEFAULT_EFFORT}):\n`);
    for (const r of rows) {
      io.stdout(`  ${r.id.padEnd(24)} ${String(r.name).padEnd(22)} ${String(r.provider ?? "").padEnd(10)} x${r.credit_multiplier ?? "?"}  effort ${r.efforts.join("/")}${r.default ? "  <- default" : ""}\n`);
    }
    return 0;
  },
};

export const whoamiCommand: Command = {
  name: "whoami",
  summary: "The signed-in Microsoft 365 account, the runtime endpoint and the Copilot credit budget",
  args: "",
  flags: [],
  examples: ["m365-copilot-api whoami", "m365-copilot-api whoami -o json"],
  async run(ctx) {
    const { io } = ctx;
    if (ctx.dryRun) {
      io.stderr("[DRY-RUN] whoami signs in (the proxy's ~/.config/opencode-m365 cache) and reads /v1/entitlement; nothing was sent.\n");
      return 0;
    }
    const { AETHER_SCOPE, decodeJwt, getToken, getTokenForScope } = await loadCore();
    const chatToken = await getToken();
    const claims = decodeJwt(chatToken);
    const runtimeToken = await getTokenForScope([AETHER_SCOPE]).catch(() => null);
    let endpoint: string | null = null;
    let budget: Record<string, unknown> | null = null;
    let runtimeError: string | null = null;
    if (runtimeToken) {
      try {
        const client = ctx.runtime();
        endpoint = (await client.connect()).endpoint;
        budget = await client.entitlement();
      } catch (err) {
        runtimeError = err instanceof Error ? err.message : String(err);
      }
    } else runtimeError = "no token for the agent runtime";
    const info = {
      account: claims.upn ?? null,
      name: claims.name ?? null,
      tenant: claims.tid,
      user: claims.oid,
      chat_token_expires: new Date(claims.exp * 1000).toISOString(),
      runtime: runtimeToken ? { endpoint, credits_budget: budget?.budget ?? null, credits_remaining: budget?.remaining ?? null, resets: budget?.resetOn ?? null } : null,
      ...(runtimeError ? { runtime_error: runtimeError } : {}),
    };
    if (ctx.format === "json") {
      io.stdout(jsonLine(info));
      return 0;
    }
    io.stdout(`${info.account ?? info.user}${info.name ? ` (${info.name})` : ""}\n`);
    io.stdout(`  tenant ${info.tenant}\n  Chat token valid until ${info.chat_token_expires}\n`);
    if (info.runtime) {
      io.stdout(`  Cowork/Code: ${info.runtime.endpoint ?? "?"}\n`);
      if (info.runtime.credits_budget !== null) io.stdout(`  Copilot credits: ${Number(info.runtime.credits_remaining).toLocaleString("en-US")} of ${Number(info.runtime.credits_budget).toLocaleString("en-US")} left this month (resets ${String(info.runtime.resets ?? "?").slice(0, 10)})\n`);
    }
    if (runtimeError) io.stderr(`m365-copilot-api: Cowork/Code: ${runtimeError}\n`);
    return 0;
  },
};

export const installSkillCommand: Command = {
  name: "install-skill",
  summary: "Install the m365-copilot-api skill for coding agents (Claude Code, Codex, GitHub Copilot, pi, …)",
  args: "[agent...]",
  flags: [
    { name: "agent", short: "a", type: "list", placeholder: "<id>", description: `Agents (comma-separated or repeated, or "all"; default the first four): ${harnessIds()}` },
    { name: "global", short: "g", type: "boolean", description: "Into your home directory, for every project (default: this project)" },
  ],
  examples: ["m365-copilot-api install-skill", "m365-copilot-api install-skill --agent claude-code,codex --global", "m365-copilot-api install-skill claude-code codex --global", "m365-copilot-api install-skill --agent all --dry-run"],
  async run(ctx) {
    const { io, args } = ctx;
    // Agents may also come as words: PowerShell passes an unquoted `--agent a,b` as `--agent a b`.
    const harnesses = selectHarnesses([...(args.flags.agent as string[]), ...args.positionals]);
    const global = args.flags.global === true;
    const targets = installSkill(global ? io.home : io.cwd, global, harnesses, ctx.dryRun);
    if (ctx.format === "json") {
      io.stdout(jsonLine({ dry_run: ctx.dryRun, targets }));
      return 0;
    }
    for (const t of targets) {
      io.stderr(`${ctx.dryRun ? "[DRY-RUN] " : ""}${t.status}: ${t.path} (${t.agents.join(", ")})\n`);
      if (!ctx.dryRun) io.stdout(`${t.path}\n`);
    }
    if (ctx.dryRun) io.stderr("[DRY-RUN] nothing was written.\n");
    return 0;
  },
};

export const versionCommand: Command = {
  name: "version",
  summary: "The version",
  args: "",
  flags: [],
  examples: [],
  async run(ctx) {
    ctx.io.stdout(ctx.format === "json" ? jsonLine({ version: VERSION, harnesses: HARNESSES.map((h) => h.id) }) : `m365-copilot-api ${VERSION}\n`);
    return 0;
  },
};
