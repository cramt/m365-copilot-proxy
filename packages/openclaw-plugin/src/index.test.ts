import { describe, it, expect, beforeAll, afterAll } from "vitest";
import { generateOpenClawConfig, startForOpenClaw, type ProxyHandle } from "./index.js";
import { getAvailableModels, getToneForModel } from "@m365-copilot/core";

// --- Sample tools for integration tests ---

const SAMPLE_TOOLS = [
  {
    type: "function" as const,
    function: {
      name: "read_file",
      description: "Read a file from the filesystem",
      parameters: {
        type: "object",
        properties: {
          path: { type: "string", description: "Absolute path to the file" },
        },
        required: ["path"],
      },
    },
  },
  {
    type: "function" as const,
    function: {
      name: "bash",
      description: "Run a shell command",
      parameters: {
        type: "object",
        properties: {
          command: { type: "string", description: "The command to run" },
        },
        required: ["command"],
      },
    },
  },
];

// --- Unit tests (no network) ---

describe("generateOpenClawConfig", () => {
  it("generates valid config with all models", () => {
    const config = generateOpenClawConfig(4141);

    expect(config.models.mode).toBe("merge");
    expect(config.models.providers.m365.baseUrl).toBe("http://localhost:4141/v1");
    expect(config.models.providers.m365.api).toBe("openai-completions");

    const modelIds = config.models.providers.m365.models.map((m) => m.id);
    for (const id of getAvailableModels()) {
      expect(modelIds).toContain(id);
    }
  });

  it("generates agent defaults with m365/ prefix and marks reasoning models", () => {
    const config = generateOpenClawConfig(9999);

    expect(config.models.providers.m365.baseUrl).toBe("http://localhost:9999/v1");

    for (const key of Object.keys(config.agents.defaults.models)) {
      expect(key).toMatch(/^m365\//);
    }

    const models = config.models.providers.m365.models;
    expect(models.find((m) => m.id === "gpt-6-think-deeper")?.reasoning).toBe(true);
    // A reasoning tone even though its ID has no `-think-deeper` suffix (#23).
    expect(models.find((m) => m.id === "gpt-6-sol")?.reasoning).toBe(true);
    expect(models.find((m) => m.id === "gpt-6.1-sol")).toMatchObject({ name: "GPT-6.1 Sol", reasoning: true });
    // Premium accounts only: a non-premium account is refused the model by licence (hypotheses §70).
    expect(models.find((m) => m.id === "gpt-6.3-astra")).toMatchObject({ name: "GPT-6.3 Astra (premium)", reasoning: true });
    // The selector's "GPT-6.2" item, a chat tone (`Gpt_62_Chat`) that sent no chain of thought; premium
    // accounts only, like GPT-6.3 Astra (hypotheses §71).
    expect(models.find((m) => m.id === "gpt-6.2")).toMatchObject({ name: "GPT-6.2 (premium)", reasoning: false });
    // The selector's "MAI Flash" item (`Mai_Auto`), emits ChainOfThoughtSummary (hypotheses §76).
    expect(models.find((m) => m.id === "mai-flash")).toMatchObject({ name: "MAI Flash", reasoning: true });
    expect(models.find((m) => m.id === "mai-auto")).toMatchObject({ name: "MAI Flash", reasoning: true });
    expect(models.find((m) => m.id === "gpt-5.6-think-deeper")?.reasoning).toBe(true);
    // Gpt_5_6_Chat is a chat tone, not a reasoning one — it must not inherit
    // its sibling's `reasoning` flag just because the version number matches.
    expect(models.find((m) => m.id === "gpt-5.6-quick")?.reasoning).toBe(false);
    expect(models.find((m) => m.id === "think-deeper")?.reasoning).toBe(true);
    expect(models.find((m) => m.id === "quick")?.reasoning).toBe(false);
  });

  it.each([
    ["gpt-5.5-think-deeper", "GPT-5.5 Think Deeper"],
    ["gpt-6.2-sol", "GPT-6.2 Sol (premium)"],
    ["gpt-6.2-astra", "GPT-6.2 Astra (premium)"],
    ["gpt-6-astra", "GPT-6 Astra (premium)"],
  ])("marks %s as a reasoning model, named %s (#212)", (id, name) => {
    const models = generateOpenClawConfig().models.providers.m365.models;
    expect(models.find((m) => m.id === id)).toMatchObject({ name, reasoning: true });
  });

  it("marks every _Reasoning tone and no _Chat tone as a reasoning model (#212)", () => {
    const models = generateOpenClawConfig().models.providers.m365.models;
    const wrong = models.filter(({ id, reasoning }) => {
      const tone = getToneForModel(id);
      return (tone.endsWith("_Reasoning") && !reasoning) || (tone.endsWith("_Chat") && reasoning);
    });
    expect(wrong.map((m) => m.id)).toEqual([]);
  });

  it("names the two Opus models apart — one tone, two models (§24, §36)", () => {
    const models = generateOpenClawConfig().models.providers.m365.models;
    expect(models.find((m) => m.id === "claude-opus")?.name).toBe("Claude Opus 5.5");
    expect(models.find((m) => m.id === "claude-opus-4.8")?.name).toMatch(/^Claude Opus 4\.8/);
    // The legacy ID reaches the same route, so it names the model that answers.
    expect(models.find((m) => m.id === "claude-opus-4.5")?.name).toMatch(/^Claude Opus 4\.8/);
    // Claude_Auto over StreamHub answers as Opus 5.5, not counted in Opus's budget (§62).
    expect(models.find((m) => m.id === "claude-auto")?.name).toMatch(/^Claude Opus 5\.5 via Claude_Auto/);
  });
});

// --- Integration tests against real M365 Copilot via proxy ---
// Requires valid auth credentials in ~/.config/opencode-m365/secrets.json
// Only 3 API calls to avoid rate limiting

describe.skipIf(!process.env.M365_LIVE)("OpenClaw proxy integration (live)", () => {
  let proxy: ProxyHandle;
  let baseUrl: string;

  beforeAll(async () => {
    const result = await startForOpenClaw({ port: 0 });
    proxy = result.proxy;
    baseUrl = `http://localhost:${proxy.port}`;
  }, 30000);

  afterAll(async () => {
    if (proxy) await proxy.close();
  });

  it("GET /health and /v1/models work", async () => {
    const health = await fetch(`${baseUrl}/health`);
    expect(health.status).toBe(200);
    expect((await health.json() as any).status).toBe("ok");

    const models = await fetch(`${baseUrl}/v1/models`);
    expect(models.status).toBe(200);
    const data: any = await models.json();
    expect(data.data.map((m: any) => m.id)).toContain("m365-copilot");
  });

  it("POST /v1/chat/completions returns a text response", async () => {
    const res = await fetch(`${baseUrl}/v1/chat/completions`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model: "m365-copilot",
        messages: [{ role: "user", content: "What is 2+2? Answer with just the number." }],
        stream: false,
      }),
    });

    expect(res.status).toBe(200);
    const data: any = await res.json();
    expect(data.choices[0].message.role).toBe("assistant");
    expect(data.choices[0].message.content.length).toBeGreaterThan(0);
    console.log("Response:", data.choices[0].message.content.slice(0, 200));
  }, 120000);

  it("POST /v1/chat/completions with tools detects tool calls", async () => {
    const res = await fetch(`${baseUrl}/v1/chat/completions`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model: "m365-copilot",
        messages: [{ role: "user", content: "Read the file /etc/hostname" }],
        tools: SAMPLE_TOOLS,
        stream: false,
      }),
    });

    expect(res.status).toBe(200);
    const data: any = await res.json();
    const choice = data.choices[0];
    console.log("Tool response:", JSON.stringify(choice, null, 2).slice(0, 500));

    // M365 is non-deterministic — tool call is expected but text is acceptable
    if (choice.finish_reason === "tool_calls") {
      expect(choice.message.tool_calls.length).toBeGreaterThan(0);
      expect(choice.message.tool_calls[0].function.name).toBe("read_file");
    } else {
      // At minimum, we got a valid response back through the proxy
      expect(choice.message.content.length).toBeGreaterThan(0);
    }
  }, 120000);
});
