import { z } from "zod/v4";

// --- OpenAI Request Schemas ---

export const ToolCallFunction = z.object({
  name: z.string(),
  arguments: z.string(),
});

export const ToolCall = z.object({
  id: z.string(),
  type: z.literal("function").default("function"),
  function: ToolCallFunction,
});

export const ToolDefinition = z.object({
  type: z.literal("function").default("function"),
  function: z.object({
    name: z.string(),
    description: z.string().optional(),
    parameters: z.any().optional(),
  }),
});

export const ChatMessage = z.object({
  // `developer` is OpenAI's reasoning-model role — it replaces `system` for o1/
  // gpt-5-class reasoning models, and clients like Hermes emit it when pointed at
  // a `*-think-deeper` model. Accept it and normalize to `system` so every
  // downstream consumer only ever sees the four canonical roles.
  role: z.enum(["system", "developer", "user", "assistant", "tool"]).transform(
    (r) => (r === "developer" ? "system" : r),
  ),
  content: z.union([
    z.string(),
    z.array(
      z.object({
        type: z.string(),
        text: z.string().optional(),
        // OpenAI image parts (pi sends a read image as a data URL): kept for image input.
        image_url: z.object({ url: z.string() }).passthrough().optional(),
        // OpenAI file parts (a document as a data URL): uploaded to OneDrive (core file-upload.ts).
        file: z.object({ filename: z.string().optional(), file_data: z.string().optional() }).passthrough().optional(),
      }),
    ),
  ]).nullable().optional(),
  tool_calls: z.array(ToolCall).optional(),
  tool_call_id: z.string().optional(),
  name: z.string().optional(),
});

export const ChatCompletionRequest = z.object({
  // Default when the client sends no model. An explicit reasoning tone is a more
  // reliable default than `m365-copilot` (the `magic` auto-router), which is
  // high-variance at turn-1 tool-calling (see docs/hypotheses.md F24 + correction:
  // magic swung 0/2 → 2/2 across probes; explicit tones pin a specific backend).
  model: z.string().optional().default("gpt-5.5-think-deeper"),
  messages: z.array(ChatMessage).min(1),
  stream: z.boolean().optional().default(false),
  // OpenAI streaming option: include_usage=true → emit a final chunk with `usage`.
  stream_options: z.object({ include_usage: z.boolean().optional() }).optional(),
  temperature: z.number().optional(),
  max_tokens: z.number().optional(),
  // The newer name of max_tokens (pi sends this one; OpenAI's spec allows null). M365 has
  // no output setting; a "length" answer reports it as reached (handler.ts, usage).
  max_completion_tokens: z.number().nullish(),
  tools: z.array(ToolDefinition).optional(),
  tool_choice: z.union([
    z.enum(["auto", "none", "required"]),
    z.object({
      type: z.literal("function"),
      function: z.object({ name: z.string() }),
    }),
  ]).optional(),
  // A stable per-session key. copilot-api fills it from Claude Code's
  // `metadata.user_id` session and from Codex's own `prompt_cache_key`: both are
  // the client's session id, which tells two sessions with the same first
  // message apart (see SessionPool).
  prompt_cache_key: z.string().optional(),
  user: z.string().optional(),
  // OpenAI's reasoning effort. The agent runtime (Cowork, Code) and an Office
  // app's agent take it as the model's effort; Chat as the `thinkingLevel` of a
  // tone that has levels (core's `thinkingLevelFor`), and ignores it for the
  // other tones.
  reasoning_effort: z.string().optional(),
});
