import { CliError } from "./errors.js";

// Where a command's output goes. Stdout carries the result only (the answer,
// a file path, a JSON object); progress, the runtime agent's steps and notes go
// to stderr, so `$(m365-copilot-api …)` captures just the result.

export interface Io {
  stdout(text: string): void;
  stderr(text: string): void;
  readStdin(): Promise<string>;
  /** Whether stdin is a terminal (nothing piped). */
  stdinIsTTY: boolean;
  cwd: string;
  home: string;
  env: NodeJS.ProcessEnv;
}

export function processIo(): Io {
  return {
    stdout: (t) => void process.stdout.write(t),
    stderr: (t) => void process.stderr.write(t),
    readStdin: async () => {
      const chunks: Buffer[] = [];
      for await (const chunk of process.stdin) chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
      return Buffer.concat(chunks).toString("utf8");
    },
    stdinIsTTY: !!process.stdin.isTTY,
    cwd: process.cwd(),
    home: process.env.USERPROFILE || process.env.HOME || process.cwd(),
    env: process.env,
  };
}

export type OutputFormat = "text" | "json";

/** One JSON object per result; numbers rounded so credits read as credits. */
export function jsonLine(value: unknown): string {
  return `${JSON.stringify(value, (_k, v) => (typeof v === "number" && !Number.isInteger(v) ? Math.round(v * 1e4) / 1e4 : v), 2)}\n`;
}

/** The error as the user (or an agent, under --agent-mode / -o json) reads it. */
export function renderError(err: CliError, structured: boolean): string {
  if (structured) {
    return jsonLine({
      error: err.message,
      kind: err.kind,
      exit_code: err.exitCode,
      ...(err.details.status ? { status: err.details.status } : {}),
      ...(err.details.code ? { code: err.details.code } : {}),
      ...(err.details.retryAfterSeconds ? { retry_after: err.details.retryAfterSeconds } : {}),
      ...(err.details.hints?.length ? { hints: err.details.hints } : {}),
    });
  }
  const hints = (err.details.hints ?? []).map((h) => `  ${h}\n`).join("");
  const retry = err.details.retryAfterSeconds ? `  Retry after ${err.details.retryAfterSeconds} s.\n` : "";
  return `Error: ${err.message}\n${hints}${retry}`;
}
