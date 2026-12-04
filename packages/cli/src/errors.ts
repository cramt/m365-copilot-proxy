// Errors the CLI reports, and the exit code each kind maps to. The codes follow
// gemini-api's: 0 ok, 1 a runtime or API error, 2 a usage or validation error,
// 3 an authentication error. A run that ended `failed` still exits 0 and says so
// in its `status`, as gemini-api's `agent run` does: the command worked.

export type ErrorKind = "usage" | "auth" | "api" | "runtime";

export const EXIT_CODES: Record<ErrorKind, number> = { runtime: 1, api: 1, usage: 2, auth: 3 };

export class CliError extends Error {
  constructor(
    readonly kind: ErrorKind,
    message: string,
    readonly details: { hints?: string[]; status?: number; code?: string; retryAfterSeconds?: number } = {},
  ) {
    super(message);
    this.name = "CliError";
  }

  get exitCode(): number {
    return EXIT_CODES[this.kind];
  }
}

export const usageError = (message: string, ...hints: string[]) => new CliError("usage", message, { hints });

const MODEL_CODES = new Set(["model_not_found", "ModelNotInCatalog", "MODEL_NOT_IN_CATALOG"]);

/** An HTTP failure from M365 (the in-process proxy, a remote proxy or the agent runtime), by status. */
export function httpError(status: number, message: string, code?: string, retryAfterSeconds?: number): CliError {
  if (status === 401 || status === 403) {
    return new CliError("auth", message, { status, code, hints: ["Run `m365-copilot-api whoami` to check the sign-in."] });
  }
  if (status === 400 || status === 413 || status === 422 || MODEL_CODES.has(code ?? "")) {
    return new CliError("usage", message, { status, code, hints: hintsFor(code) });
  }
  return new CliError("api", message, { status, code, retryAfterSeconds, hints: hintsFor(code) });
}

function hintsFor(code: string | undefined): string[] {
  switch (code) {
    case "model_not_found":
    case "ModelNotInCatalog":
    case "MODEL_NOT_IN_CATALOG":
      return ["Run `m365-copilot-api models --live` for the models the agent runtime has now."];
    case "m365_throttled":
      return ["M365 throttles conversations started per hour; wait, or run the task on cowork/code (`--backend cowork`)."];
    default:
      return [];
  }
}

/** Anything thrown, as a CliError: sign-in failures are `auth`, the rest `runtime`. */
export function asCliError(err: unknown): CliError {
  if (err instanceof CliError) return err;
  const message = err instanceof Error ? err.message : String(err);
  if (/AADSTS\d+|sign[- ]?in|no token|token for the copilot agent runtime|interaction_required|invalid_grant/i.test(message)) {
    return new CliError("auth", message, { hints: ["Run `m365-copilot-api whoami`; sign-in reuses the proxy's ~/.config/opencode-m365 cache."] });
  }
  return new CliError("runtime", message);
}
