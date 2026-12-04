import { readFileSync, statSync } from "node:fs";
import { basename, extname, resolve } from "node:path";
import type { ContentPart } from "./chat.js";
import { usageError } from "./errors.js";
import type { UploadFile } from "./runtime.js";

// Files given with -i: read once, then sent the way each backend takes them.
// Chat takes images as `image_url` parts and documents as `file` parts (the
// proxy uploads those to OneDrive); the runtime takes uploads into the task's
// workspace (docs/m365-copilot-api.md §14, a task's files).

/** The most one -i file may be: the CLI's own cap, not a runtime limit anyone measured. */
export const MAX_INPUT_BYTES = 50 * 1024 * 1024;

const MIME: Record<string, string> = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".bmp": "image/bmp",
  ".pdf": "application/pdf",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  ".doc": "application/msword",
  ".xls": "application/vnd.ms-excel",
  ".ppt": "application/vnd.ms-powerpoint",
  ".csv": "text/csv",
  ".tsv": "text/tab-separated-values",
  ".txt": "text/plain",
  ".log": "text/plain",
  ".md": "text/markdown",
  ".json": "application/json",
  ".html": "text/html",
  ".htm": "text/html",
  ".xml": "application/xml",
  ".yaml": "application/yaml",
  ".yml": "application/yaml",
  ".zip": "application/zip",
};

export function mimeFor(path: string): string {
  return MIME[extname(path).toLowerCase()] ?? "application/octet-stream";
}

export interface InputFile extends UploadFile {
  path: string;
}

/** Read -i files; a repeated name gets a numbered prefix, since the runtime refuses a second upload under one name. */
export function readInputs(paths: readonly string[], cwd: string): InputFile[] {
  const seen = new Map<string, number>();
  return paths.map((p) => {
    const path = resolve(cwd, p);
    let size: number;
    try {
      const st = statSync(path);
      if (!st.isFile()) throw usageError(`-i ${p} isn't a file`);
      size = st.size;
    } catch (err: any) {
      if (err?.kind) throw err;
      throw usageError(`-i ${p}: ${err?.code === "ENOENT" ? "no such file" : err?.message ?? err}`);
    }
    if (size > MAX_INPUT_BYTES) throw usageError(`-i ${p} is ${(size / 1048576).toFixed(1)} MB; the most one file may be is ${MAX_INPUT_BYTES / 1048576} MB`);
    const base = basename(path);
    const n = seen.get(base) ?? 0;
    seen.set(base, n + 1);
    return { path, name: n === 0 ? base : `${n + 1}-${base}`, type: mimeFor(path), bytes: readFileSync(path) };
  });
}

/** The parts a Chat message carries for these files. */
export function chatParts(files: readonly InputFile[]): ContentPart[] {
  return files.map((f) => {
    const url = `data:${f.type};base64,${Buffer.from(f.bytes).toString("base64")}`;
    return f.type.startsWith("image/")
      ? { type: "image_url" as const, image_url: { url } }
      : { type: "file" as const, file: { filename: f.name, file_data: url } };
  });
}

/** The prompt from the positional words, then stdin under --stdin (both: the words, a blank line, stdin). */
export async function promptFrom(words: readonly string[], useStdin: boolean, readStdin: () => Promise<string>): Promise<string> {
  const prompt = words.join(" ").trim();
  if (!useStdin) return prompt;
  const piped = (await readStdin()).trim();
  return [prompt, piped].filter(Boolean).join("\n\n");
}
