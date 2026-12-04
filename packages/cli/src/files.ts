import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, resolve, sep } from "node:path";
import { z } from "zod/v4";
import { CliError, httpError } from "./errors.js";
import { loadCore } from "./lazy.js";

// A Cowork/Code task keeps its files in the user's OneDrive: the task's folder
// (`snapshot.odFolderDriveId` / `odFolderItemId` in its live detail) holds
// `input/` (the uploads) and `output/` (what the agent made: summary.docx, …).
// The runtime's own `/v1/files` serves a path only with a file_id, so they're
// read through Microsoft Graph, with the Graph token the proxy's sign-in already
// has for Chat's file uploads (core file-upload.ts).

const GRAPH = "https://graph.microsoft.com/v1.0";
const GRAPH_SCOPES = ["https://graph.microsoft.com/.default"];
const MAX_DEPTH = 4;

export interface TaskFile {
  /** Relative to the task's folder: `output/summary.docx`. */
  path: string;
  size: number;
  mimeType: string | null;
  modified: string | null;
  webUrl: string | null;
  id: string;
  driveId: string;
}

const DriveItem = z.object({
  id: z.string(),
  name: z.string(),
  size: z.number().optional(),
  folder: z.object({}).passthrough().optional(),
  file: z.object({ mimeType: z.string().optional() }).passthrough().optional(),
  lastModifiedDateTime: z.string().optional(),
  webUrl: z.string().optional(),
}).passthrough();
const Children = z.object({ value: z.array(DriveItem).default([]), "@odata.nextLink": z.string().optional() }).passthrough();

export interface TaskFolder {
  driveId: string;
  itemId: string;
}

/** The task's OneDrive folder, from its live detail; null when it has none (yet). */
export function taskFolder(detail: Record<string, unknown> | null): TaskFolder | null {
  const snapshot = (detail?.snapshot ?? {}) as Record<string, unknown>;
  const driveId = snapshot.odFolderDriveId;
  const itemId = snapshot.odFolderItemId;
  return typeof driveId === "string" && driveId && typeof itemId === "string" && itemId ? { driveId, itemId } : null;
}

/**
 * The files a run's reply links to (`[summary.docx](context:file?itemId=…&driveId=…&name=summary.docx)`):
 * the documents its agent made, in OneDrive at once. The task's folder shows in
 * its live detail only minutes later (when its container idles), or with the
 * first such document (hypotheses §69 F192).
 */
export function artifactLinks(text: string): TaskFile[] {
  const out: TaskFile[] = [];
  for (const m of text.matchAll(/context:file\?([^)\s"'<>]+)/g)) {
    const q = new URLSearchParams(m[1].replace(/&amp;/g, "&"));
    const id = q.get("itemId");
    const driveId = q.get("driveId");
    const name = q.get("name");
    if (!id || !driveId || out.some((f) => f.id === id)) continue;
    out.push({ path: `output/${name ?? id}`, size: 0, mimeType: null, modified: null, webUrl: null, id, driveId });
  }
  return out;
}

export class TaskFiles {
  private token: Promise<string> | null = null;
  private readonly fetchImpl: typeof fetch;

  constructor(private readonly options: { getToken?: () => Promise<string | null>; fetch?: typeof fetch } = {}) {
    this.fetchImpl = options.fetch ?? fetch;
  }

  private auth(): Promise<string> {
    this.token ??= (async () => {
      const token = this.options.getToken ? await this.options.getToken() : await (await loadCore()).getTokenForScope(GRAPH_SCOPES);
      if (!token) throw new CliError("auth", "No Microsoft Graph token for the task's OneDrive folder", { hints: ["Run `m365-copilot-api whoami`."] });
      return token;
    })();
    return this.token;
  }

  /** Every file under the folder, depth first, `input/` and `output/` included. */
  async list(folder: TaskFolder): Promise<TaskFile[]> {
    const out: TaskFile[] = [];
    const walk = async (itemId: string, prefix: string, depth: number): Promise<void> => {
      let url: string | undefined = `${GRAPH}/drives/${encodeURIComponent(folder.driveId)}/items/${encodeURIComponent(itemId)}/children?$select=id,name,size,file,folder,lastModifiedDateTime,webUrl`;
      while (url) {
        const res = await this.fetchImpl(url, { headers: { authorization: `Bearer ${await this.auth()}`, accept: "application/json" } });
        const text = await res.text();
        if (!res.ok) throw httpError(res.status, `Listing the task's files: HTTP ${res.status} ${text.slice(0, 200)}`);
        const page = Children.parse(JSON.parse(text));
        for (const item of page.value) {
          const path = `${prefix}${item.name}`;
          if (item.folder) {
            if (depth < MAX_DEPTH) await walk(item.id, `${path}/`, depth + 1);
          } else {
            out.push({ path, size: item.size ?? 0, mimeType: item.file?.mimeType ?? null, modified: item.lastModifiedDateTime ?? null, webUrl: item.webUrl ?? null, id: item.id, driveId: folder.driveId });
          }
        }
        url = page["@odata.nextLink"];
      }
    };
    await walk(folder.itemId, "", 0);
    return out;
  }

  /** Download one file to `dest`; resolves to its size. */
  async download(file: TaskFile, dest: string): Promise<number> {
    const res = await this.fetchImpl(`${GRAPH}/drives/${encodeURIComponent(file.driveId)}/items/${encodeURIComponent(file.id)}/content`, {
      headers: { authorization: `Bearer ${await this.auth()}` },
    });
    if (!res.ok) throw httpError(res.status, `Downloading ${file.path}: HTTP ${res.status}`);
    const bytes = Buffer.from(await res.arrayBuffer());
    mkdirSync(dirname(dest), { recursive: true });
    writeFileSync(dest, bytes);
    return bytes.length;
  }

  /**
   * Delete the task's folder (it goes to the OneDrive recycle bin). Deleting a
   * task leaves its folder, uploads included (hypotheses §69 F192).
   */
  async removeFolder(folder: TaskFolder): Promise<boolean> {
    const res = await this.fetchImpl(`${GRAPH}/drives/${encodeURIComponent(folder.driveId)}/items/${encodeURIComponent(folder.itemId)}`, {
      method: "DELETE",
      headers: { authorization: `Bearer ${await this.auth()}` },
    });
    if (res.ok || res.status === 404) return res.status !== 404;
    throw httpError(res.status, `Deleting the task's OneDrive folder: HTTP ${res.status}`);
  }
}

/**
 * Where a task file goes under `outDir`: `output/` files at its top (the
 * agent's deliverables), anything else under its own path. Never outside it.
 */
export function localPath(outDir: string, file: Pick<TaskFile, "path">): string {
  const rel = file.path.startsWith("output/") ? file.path.slice("output/".length) : file.path;
  const root = resolve(outDir);
  const dest = resolve(root, ...rel.split("/").filter((p) => p && p !== "." && p !== ".."));
  if (dest !== root && !dest.startsWith(root + sep)) throw new CliError("runtime", `Refusing to write ${file.path} outside ${root}`);
  return dest;
}

/** The files `agent download` takes: those named (by path or file name), else `output/` (all files under --all). */
export function selectFiles(files: readonly TaskFile[], names: readonly string[], all: boolean): TaskFile[] {
  if (names.length) {
    const picked = files.filter((f) => names.some((n) => f.path === n || f.path.endsWith(`/${n}`) || f.path === `output/${n}`));
    const missing = names.filter((n) => !picked.some((f) => f.path === n || f.path.endsWith(`/${n}`)));
    if (missing.length) throw new CliError("usage", `No file ${missing.join(", ")} in the task (it has ${files.map((f) => f.path).join(", ") || "none"})`);
    return picked;
  }
  return all ? [...files] : files.filter((f) => f.path.startsWith("output/"));
}
