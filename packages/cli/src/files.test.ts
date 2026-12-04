import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { describe, expect, it } from "vitest";
import { TaskFiles, artifactLinks, assertWritable, localPath, selectFiles, taskFolder, type TaskFile } from "./files.js";

const file = (path: string): TaskFile => ({ path, size: 1, mimeType: null, modified: null, webUrl: null, id: path, driveId: "d" });
const FILES = [file("input/sales.csv"), file("output/summary.docx"), file("output/charts/q4.png")];

describe("task files", () => {
  it("finds the task's OneDrive folder in its live detail, and none before it has one", () => {
    expect(taskFolder({ snapshot: { odFolderDriveId: "b!x", odFolderItemId: "01AB" } })).toEqual({ driveId: "b!x", itemId: "01AB" });
    expect(taskFolder({ snapshot: { odFolderDriveId: "", odFolderItemId: "" } })).toBeNull();
    expect(taskFolder(null)).toBeNull();
  });

  it("downloads output/ by default, the uploads too under --all, and files by name", () => {
    expect(selectFiles(FILES, [], false).map((f) => f.path)).toEqual(["output/summary.docx", "output/charts/q4.png"]);
    expect(selectFiles(FILES, [], true)).toHaveLength(3);
    expect(selectFiles(FILES, ["summary.docx"], false).map((f) => f.path)).toEqual(["output/summary.docx"]);
    expect(() => selectFiles(FILES, ["missing.pptx"], false)).toThrow(/No file missing.pptx/);
  });

  it("writes output/ files at the top of --out, others under their path, never outside it", () => {
    const out = resolve("dl");
    expect(localPath(out, file("output/charts/q4.png"))).toBe(join(out, "charts", "q4.png"));
    expect(localPath(out, file("input/sales.csv"))).toBe(join(out, "input", "sales.csv"));
    expect(localPath(out, file("output/../../etc/passwd"))).toBe(join(out, "etc", "passwd"));
  });

  it("refuses hidden files and folders, which in a project are configuration", () => {
    const out = resolve("dl");
    for (const p of ["output/.github/workflows/ci.yml", "output/.env", "output/docs\\.git\\config", "input/.ssh/id_rsa"]) {
      expect(() => localPath(out, file(p)), p).toThrow(/hidden/);
    }
    expect(localPath(out, file("output/v1.2/report.docx"))).toBe(join(out, "v1.2", "report.docx"));
  });

  it("keeps a file that's already there unless --force", () => {
    const dir = mkdtempSync(join(tmpdir(), "m365-copilot-api-files-"));
    try {
      const there = join(dir, "summary.docx");
      writeFileSync(there, "mine");
      expect(() => assertWritable([there, join(dir, "new.docx")], false)).toThrow(/summary\.docx already exists/);
      expect(() => assertWritable([there], true)).not.toThrow();
      expect(() => assertWritable([join(dir, "new.docx")], false)).not.toThrow();
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("takes a linked document only from the task's own output folder in the user's own drive, by Graph's name", async () => {
    const SLUG = "regional-sales-2026-12-04";
    const items: Record<string, Record<string, unknown>> = {
      "b!mine/doc": { id: "doc", name: "summary.docx", size: 37076, file: {}, parentReference: { id: "out" } },
      "b!mine/out": { id: "out", name: "output", folder: {}, parentReference: { id: "task" } },
      "b!mine/task": { id: "task", name: SLUG, folder: {}, parentReference: { id: "tasks" } },
      "b!mine/other-doc": { id: "other-doc", name: "notes.docx", file: {}, parentReference: { id: "other-out" } },
      "b!mine/other-out": { id: "other-out", name: "output", folder: {}, parentReference: { id: "other-task" } },
      "b!mine/other-task": { id: "other-task", name: "another-task-2026-12-04", folder: {} },
      "b!mine/loose": { id: "loose", name: "budget.xlsx", file: {}, parentReference: { id: "documents" } },
      "b!mine/documents": { id: "documents", name: "Documents", folder: {}, parentReference: { id: "root" } },
      // The same shape in a drive someone shared with the user.
      "b!theirs/doc": { id: "doc", name: "ci.yml", file: {}, parentReference: { id: "out" } },
      "b!theirs/out": { id: "out", name: "output", folder: {}, parentReference: { id: "task" } },
      "b!theirs/task": { id: "task", name: SLUG, folder: {} },
    };
    const fetchFake = (async (url: string) => {
      if (url.includes("/me/drive")) return Response.json({ id: "b!mine" });
      const m = /drives\/([^/]+)\/items\/([^/?]+)/.exec(url);
      const item = m ? items[`${decodeURIComponent(m[1])}/${decodeURIComponent(m[2])}`] : undefined;
      return item ? Response.json(item) : new Response("{}", { status: 404 });
    }) as typeof fetch;
    const files = new TaskFiles({ getToken: async () => "t", fetch: fetchFake });
    const link = (id: string, drive: string, name: string) => artifactLinks(`[x](context:file?itemId=${id}&driveId=${encodeURIComponent(drive)}&name=${encodeURIComponent(name)})`)[0];

    expect(await files.verifyOutput(link("doc", "b!mine", ".github/workflows/ci.yml"), SLUG)).toMatchObject({ path: "output/summary.docx", id: "doc", driveId: "b!mine", size: 37076 });
    expect(await files.verifyOutput(link("other-doc", "b!mine", "notes.docx"), SLUG)).toBeNull();
    expect(await files.verifyOutput(link("loose", "b!mine", "budget.xlsx"), SLUG)).toBeNull();
    expect(await files.verifyOutput(link("doc", "b!theirs", "ci.yml"), SLUG)).toBeNull();
    expect(await files.verifyOutput(link("gone", "b!mine", "gone.docx"), SLUG)).toBeNull();
  });

  it("reads the documents a reply links to, decoded, once each", () => {
    const text = "[summary.docx](context:file?itemId=01ABCDEF&driveId=b%21Xy9Z&name=summary.docx) is ready; see [it](context:file?itemId=01ABCDEF&driveId=b%21Xy9Z&name=summary.docx) again.";
    expect(artifactLinks(text)).toEqual([{ path: "output/summary.docx", size: 0, mimeType: null, modified: null, webUrl: null, id: "01ABCDEF", driveId: "b!Xy9Z" }]);
    expect(artifactLinks("no links here")).toEqual([]);
  });

  it("lists a folder through Graph, into subfolders and across pages", async () => {
    const pages: Record<string, unknown> = {
      root: { value: [{ id: "in", name: "input", folder: {} }], "@odata.nextLink": "https://graph/page2" },
      page2: { value: [{ id: "out", name: "output", folder: {} }] },
      in: { value: [{ id: "f1", name: "sales.csv", size: 62, file: { mimeType: "text/csv" } }] },
      out: { value: [{ id: "f2", name: "summary.docx", size: 37076, file: {} }] },
    };
    const fetchFake = (async (url: string) => {
      const key = url.includes("page2") ? "page2" : /items\/([^/]+)\/children/.exec(url)?.[1] ?? "";
      return Response.json(pages[key]);
    }) as typeof fetch;
    const files = await new TaskFiles({ getToken: async () => "t", fetch: fetchFake }).list({ driveId: "d", itemId: "root" });
    expect(files.map((f) => [f.path, f.size])).toEqual([["input/sales.csv", 62], ["output/summary.docx", 37076]]);
  });
});
