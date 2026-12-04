import { join, resolve } from "node:path";
import { describe, expect, it } from "vitest";
import { TaskFiles, artifactLinks, localPath, selectFiles, taskFolder, type TaskFile } from "./files.js";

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
