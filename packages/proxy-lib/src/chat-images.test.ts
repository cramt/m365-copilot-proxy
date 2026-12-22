import { describe, it, expect } from "vitest";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import type { CapturedImage } from "@m365-copilot/core";
import { renderImagesMarkdown, withoutInlineImages, type RenderImagesDeps } from "./chat-images.js";

const image = (url: string): CapturedImage => ({ referenceUrls: [url] } as CapturedImage);
const bytes = Buffer.from("\x89PNG fake");
const deps: RenderImagesDeps = {
  token: async () => "tok",
  fetchBytes: async () => ({ data: bytes, contentType: "image/png" }),
  now: () => new Date("2026-12-05T12:59:20.690Z"),
};

describe("renderImagesMarkdown", () => {
  it("inlines a data URI for plain chat", async () => {
    const md = await renderImagesMarkdown([image("https://a.invalid/1")], { kind: "inline" }, deps);
    expect(md).toBe(`![generated image](data:image/png;base64,${bytes.toString("base64")})`);
  });

  it("writes a file and links its path on tool turns", async () => {
    const dir = join(await mkdtemp(join(tmpdir(), "chat-images-")), "nested");
    const md = await renderImagesMarkdown([image("https://a.invalid/1")], { kind: "file", dir }, deps);
    const path = /^!\[generated image\]\((.+)\)$/.exec(md)?.[1];
    expect(dirname(path!)).toBe(dir);
    expect(basename(path!)).toMatch(/^m365-image-2026-12-05T12-59-20-690Z-[0-9a-f]{8}\.png$/);
    expect(await readFile(path!)).toEqual(bytes);
    expect(md).not.toContain("base64");
  });

  it("falls back to the artifact URL when the bytes can't be fetched", async () => {
    const md = await renderImagesMarkdown([image("https://a.invalid/1")], { kind: "file", dir: "/unused" }, {
      ...deps,
      fetchBytes: async () => { throw new Error("401"); },
    });
    expect(md).toBe("![generated image](https://a.invalid/1)");
  });

  it("falls back to the artifact URL when the file can't be written", async () => {
    // A directory can't be made under a regular file (ENOTDIR).
    const file = join(await mkdtemp(join(tmpdir(), "chat-images-")), "a-file");
    await writeFile(file, "");
    const md = await renderImagesMarkdown([image("https://a.invalid/1")], { kind: "file", dir: join(file, "images") }, deps);
    expect(md).toBe("![generated image](https://a.invalid/1)");
  });
});

describe("withoutInlineImages", () => {
  it("drops data-URI images and keeps the words around them", () => {
    const text = `Here's your swan.\n\n![generated image](data:image/png;base64,${"A".repeat(50_000)})`;
    expect(withoutInlineImages(text)).toBe("Here's your swan.\n\n");
  });

  it("keeps linked images", () => {
    expect(withoutInlineImages("![generated image](/tmp/x.png)")).toBe("![generated image](/tmp/x.png)");
  });
});
