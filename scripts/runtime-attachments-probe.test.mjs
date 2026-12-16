// runtime-attachments-probe.mjs's offline parts: the stored ZIP its .docx and .xlsx fixtures are, reading
// a response that isn't JSON, an `fr` event's content, and what counts as a clean verification. No turns.
import { crc32 } from "node:zlib";
import { describe, expect, it } from "vitest";
import { cleanedUp, contentText, readBody, storedZip, verified } from "./runtime-attachments-probe.mjs";

/** A stored ZIP's entries, read back from its local headers, and its end record's count and offset. */
function unzip(zip) {
  const entries = [];
  let at = 0;
  while (zip.readUInt32LE(at) === 0x04034b50) {
    const size = zip.readUInt32LE(at + 18);
    const nameLength = zip.readUInt16LE(at + 26);
    const dataAt = at + 30 + nameLength + zip.readUInt16LE(at + 28);
    const data = zip.subarray(dataAt, dataAt + size);
    entries.push({ name: zip.subarray(at + 30, at + 30 + nameLength).toString("utf8"), method: zip.readUInt16LE(at + 8), crc: zip.readUInt32LE(at + 14), data });
    at = dataAt + size;
  }
  const end = zip.length - 22;
  return { entries, directoryAt: at, end: { signature: zip.readUInt32LE(end), count: zip.readUInt16LE(end + 10), directoryAt: zip.readUInt32LE(end + 16) } };
}

describe("storedZip", () => {
  it("writes each entry uncompressed with its CRC, and a central directory where the end record says", () => {
    const zip = storedZip([["word/document.xml", "<w:t>Validation code: ABC</w:t>"], ["_rels/.rels", Buffer.from([1, 2, 3])]]);
    const { entries, directoryAt, end } = unzip(zip);
    expect(entries.map((e) => [e.name, e.method])).toEqual([["word/document.xml", 0], ["_rels/.rels", 0]]);
    expect(entries[0].data.toString("utf8")).toBe("<w:t>Validation code: ABC</w:t>");
    for (const e of entries) expect(e.crc).toBe(crc32(e.data));
    expect(end).toEqual({ signature: 0x06054b50, count: 2, directoryAt });
    expect(zip.readUInt32LE(directoryAt)).toBe(0x02014b50);
  });
});

describe("reading the runtime's answers", () => {
  it("keeps the status's text when the body isn't JSON", async () => {
    expect(await readBody(new Response("<html>502 Bad Gateway</html>", { status: 502 }))).toEqual({ text: "<html>502 Bad Gateway</html>", json: null });
    expect(await readBody(Response.json({ workspace_url: "/mnt/workspace/a.png" }))).toMatchObject({ json: { workspace_url: "/mnt/workspace/a.png" } });
  });

  it("reads an fr event's content as a string or a list of parts, and anything else as nothing", () => {
    expect(contentText("done")).toBe("done");
    expect(contentText([{ text: "a" }, { type: "image" }, { text: "b" }])).toBe("ab");
    expect(contentText({ text: "not a list" })).toBe("");
    expect(contentText(undefined)).toBe("");
  });
});

describe("a verification", () => {
  const recovered = Array.from({ length: 5 }, (_, i) => ({ file: `probe${i}`, code: `CODE${i}`, read: true }));
  const clean = { mode: "cowork", run: "ok", cleanup: 204, recovered };

  it("is clean when each backend's run ended ok, read every code and was deleted (or already gone)", () => {
    expect(verified([clean, { ...clean, mode: "code", cleanup: 404 }], 5)).toBe(true);
    expect(cleanedUp({ cleanup: 404 })).toBe(true);
  });

  it("isn't when a stream ended before the run's last event, though every code arrived", () => {
    expect(verified([clean, { ...clean, mode: "code", run: undefined }], 5)).toBe(false);
  });

  it("isn't when the run failed after its text had the codes", () => {
    expect(verified([{ ...clean, run: "fail" }], 5)).toBe(false);
  });

  it("isn't when every cleanup attempt failed", () => {
    expect(verified([clean, { ...clean, mode: "code", cleanup: 503 }], 5)).toBe(false);
    expect(verified([{ ...clean, cleanup: undefined, cleanupError: "fetch failed" }], 5)).toBe(false);
  });

  it("isn't when a code wasn't read, a backend errored, or nothing ran", () => {
    expect(verified([{ ...clean, recovered: [...recovered.slice(1), { ...recovered[0], read: false }] }], 5)).toBe(false);
    expect(verified([{ ...clean, error: "Upload of probe.png: HTTP 503" }], 5)).toBe(false);
    expect(verified([], 5)).toBe(false);
  });
});
