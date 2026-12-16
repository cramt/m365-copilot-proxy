// Discover attachment routes; --verify spends two sequential runtime turns on synthetic files.
// Usage: node scripts/runtime-attachments-probe.mjs [--verify] [--model=<runtime id>] [--out=<file.json>]
// (on Windows, M365_AUTH_MODE=wam signs in through the Windows account broker instead).
import { createRequire } from "node:module";
import { randomUUID } from "node:crypto";
import { existsSync, realpathSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { crc32 } from "node:zlib";

/** The run's own charge (`cq`) can land just after its `rl` (hypotheses F132, aether.ts COST_GRACE_MS). */
const COST_GRACE_MS = 1_500;
const WINDOWS_CHROME = "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";

/** A ZIP archive of uncompressed (stored) entries, which .docx and .xlsx readers accept. */
export function storedZip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const [name, content] of entries) {
    const nameBytes = Buffer.from(name, "utf8");
    const data = Buffer.isBuffer(content) ? content : Buffer.from(content, "utf8");
    const crc = crc32(data);
    // Version 2.0, UTF-8 names (flag bit 11), stored, 1980-01-01 00:00.
    const fields = (header) => {
      header.writeUInt16LE(0x0800, 0);
      header.writeUInt16LE(0, 2);
      header.writeUInt16LE(0, 4);
      header.writeUInt16LE(0x21, 6);
      header.writeUInt32LE(crc, 8);
      header.writeUInt32LE(data.length, 12);
      header.writeUInt32LE(data.length, 16);
      header.writeUInt16LE(nameBytes.length, 20);
      header.writeUInt16LE(0, 22);
      return header;
    };
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    fields(local.subarray(6));
    locals.push(local, nameBytes, data);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    fields(central.subarray(8));
    central.writeUInt32LE(offset, 42);
    centrals.push(central, nameBytes);
    offset += local.length + nameBytes.length + data.length;
  }
  const directory = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}

/** A response's text and, when it is JSON, its value: an error page doesn't hide the status. */
export async function readBody(res) {
  const text = await res.text();
  try {
    return { text, json: JSON.parse(text) };
  } catch {
    return { text, json: null };
  }
}

/** The text of an `fr` event's content: a string, or a list of parts with `text`. */
export function contentText(content) {
  if (typeof content === "string") return content;
  return Array.isArray(content) ? content.map((c) => (typeof c?.text === "string" ? c.text : "")).join("") : "";
}

/** Whether a conversation's DELETE succeeded: a 2xx, or 404 for one already gone. */
export function cleanedUp(result) {
  return (result.cleanup >= 200 && result.cleanup < 300) || result.cleanup === 404;
}

/** A clean verification: every backend's run ended `ok`, read every code and was deleted. */
export function verified(results, fileCount) {
  return results.length > 0 && results.every((r) =>
    !r.error && r.run === "ok" && cleanedUp(r) && r.recovered.length === fileCount && r.recovered.every((f) => f.read));
}

/** The .docx and .xlsx fixtures: a paragraph and a cell, each with its code. */
export function officeFixtures(wordCode, excelCode) {
  const docx = storedZip([
    ["[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ["_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ["word/document.xml", `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Validation code: ${wordCode}</w:t></w:r></w:p></w:body></w:document>`],
  ]);
  const xlsx = storedZip([
    ["[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
    ["_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ["xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Probe" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ["xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'],
    ["xl/worksheets/sheet1.xml", `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Validation code: ${excelCode}</t></is></c></row></sheetData></worksheet>`],
  ]);
  return { docx, xlsx };
}

async function fixtures() {
  const require = createRequire(new URL("../packages/core/package.json", import.meta.url));
  const { chromium } = require("playwright");
  const codes = Array.from({ length: 5 }, () => randomUUID().slice(0, 8).toUpperCase());
  // Playwright's own browser unless CHROMIUM_PATH names one (or, on Windows, Chrome is installed).
  const executablePath = process.env.CHROMIUM_PATH || (process.platform === "win32" && existsSync(WINDOWS_CHROME) ? WINDOWS_CHROME : undefined);
  const browser = await chromium.launch({ executablePath, headless: true });
  let png, pdf;
  try {
    const page = await browser.newPage({ viewport: { width: 600, height: 180 } });
    await page.setContent(`<body style="background:white;color:black;font:40px monospace">Validation code: ${codes[0]}</body>`);
    png = await page.screenshot();
    await page.setContent(`<body>Validation code: ${codes[2]}</body>`);
    pdf = await page.pdf();
  } finally {
    await browser.close();
  }
  const { docx, xlsx } = officeFixtures(codes[3], codes[4]);
  const values = [
    ["probe.png", "image/png", png],
    ["probe.txt", "text/plain", Buffer.from(`Validation code: ${codes[1]}`)],
    ["probe.pdf", "application/pdf", pdf],
    ["probe.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", docx],
    ["probe.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xlsx],
  ];
  return values.map(([name, type, bytes], i) => ({ name, type, bytes, code: codes[i] }));
}

async function verify(endpoint, auth, claims, containerConfig, sseEvents) {
  const files = await fixtures();
  const model = process.argv.find((a) => a.startsWith("--model="))?.slice(8) ?? "gpt-6.2-sol-substrate";
  const results = [];
  for (const mode of ["cowork", "code"]) {
    if (results.length) await new Promise((resolve) => setTimeout(resolve, 30_000));
    const key = `${mode === "code" ? "code-" : ""}${randomUUID()}`;
    const conversationId = mode === "code" ? key : `${claims.tid}:${claims.oid}:${key}`;
    const headers = {
      ...auth,
      "x-conversation-id": conversationId,
      "x-container-config": containerConfig(mode, model, "medium"),
      ...(mode === "code" ? { "x-container-type": "copilot" } : {}),
    };
    const result = { mode, model, session: key, uploads: [], answer: "", credits: 0, recovered: [] };
    try {
      const prewarm = await fetch(`${endpoint}/v1/prewarm`, {
        method: "POST", headers: { ...headers, "content-type": "application/json" },
        body: "{}", signal: AbortSignal.timeout(120_000),
      });
      console.log(JSON.stringify({ mode, prewarm: prewarm.status }));
      const attachments = [];
      for (const file of files) {
        const form = new FormData();
        form.append("file", new Blob([file.bytes], { type: file.type }), file.name);
        const upload = await fetch(`${endpoint}/v1/conversations/${encodeURIComponent(conversationId)}/files?conflict=error`, {
          method: "POST", headers, body: form, signal: AbortSignal.timeout(120_000),
        });
        result.uploads.push({ file: file.name, status: upload.status, bytes: file.bytes.length });
        const { text, json } = await readBody(upload);
        console.log(JSON.stringify({ mode, upload: result.uploads.at(-1) }));
        if (!upload.ok || typeof json?.workspace_url !== "string") throw new Error(`Upload of ${file.name}: HTTP ${upload.status} ${text.slice(0, 300)}`);
        attachments.push({ type: "attachment", workspaceUrl: json.workspace_url });
      }
      const messageId = randomUUID();
      const message = await fetch(`${endpoint}/v1/messages`, {
        method: "POST", headers: { ...headers, "content-type": "application/json" },
        body: JSON.stringify({
          content: [{ type: "text", text: "Read each attached file. Return each filename and the validation code shown in its content. Codes are not in the filenames. Do not guess any unreadable code." }, ...attachments],
          conversationId, messageId, queue: true, role: "user",
        }), signal: AbortSignal.timeout(120_000),
      });
      const accepted = await readBody(message);
      if (!message.ok || !accepted.json?.id) throw new Error(`Message: HTTP ${message.status} ${accepted.text.slice(0, 300)}`);
      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), 180_000);
      let grace;
      try {
        const stream = await fetch(`${endpoint}/v1/subscribe`, {
          headers: { ...headers, accept: "text/event-stream", "last-event-id": accepted.json.id },
          signal: controller.signal,
        });
        if (!stream.ok || !stream.body) throw new Error(`Subscribe HTTP ${stream.status}`);
        let started = false;
        for await (const event of sseEvents(stream.body)) {
          let data;
          try { data = JSON.parse(event.data); } catch { continue; }
          if (event.event === "rl" && data.mid === messageId && data.st === "started") started = true;
          if (event.event === "cq") result.credits += Number(data.d) || 0;
          if (started && event.event === "dx" && typeof data.t === "string") result.answer += data.t;
          if (started && event.event === "fr") result.answer += `\n${contentText(data.content)}`;
          if (event.event === "rl" && data.mid === messageId && data.st !== "started" && result.run === undefined) {
            result.run = data.st;
            result.toolCalls = data.tc;
            grace = setTimeout(() => controller.abort(), COST_GRACE_MS);
          }
        }
      } catch (error) {
        // The grace's abort ends a stream that kept going after the run's `rl`.
        if (result.run === undefined || !controller.signal.aborted) throw error;
      } finally {
        clearTimeout(grace);
        clearTimeout(timeout);
        controller.abort();
      }
      result.recovered = files.map((file) => ({ file: file.name, code: file.code, read: result.answer.includes(file.code) }));
    } catch (error) {
      result.error = error.message;
    } finally {
      for (let attempt = 0; attempt < 3; attempt++) {
        try {
          const cleanup = await fetch(`${endpoint}/v1/conversations/${encodeURIComponent(key)}`, {
            method: "DELETE",
            headers: { ...auth, ...(mode === "code" ? { "x-container-type": "copilot" } : {}) },
            signal: AbortSignal.timeout(30_000),
          });
          result.cleanup = cleanup.status;
          if (cleanedUp(result)) break;
        } catch (error) {
          result.cleanupError = error.message;
        }
        if (attempt < 2) await new Promise((resolve) => setTimeout(resolve, 5_000));
      }
    }
    results.push(result);
    console.log(JSON.stringify(result));
  }
  const out = process.argv.find((a) => a.startsWith("--out="))?.slice(6);
  if (out) writeFileSync(out, `${JSON.stringify(results, null, 2)}\n`);
  return verified(results, files.length);
}

async function main() {
  const { getTokenForScope, AETHER_SCOPE, containerConfig, sseEvents } = await import("../packages/core/dist/index.mjs");
  const token = await getTokenForScope([AETHER_SCOPE]);
  if (!token) throw new Error("No runtime token");
  const claims = JSON.parse(Buffer.from(token.split(".")[1], "base64url").toString("utf8"));
  const headers = {
    authorization: `Bearer ${token}`,
    "x-tenant-id": claims.tid,
    "x-user-id": claims.oid,
    "x-cowork-host-type": "officeweb:web",
  };
  const routing = await fetch("https://cowork.us-ia888.gateway.prod.island.powerapps.com/v1/routing", {
    headers,
    signal: AbortSignal.timeout(30_000),
  });
  if (!routing.ok) throw new Error(`Routing HTTP ${routing.status}`);
  const { endpoint } = await routing.json();
  if (process.argv.includes("--verify")) return (await verify(endpoint, headers, claims, containerConfig, sseEvents)) ? 0 : 1;
  for (const path of ["/openapi.json", "/v1/openapi.json", "/v1/files"]) {
    const res = await fetch(`${endpoint}${path}`, { headers, signal: AbortSignal.timeout(30_000) });
    console.log(JSON.stringify({ path, status: res.status, contentType: res.headers.get("content-type") }));
    if (!res.ok && path === "/v1/files") {
      const { text, json } = await readBody(res);
      console.log(JSON.stringify({ error: json ?? text.slice(0, 300) }));
    }
    if (!res.ok || !path.includes("openapi")) continue;
    const schema = await res.json();
    for (const [route, operations] of Object.entries(schema.paths ?? {})) {
      if (/files|upload|messages|attachment/i.test(route)) console.log(JSON.stringify({ route, operations }));
    }
    for (const [name, value] of Object.entries(schema.components?.schemas ?? {})) {
      if (/file|image|attachment|content|message/i.test(name)) console.log(JSON.stringify({ schema: name, value }));
    }
  }
  return 0;
}

/** Whether Node runs this file as its main script, also when started through a symlink. */
function runAsMain() {
  if (!process.argv[1]) return false;
  try {
    return realpathSync(process.argv[1]) === fileURLToPath(import.meta.url);
  } catch {
    return false;
  }
}

if (runAsMain()) {
  try {
    process.exitCode = await main();
  } catch (error) {
    console.error(error?.message ?? error);
    process.exitCode = 1;
  }
}
