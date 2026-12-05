import { mkdir, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { randomUUID } from "node:crypto";
import { createLogger, fetchImageBytes, getImageArtifactToken, type CapturedImage } from "@m365-copilot/core";

const log = createLogger("chat-images");

// How a picture M365 drew on a chat turn (§14) reaches the client.
//
// inline: a data URI in the markdown, so a plain chat client (no tools) shows
// it with nothing else to set up. A 1024² PNG is ~1.8 MB of base64, though,
// and an agent harness keeps every reply in its history and shows its text as
// is: pi got the whole data URI as assistant text (T3 rendered a wall of
// base64), and it reads as a response at the output ceiling.
//
// file: the bytes go to a file under `dir` and the markdown points at its
// absolute path, which is what an agent on the same machine can open, and what
// T3 Code renders. Tool turns get this.
export type ImageDelivery = { kind: "inline" } | { kind: "file"; dir: string };

/** Where tool turns' images go: M365_IMAGE_DIR, else a folder in the temp dir.
 *  Under systemd's PrivateTmp the default is invisible to other users, so a
 *  deployment that wants clients to open the files sets M365_IMAGE_DIR. */
export function chatImageDir(): string {
  return resolve(process.env.M365_IMAGE_DIR || join(tmpdir(), "m365-copilot-proxy-images"));
}

const EXTENSIONS: Record<string, string> = {
  "image/png": "png",
  "image/jpeg": "jpg",
  "image/webp": "webp",
  "image/gif": "gif",
};

export interface RenderImagesDeps {
  token?: () => Promise<string | null>;
  fetchBytes?: (url: string, token: string) => Promise<{ data: Buffer; contentType: string }>;
  now?: () => Date;
}

/** Markdown for the images M365 drew on a chat turn. The artifact URL 401s
 *  without the designerappservice token, so the proxy fetches the bytes itself;
 *  if that fails the raw URL goes out, so the reply is never silently empty. */
export async function renderImagesMarkdown(
  images: CapturedImage[],
  delivery: ImageDelivery,
  { token = getImageArtifactToken, fetchBytes = fetchImageBytes, now = () => new Date() }: RenderImagesDeps = {},
): Promise<string> {
  if (images.length === 0) return "";
  let artifactToken: string | null = null;
  try { artifactToken = await token(); } catch (e: any) { log.info(`image token failed: ${e.message}`); }
  const parts: string[] = [];
  for (const img of images) {
    const url = img.referenceUrls[0];
    if (!url) continue;
    if (artifactToken) {
      try {
        const { data, contentType } = await fetchBytes(url, artifactToken);
        parts.push(`![generated image](${await deliver(data, contentType, delivery, now())})`);
        continue;
      } catch (e: any) { log.info(`image delivery failed: ${e.message}`); }
    }
    parts.push(`![generated image](${url})`);
  }
  return parts.join("\n\n");
}

async function deliver(data: Buffer, contentType: string, delivery: ImageDelivery, at: Date): Promise<string> {
  switch (delivery.kind) {
    case "inline":
      return `data:${contentType};base64,${data.toString("base64")}`;
    case "file": {
      const ext = EXTENSIONS[contentType.split(";")[0].trim().toLowerCase()] ?? "png";
      const stamp = at.toISOString().replace(/[:.]/g, "-");
      const file = join(delivery.dir, `m365-image-${stamp}-${randomUUID().slice(0, 8)}.${ext}`);
      await mkdir(delivery.dir, { recursive: true });
      await writeFile(file, data);
      log.info(`Saved a chat-turn image to ${file} (${data.length} bytes)`);
      return file;
    }
  }
}

const DATA_URI_IMAGE = /!\[[^\]]*\]\(data:[^)]*\)/g;

/** The text an output-length check should measure: inline images are bytes the
 *  model never wrote, so they say nothing about M365's output ceiling. */
export function withoutInlineImages(text: string): string {
  return text.replace(DATA_URI_IMAGE, "");
}
