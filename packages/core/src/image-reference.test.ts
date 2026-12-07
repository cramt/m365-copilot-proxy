import { describe, it, expect, vi, beforeEach } from "vitest";

// generateImage end to end with the network cut at its seams: what goes to
// UploadFile and what the image turn's message carries.
const calls = vi.hoisted(() => ({
  uploads: [] as { conversationId: string; url: string }[],
  sessions: [] as { conversationId?: string }[],
  chats: [] as { images?: unknown[]; generateImages?: boolean }[],
  replyText: "",
  uploadFails: false,
}));

vi.mock("./auth.js", () => ({ getToken: async () => "tok", getImageArtifactToken: async () => "art" }));
vi.mock("./turn-budget.js", () => ({ awaitTurnBudget: async () => ({ waitedMs: 0 }) }));
vi.mock("./image-input.js", () => ({
  uploadImage: async (_token: string, conversationId: string, url: string) => {
    if (calls.uploadFails) throw new Error("UploadFile 403: nope");
    calls.uploads.push({ conversationId, url });
    return { id: `doc-${calls.uploads.length}`, messageAnnotationType: "ImageFile" };
  },
}));
vi.mock("./session.js", () => ({
  CopilotSession: class {
    constructor(opts?: { conversationId?: string }) { calls.sessions.push({ ...opts }); }
    async chat(_t: string, _p: string, _m: string, _s: unknown, opts: { images?: unknown[]; generateImages?: boolean }) {
      calls.chats.push(opts);
      return { images: [], fullText: calls.replyText, async *[Symbol.asyncIterator]() {} };
    }
  },
}));

const { generateImage, ImageGenerationError } = await import("./image.js");

beforeEach(() => {
  calls.uploads = []; calls.sessions = []; calls.chats = []; calls.replyText = ""; calls.uploadFails = false;
});

describe("generateImage with reference images", () => {
  it("uploads each reference to the turn's own conversation and attaches it", async () => {
    await generateImage("draw it", { referenceImages: ["data:image/png;base64,A", "data:image/png;base64,B"] });
    expect(calls.uploads.map((u) => u.url)).toEqual(["data:image/png;base64,A", "data:image/png;base64,B"]);
    const cid = calls.sessions[0].conversationId;
    expect(cid).toBeTruthy();
    expect(calls.uploads.every((u) => u.conversationId === cid)).toBe(true);
    expect(calls.chats[0]).toMatchObject({ generateImages: true, images: [{ id: "doc-1" }, { id: "doc-2" }] });
  });

  it("attaches nothing without references", async () => {
    await generateImage("draw it");
    expect(calls.uploads).toEqual([]);
    expect(calls.chats[0].images).toEqual([]);
  });

  it("throws on a failed upload instead of drawing without the reference", async () => {
    calls.uploadFails = true;
    await expect(generateImage("draw it", { referenceImages: ["data:image/png;base64,A"] })).rejects.toThrow("UploadFile 403");
    expect(calls.chats).toEqual([]);
  });

  it("reports the spent daily quota as quota_exceeded", async () => {
    calls.replyText = "Sorry, I can’t generate any more images today. Try again tomorrow, or ask me to find similar images on the web instead.";
    const err = await generateImage("draw it", { referenceImages: ["data:image/png;base64,A"] }).catch((e) => e);
    expect(err).toBeInstanceOf(ImageGenerationError);
    expect(err.reason).toBe("quota_exceeded");
  });
});
