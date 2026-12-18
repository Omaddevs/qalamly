// Files attached to a chat message. Images and PDFs go to the AI as they are (images are
// scaled down when large); Word, Excel, PowerPoint and text files are read here into text,
// so only their words travel. Nothing is sent to be stored: files live in the conversation, which
// is kept only on this device (services/history).

import { officePartWanted, officeXmlToText } from "./officeText";

export { wordXmlToText } from "./officeText";

export type Attachment =
  | { kind: "image"; name: string; mediaType: "image/png" | "image/jpeg" | "image/gif" | "image/webp"; data: string }
  | { kind: "pdf"; name: string; data: string }
  | { kind: "text"; name: string; text: string };

export class AttachmentError extends Error {
  constructor(public readonly code: "unsupported" | "tooLarge" | "empty" | "unreadable", public readonly fileName: string) {
    super(code);
    this.name = "AttachmentError";
  }
}

/** Matches the server (backend/src/ai/routes.ts). */
export const MAX_ATTACHMENTS = 10;
export const MAX_FILE_BYTES = 20 * 1024 * 1024;
export const MAX_DATA_CHARS = 30_000_000;
const MAX_TEXT_CHARS = 120_000;
/** Longest image side sent to the AI; larger photos are scaled down. */
const MAX_IMAGE_SIDE = 2000;
const MAX_IMAGE_BYTES = 3.5 * 1024 * 1024;

/** What the file picker offers. */
export const ACCEPT = [
  "image/png", "image/jpeg", "image/gif", "image/webp", "application/pdf",
  ".docx", ".xlsx", ".pptx", ".txt", ".md", ".csv", ".json", ".xml", ".html", ".htm", ".rtf",
].join(",");

const IMAGE_TYPES = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp" } as const;
const TEXT_EXT = new Set(["txt", "md", "csv", "json", "xml", "html", "htm", "rtf", "log", "tsv"]);

const extOf = (name: string) => name.toLowerCase().split(".").pop() ?? "";

export function toBase64(bytes: Uint8Array): string {
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

// ── ZIP (Office files are ZIP packages) ───────────────────────────────────────
/** The named entries of a ZIP archive, decompressed. Missing entries are left out. */
export async function unzip(bytes: Uint8Array, wanted: (name: string) => boolean): Promise<Map<string, Uint8Array>> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65_557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("not a zip");
  const count = view.getUint16(eocd + 10, true);
  let at = view.getUint32(eocd + 16, true);
  const dec = new TextDecoder();
  const out = new Map<string, Uint8Array>();
  for (let n = 0; n < count; n++) {
    if (view.getUint32(at, true) !== 0x02014b50) throw new Error("bad zip");
    const method = view.getUint16(at + 10, true);
    const size = view.getUint32(at + 20, true);
    const nameLen = view.getUint16(at + 28, true);
    const extraLen = view.getUint16(at + 30, true);
    const commentLen = view.getUint16(at + 32, true);
    const local = view.getUint32(at + 42, true);
    const name = dec.decode(bytes.subarray(at + 46, at + 46 + nameLen));
    at += 46 + nameLen + extraLen + commentLen;
    if (!wanted(name)) continue;
    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    const raw = bytes.subarray(start, start + size);
    if (method === 0) out.set(name, raw);
    else if (method === 8) out.set(name, await inflate(raw));
  }
  return out;
}

async function inflate(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as BlobPart]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** Text of a .docx, .xlsx or .pptx package (the XML reading is shared with the Office 2016/2019 pane). */
export async function officeToText(bytes: Uint8Array, ext: string): Promise<string> {
  const dec = new TextDecoder();
  const raw = await unzip(bytes, (n) => officePartWanted(ext, n));
  const parts: Record<string, string> = {};
  for (const [name, data] of raw) parts[name] = dec.decode(data);
  return officeXmlToText(parts, ext);
}

// ── Images ───────────────────────────────────────────────────────────────────
async function scaledImage(file: File): Promise<{ mediaType: "image/jpeg" | "image/png"; bytes: Uint8Array } | null> {
  if (typeof createImageBitmap !== "function" || typeof document === "undefined") return null;
  const bmp = await createImageBitmap(file);
  const scale = Math.min(1, MAX_IMAGE_SIDE / Math.max(bmp.width, bmp.height));
  const canvas = document.createElement("canvas");
  canvas.width = Math.round(bmp.width * scale);
  canvas.height = Math.round(bmp.height * scale);
  const ctx = canvas.getContext("2d");
  if (!ctx) return null;
  ctx.fillStyle = "#fff"; // JPEG has no transparency
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(bmp, 0, 0, canvas.width, canvas.height);
  bmp.close();
  const blob = await new Promise<Blob | null>((res) => canvas.toBlob(res, "image/jpeg", 0.86));
  return blob ? { mediaType: "image/jpeg", bytes: new Uint8Array(await blob.arrayBuffer()) } : null;
}

const fileBytes = async (file: File) => new Uint8Array(await file.arrayBuffer());

/** Read a picked file into an attachment, or throw AttachmentError. */
export async function readAttachment(file: File): Promise<Attachment> {
  const ext = extOf(file.name);
  const name = file.name.slice(0, 200) || "file";
  if (file.size === 0) throw new AttachmentError("empty", name);
  if (file.size > MAX_FILE_BYTES) throw new AttachmentError("tooLarge", name);
  try {
    const imageType: string | undefined = (IMAGE_TYPES as Record<string, string>)[ext];
    if (imageType || file.type.startsWith("image/")) {
      const mediaType = (imageType ?? file.type) as (Attachment & { kind: "image" })["mediaType"];
      if (!(Object.values(IMAGE_TYPES) as string[]).includes(mediaType)) throw new AttachmentError("unsupported", name);
      const big = file.size > MAX_IMAGE_BYTES;
      const scaled = big || mediaType !== "image/gif" ? await scaledImage(file).catch(() => null) : null;
      // Keep small images as they are; scale large ones (and anything the browser can redraw smaller).
      if (scaled && (big || scaled.bytes.length < file.size)) return { kind: "image", name, mediaType: scaled.mediaType, data: toBase64(scaled.bytes) };
      if (big) throw new AttachmentError("tooLarge", name);
      return { kind: "image", name, mediaType, data: toBase64(await fileBytes(file)) };
    }
    if (ext === "pdf" || file.type === "application/pdf") return { kind: "pdf", name, data: toBase64(await fileBytes(file)) };
    let text: string;
    if (ext === "docx" || ext === "xlsx" || ext === "pptx") text = await officeToText(await fileBytes(file), ext);
    else if (TEXT_EXT.has(ext) || file.type.startsWith("text/")) text = await file.text();
    else throw new AttachmentError("unsupported", name);
    text = text.trim();
    if (!text) throw new AttachmentError("empty", name);
    return { kind: "text", name, text: text.slice(0, MAX_TEXT_CHARS) };
  } catch (err) {
    if (err instanceof AttachmentError) throw err;
    throw new AttachmentError("unreadable", name);
  }
}

export const dataSize = (list: readonly Attachment[]) => list.reduce((n, a) => n + ("data" in a ? a.data.length : 0), 0);
