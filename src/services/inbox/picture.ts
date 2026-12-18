// A picture for a support message (usually a screenshot): read in the browser, made smaller when
// it is large, and sent as base64. Works for the add-in and the admin panel alike.

export const IMAGE_MAX_MB = 5;
/** The longest side kept; a bigger picture is scaled down. */
const MAX_SIDE = 2200;
/** A file this small with a size within MAX_SIDE goes as it is (screenshots stay sharp PNGs). */
const KEEP_BYTES = 1.5 * 1024 * 1024;
const SENDABLE = /^image\/(png|jpeg|webp|gif)$/;

export interface Picture {
  /** Base64, without the data: prefix. */
  data: string;
  w: number;
  h: number;
  size: number;
  /** An object URL for the preview; revoke it when done. */
  url: string;
}

export type PictureError = "type" | "big";

export class PictureProblem extends Error {
  constructor(public readonly kind: PictureError) {
    super(kind);
  }
}

/** The first picture among the files of a paste or a drop, if any. */
export function pictureIn(files: FileList | File[] | null | undefined): File | null {
  const list = files ?? [];
  for (let i = 0; i < list.length; i++) {
    const f = list[i];
    if (f && f.type.indexOf("image/") === 0) return f;
  }
  return null;
}

function loadImage(blob: Blob): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new PictureProblem("type"));
    };
    img.src = url;
  });
}

function toBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onerror = () => reject(r.error ?? new Error("read failed"));
    r.onload = () => resolve(String(r.result).replace(/^data:[^,]*,/, ""));
    r.readAsDataURL(blob);
  });
}

function dataUrlBlob(url: string): Blob {
  const raw = atob(url.slice(url.indexOf(",") + 1));
  const bytes = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
  return new Blob([bytes], { type: "image/jpeg" });
}

/** Read a picture; throws PictureProblem("type") when the browser cannot show it, ("big") when too large. */
export async function preparePicture(file: Blob): Promise<Picture> {
  const img = await loadImage(file);
  const w0 = img.naturalWidth;
  const h0 = img.naturalHeight;
  URL.revokeObjectURL(img.src);
  if (!w0 || !h0) throw new PictureProblem("type");

  let out: Blob = file;
  let w = w0;
  let h = h0;
  const keep = SENDABLE.test(file.type) && Math.max(w0, h0) <= MAX_SIDE && (file.size <= KEEP_BYTES || file.type === "image/gif");
  if (!keep) {
    const k = Math.min(1, MAX_SIDE / Math.max(w0, h0));
    w = Math.round(w0 * k);
    h = Math.round(h0 * k);
    const canvas = document.createElement("canvas");
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new PictureProblem("type");
    ctx.fillStyle = "#fff"; // a transparent PNG would turn black as JPEG
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);
    // Internet Explorer 11 (Office 2016/2019) has no toBlob.
    const blob = typeof canvas.toBlob === "function"
      ? await new Promise<Blob | null>((res) => canvas.toBlob(res, "image/jpeg", 0.88))
      : dataUrlBlob(canvas.toDataURL("image/jpeg", 0.88));
    if (!blob) throw new PictureProblem("type");
    out = blob;
  }
  if (out.size > IMAGE_MAX_MB * 1024 * 1024) throw new PictureProblem("big");
  return { data: await toBase64(out), w, h, size: out.size, url: URL.createObjectURL(out) };
}

/** 1536000 → "1.5 MB", 84000 → "82 KB". */
export const formatBytes = (n: number) => (n >= 1024 * 1024 ? `${(n / 1024 / 1024).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);
