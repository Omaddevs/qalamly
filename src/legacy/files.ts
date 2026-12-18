// Reading a picked file for the AI, in the Office 2016/2019 pane: what src/modules/chat/attachments.ts
// readAttachment does in the main app, for IE11 (no File.arrayBuffer, DecompressionStream,
// TextDecoder or createImageBitmap). Pictures are scaled down like there; Word, Excel and PowerPoint
// files are unzipped here and read by the same module (src/modules/chat/officeText.ts).

import { officePartWanted, officeXmlToText } from "../modules/chat/officeText";

export type Attachment =
  | { kind: "image"; name: string; mediaType: "image/png" | "image/jpeg" | "image/gif" | "image/webp"; data: string }
  | { kind: "pdf"; name: string; data: string }
  | { kind: "text"; name: string; text: string };
export type FileError = "unsupported" | "tooLarge" | "empty" | "unreadable";

/** Same limits as the main app (and the server). */
export const MAX_FILE_BYTES = 20 * 1024 * 1024;
export const MAX_ATTACHMENTS = 10;
export const MAX_DATA_CHARS = 30000000;
const MAX_TEXT_CHARS = 120000;
const MAX_IMAGE_SIDE = 2000;
const MAX_IMAGE_BYTES = 3.5 * 1024 * 1024;
export const ACCEPT = "image/png,image/jpeg,image/gif,image/webp,application/pdf,.docx,.xlsx,.pptx,.txt,.md,.csv,.json,.xml,.html,.htm,.rtf";
const IMAGE_TYPES: Record<string, "image/png" | "image/jpeg" | "image/gif" | "image/webp"> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp" };
const TEXT_EXT = /^(txt|md|csv|json|xml|html|htm|rtf|log|tsv)$/;

// ── UTF-8 ────────────────────────────────────────────────────────────────────
export function utf8(bytes: Uint8Array): string {
  let out = "";
  let i = 0;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) i = 3;
  const chunk: number[] = [];
  const flush = () => {
    out += String.fromCharCode.apply(null, chunk);
    chunk.length = 0;
  };
  while (i < bytes.length) {
    const b = bytes[i++] as number;
    let cp = b;
    if (b >= 0xf0) cp = ((b & 7) << 18) | (((bytes[i++] as number) & 63) << 12) | (((bytes[i++] as number) & 63) << 6) | ((bytes[i++] as number) & 63);
    else if (b >= 0xe0) cp = ((b & 15) << 12) | (((bytes[i++] as number) & 63) << 6) | ((bytes[i++] as number) & 63);
    else if (b >= 0xc0) cp = ((b & 31) << 6) | ((bytes[i++] as number) & 63);
    if (cp > 0xffff) {
      cp -= 0x10000;
      chunk.push(0xd800 + (cp >> 10), 0xdc00 + (cp & 0x3ff));
    } else chunk.push(cp);
    if (chunk.length > 8000) flush();
  }
  flush();
  return out;
}

// ── inflate (RFC 1951), for the ZIP parts of Office files ────────────────────
const LEN_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const LEN_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const DIST_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const DIST_EXTRA = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

interface Huff { counts: number[]; symbols: number[] }
function huff(lengths: number[], start: number, n: number): Huff {
  const counts: number[] = [];
  for (let i = 0; i < 16; i++) counts.push(0);
  for (let i = 0; i < n; i++) counts[lengths[start + i] as number] = (counts[lengths[start + i] as number] as number) + 1;
  counts[0] = 0;
  const offs: number[] = [0, 0];
  for (let i = 1; i < 16; i++) offs[i + 1] = (offs[i] as number) + (counts[i] as number);
  const symbols: number[] = [];
  for (let i = 0; i < n; i++) {
    const l = lengths[start + i] as number;
    if (l) symbols[(offs[l] as number)++] = i;
  }
  return { counts, symbols };
}

export function inflate(src: Uint8Array): Uint8Array {
  let pos = 0;
  let bit = 0;
  let bitCount = 0;
  let out = new Uint8Array(Math.max(1024, src.length * 4));
  let len = 0;
  const grow = (need: number) => {
    if (len + need <= out.length) return;
    let size = out.length * 2;
    while (size < len + need) size *= 2;
    const next = new Uint8Array(size);
    next.set(out.subarray(0, len));
    out = next;
  };
  const bits = (n: number): number => {
    while (bitCount < n) {
      if (pos >= src.length) throw new Error("inflate: end of data");
      bit |= (src[pos++] as number) << bitCount;
      bitCount += 8;
    }
    const v = bit & ((1 << n) - 1);
    bit >>>= n;
    bitCount -= n;
    return v;
  };
  const decode = (h: Huff): number => {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let l = 1; l < 16; l++) {
      code |= bits(1);
      const count = h.counts[l] as number;
      if (code - count < first) return h.symbols[index + (code - first)] as number;
      index += count;
      first += count;
      first <<= 1;
      code <<= 1;
    }
    throw new Error("inflate: bad code");
  };
  const block = (lit: Huff, dist: Huff) => {
    for (;;) {
      let sym = decode(lit);
      if (sym < 256) {
        grow(1);
        out[len++] = sym;
      } else if (sym === 256) return;
      else {
        sym -= 257;
        const n = (LEN_BASE[sym] as number) + bits(LEN_EXTRA[sym] as number);
        const ds = decode(dist);
        const d = (DIST_BASE[ds] as number) + bits(DIST_EXTRA[ds] as number);
        if (d > len) throw new Error("inflate: bad distance");
        grow(n);
        for (let i = 0; i < n; i++, len++) out[len] = out[len - d] as number;
      }
    }
  };
  // The fixed codes.
  const fixedLens: number[] = [];
  for (let i = 0; i < 288; i++) fixedLens.push(i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8);
  const fixedLit = huff(fixedLens, 0, 288);
  const fixedDistLens: number[] = [];
  for (let i = 0; i < 30; i++) fixedDistLens.push(5);
  const fixedDist = huff(fixedDistLens, 0, 30);

  let last = 0;
  while (!last) {
    last = bits(1);
    const type = bits(2);
    if (type === 0) {
      bit = 0;
      bitCount = 0;
      const n = (src[pos] as number) | ((src[pos + 1] as number) << 8);
      pos += 4;
      grow(n);
      out.set(src.subarray(pos, pos + n), len);
      len += n;
      pos += n;
    } else if (type === 1) block(fixedLit, fixedDist);
    else if (type === 2) {
      const hlit = bits(5) + 257;
      const hdist = bits(5) + 1;
      const hclen = bits(4) + 4;
      const cl: number[] = [];
      for (let i = 0; i < 19; i++) cl.push(0);
      for (let i = 0; i < hclen; i++) cl[CL_ORDER[i] as number] = bits(3);
      const clh = huff(cl, 0, 19);
      const lens: number[] = [];
      while (lens.length < hlit + hdist) {
        const sym = decode(clh);
        if (sym < 16) lens.push(sym);
        else {
          let rep = 0;
          let val = 0;
          if (sym === 16) {
            val = lens[lens.length - 1] as number;
            rep = 3 + bits(2);
          } else if (sym === 17) rep = 3 + bits(3);
          else rep = 11 + bits(7);
          for (let i = 0; i < rep; i++) lens.push(val);
        }
      }
      block(huff(lens, 0, hlit), huff(lens, hlit, hdist));
    } else throw new Error("inflate: bad block");
  }
  return out.subarray(0, len);
}

/** The wanted entries of a ZIP archive, decompressed (stored or deflated). */
export function unzip(bytes: Uint8Array, wanted: (name: string) => boolean): Record<string, Uint8Array> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("not a zip");
  const count = view.getUint16(eocd + 10, true);
  let at = view.getUint32(eocd + 16, true);
  const out: Record<string, Uint8Array> = {};
  for (let n = 0; n < count; n++) {
    if (view.getUint32(at, true) !== 0x02014b50) throw new Error("bad zip");
    const method = view.getUint16(at + 10, true);
    const size = view.getUint32(at + 20, true);
    const nameLen = view.getUint16(at + 28, true);
    const extraLen = view.getUint16(at + 30, true);
    const commentLen = view.getUint16(at + 32, true);
    const local = view.getUint32(at + 42, true);
    const name = utf8(bytes.subarray(at + 46, at + 46 + nameLen));
    at += 46 + nameLen + extraLen + commentLen;
    if (!wanted(name)) continue;
    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    const raw = bytes.subarray(start, start + size);
    if (method === 0) out[name] = raw;
    else if (method === 8) out[name] = inflate(raw);
  }
  return out;
}

// ── reading a picked file ────────────────────────────────────────────────────
/** A large picture redrawn as JPEG with its longest side at most 2000px; null when it can't be. */
function scaled(dataUrl: string, done: (data: string | null) => void) {
  const img = new Image();
  img.onload = () => {
    try {
      const scale = Math.min(1, MAX_IMAGE_SIDE / Math.max(img.width, img.height));
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(img.width * scale);
      canvas.height = Math.round(img.height * scale);
      const ctx = canvas.getContext("2d");
      if (!ctx) return done(null);
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      const url = canvas.toDataURL("image/jpeg", 0.86);
      done(url.slice(url.indexOf(",") + 1));
    } catch (e) {
      done(null);
    }
  };
  img.onerror = () => done(null);
  img.src = dataUrl;
}

/** Read a picked file into an attachment, as the main app does. */
export function readFile(file: File, done: (err: FileError | null, att?: Attachment) => void) {
  const ext = (file.name.split(".").pop() || "").toLowerCase();
  const name = file.name.slice(0, 200) || "file";
  if (file.size === 0) return done("empty");
  if (file.size > MAX_FILE_BYTES) return done("tooLarge");
  const reader = new FileReader();
  reader.onerror = () => done("unreadable");
  const mediaType = IMAGE_TYPES[ext];
  if (mediaType) {
    reader.onload = () => {
      const url = String(reader.result || "");
      const raw = url.slice(url.indexOf(",") + 1);
      const big = file.size > MAX_IMAGE_BYTES;
      if (!big && mediaType === "image/gif") return done(null, { kind: "image", name, mediaType, data: raw });
      scaled(url, (data) => {
        if (data && (big || data.length < raw.length)) return done(null, { kind: "image", name, mediaType: "image/jpeg", data });
        if (big) return done("tooLarge");
        done(null, { kind: "image", name, mediaType, data: raw });
      });
    };
    return reader.readAsDataURL(file);
  }
  if (ext === "pdf") {
    reader.onload = () => {
      const url = String(reader.result || "");
      done(null, { kind: "pdf", name, data: url.slice(url.indexOf(",") + 1) });
    };
    return reader.readAsDataURL(file);
  }
  const text = (t: string) => {
    const s = t.replace(/^\s+|\s+$/g, "");
    if (!s) return done("empty");
    done(null, { kind: "text", name, text: s.slice(0, MAX_TEXT_CHARS) });
  };
  if (ext === "docx" || ext === "xlsx" || ext === "pptx") {
    reader.onload = () => {
      try {
        const raw = unzip(new Uint8Array(reader.result as ArrayBuffer), (n) => officePartWanted(ext, n));
        const parts: Record<string, string> = {};
        for (const k in raw) parts[k] = utf8(raw[k] as Uint8Array);
        text(officeXmlToText(parts, ext));
      } catch (e) {
        done("unreadable");
      }
    };
    return reader.readAsArrayBuffer(file);
  }
  if (TEXT_EXT.test(ext) || /^text\//.test(file.type)) {
    reader.onload = () => text(String(reader.result || ""));
    return reader.readAsText(file);
  }
  done("unsupported");
}

export const dataSize = (list: Attachment[]) => {
  let n = 0;
  for (let i = 0; i < list.length; i++) {
    const a = list[i] as Attachment;
    if (a.kind !== "text") n += a.data.length;
  }
  return n;
};
