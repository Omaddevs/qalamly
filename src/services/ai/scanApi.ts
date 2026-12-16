// Pictures and PDFs of a document → its text as template Markdown (POST /ai/scan/stream).

import { aiPost, readTextStream } from "./chatApi";

export type ScanFile =
  | { kind: "image"; name: string; mediaType: "image/png" | "image/jpeg" | "image/gif" | "image/webp"; data: string }
  | { kind: "pdf"; name: string; data: string };

export async function scanDocument(
  r: { files: ScanFile[]; lang: string; signal?: AbortSignal; onText?: (text: string) => void },
  fetchImpl?: typeof fetch,
): Promise<{ text: string; truncated: boolean }> {
  const res = await aiPost("/ai/scan/stream", { files: r.files }, { lang: r.lang, signal: r.signal, accept: "text/event-stream" }, fetchImpl);
  const { text, done } = await readTextStream(res, r.onText);
  const d = done as { text?: unknown; truncated?: unknown };
  return { text: typeof d.text === "string" ? d.text : text, truncated: d.truncated === true };
}

/** The language of a document's text, for Word's proofing: Uzbek unless it is clearly Russian or English. */
export function guessLang(text: string): "uz" | "ru" | "en" {
  const cyr = (text.match(/[Ѐ-ӿ]/g) ?? []).length;
  const lat = (text.match(/[A-Za-z]/g) ?? []).length;
  if (cyr > lat) return /[ўқғҳЎҚҒҲ]/.test(text) ? "uz" : "ru";
  if (/[ʻʼ‘’'`](?=\p{L})|[öğşçÖĞŞÇ]|\b(va|bilan|uchun|boʻyicha|yil|raqam)\b/iu.test(text)) return "uz";
  return /\b(the|and|of|to|is|for)\b/i.test(text) ? "en" : "uz";
}
