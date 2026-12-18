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

export { guessLang } from "./guessLang";
