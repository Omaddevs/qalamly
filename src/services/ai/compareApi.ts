// Two versions of a document explained by AI (POST /ai/compare/stream).

import type { Attachment } from "../../modules/chat/attachments";
import { aiPost, readTextStream } from "./chatApi";

export async function compareVersions(
  r: { a: Attachment; b: Attachment; lang: "uz" | "ru" | "en"; signal?: AbortSignal; onText?: (text: string) => void },
  fetchImpl?: typeof fetch,
): Promise<{ text: string; truncated: boolean }> {
  const res = await aiPost("/ai/compare/stream", { a: r.a, b: r.b, lang: r.lang }, { lang: r.lang, signal: r.signal, accept: "text/event-stream" }, fetchImpl);
  const { text, done } = await readTextStream(res, r.onText);
  const d = done as { text?: unknown; truncated?: unknown };
  return { text: typeof d.text === "string" ? d.text : text, truncated: d.truncated === true };
}
