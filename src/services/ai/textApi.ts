// The writer (POST /ai/write) and translation (POST /translate) endpoints.

import { aiPost, AiRequestError } from "./chatApi";

export async function writeText(
  req: { operation: string; text?: string; instructions?: string; lang: string; signal?: AbortSignal },
  fetchImpl?: typeof fetch,
): Promise<{ text: string; truncated: boolean }> {
  const body = {
    operation: req.operation,
    ...(req.text ? { text: req.text } : {}),
    ...(req.instructions?.trim() ? { instructions: req.instructions.trim() } : {}),
  };
  const res = await aiPost("/ai/write", body, { lang: req.lang, signal: req.signal }, fetchImpl);
  const data = (await res.json().catch(() => null)) as { text?: unknown; truncated?: unknown } | null;
  if (typeof data?.text !== "string") throw new AiRequestError("AI_BAD_OUTPUT");
  return { text: data.text, truncated: data.truncated === true };
}

/** Server limits for one /translate request. */
export const TRANSLATE_ITEMS = 100;
export const TRANSLATE_CHARS = 5000;

export async function translateTexts(
  req: { texts: string[]; source: string; target: string; lang: string; signal?: AbortSignal },
  fetchImpl?: typeof fetch,
): Promise<string[]> {
  const res = await aiPost("/translate", { texts: req.texts, source: req.source, target: req.target }, { lang: req.lang, signal: req.signal }, fetchImpl);
  const data = (await res.json().catch(() => null)) as { translations?: unknown } | null;
  const out = data?.translations;
  if (!Array.isArray(out) || out.length !== req.texts.length || out.some((x) => typeof x !== "string")) throw new AiRequestError("AI_BAD_OUTPUT");
  return out as string[];
}

/** Split items into batches that each fit one request. Items longer than the limit go alone (and are cut). */
export function batchItems<T>(items: readonly T[], length: (item: T) => number, maxItems = TRANSLATE_ITEMS, maxChars = TRANSLATE_CHARS): T[][] {
  const batches: T[][] = [];
  let cur: T[] = [];
  let chars = 0;
  for (const it of items) {
    const n = Math.min(length(it), maxChars);
    if (cur.length && (cur.length >= maxItems || chars + n > maxChars)) {
      batches.push(cur);
      cur = [];
      chars = 0;
    }
    cur.push(it);
    chars += n;
  }
  if (cur.length) batches.push(cur);
  return batches;
}
