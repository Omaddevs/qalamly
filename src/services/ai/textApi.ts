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

export { batchItems, TRANSLATE_CHARS, TRANSLATE_ITEMS } from "./batch";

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
