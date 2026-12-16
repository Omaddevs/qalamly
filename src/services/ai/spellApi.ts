// The Uzbek spelling check (POST /ai/spellcheck).

import { aiPost, AiRequestError } from "./chatApi";
import { batchItems } from "./textApi";

/** Server limits for one request. */
export const SPELL_ITEMS = 200;
export const SPELL_CHARS = 8000;

export type SpellKind = "spelling" | "grammar" | "punctuation";

export interface SpellIssue {
  /** Paragraph index in the document. */
  paragraph: number;
  find: string;
  replace: string;
  kind: SpellKind;
  note: string;
  /** How many times the text occurs in that paragraph. */
  count: number;
}

function readIssues(raw: unknown, size: number): SpellIssue[] {
  if (!Array.isArray(raw)) throw new AiRequestError("AI_BAD_OUTPUT");
  return raw.flatMap((x): SpellIssue[] => {
    const i = x as Partial<SpellIssue> | null;
    if (!i || typeof i.paragraph !== "number" || i.paragraph < 0 || i.paragraph >= size) return [];
    if (typeof i.find !== "string" || typeof i.replace !== "string") return [];
    const kind: SpellKind = i.kind === "grammar" || i.kind === "punctuation" ? i.kind : "spelling";
    return [{ paragraph: i.paragraph, find: i.find, replace: i.replace, kind, note: typeof i.note === "string" ? i.note : "", count: typeof i.count === "number" ? i.count : 1 }];
  });
}

/** Mistakes in one batch of paragraphs; paragraph numbers are indexes in the batch. */
export async function checkBatch(
  req: { paragraphs: string[]; lang: string; signal?: AbortSignal },
  fetchImpl?: typeof fetch,
): Promise<SpellIssue[]> {
  const res = await aiPost("/ai/spellcheck", { paragraphs: req.paragraphs }, { lang: req.lang, signal: req.signal }, fetchImpl);
  const data = (await res.json().catch(() => null)) as { issues?: unknown } | null;
  return readIssues(data?.issues, req.paragraphs.length);
}

/**
 * Check a document's paragraphs batch by batch. Paragraphs without letters are not sent; a paragraph
 * longer than one request is checked in its first part only. `onBatch` gets each batch's mistakes,
 * with document paragraph numbers, as soon as it is done.
 */
export async function checkParagraphs(
  paragraphs: readonly string[],
  opts: { lang: string; signal?: AbortSignal; onBatch: (issues: SpellIssue[], done: number, total: number) => void },
  fetchImpl?: typeof fetch,
): Promise<void> {
  const items = paragraphs.flatMap((text, index) => (/\p{L}/u.test(text) ? [{ index, text: text.slice(0, SPELL_CHARS) }] : []));
  const batches = batchItems(items, (x) => x.text.length, SPELL_ITEMS, SPELL_CHARS);
  for (let b = 0; b < batches.length; b++) {
    const batch = batches[b] as { index: number; text: string }[];
    const found = await checkBatch({ paragraphs: batch.map((x) => x.text), lang: opts.lang, signal: opts.signal }, fetchImpl);
    opts.onBatch(found.map((i) => ({ ...i, paragraph: (batch[i.paragraph] as { index: number }).index })), b + 1, batches.length);
  }
}
