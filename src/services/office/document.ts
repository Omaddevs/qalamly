// Reading and changing the Word document (Office.js, WordApi 1.3).
// Changes go through small text ranges so the formatting of each word is kept.

import type { Replacement } from "../../modules/transliteration/plan";
import { guardWrite } from "./writeGuard";

/** Text pieces end at spaces; each piece keeps its own run formatting when replaced. */
const PIECE_ENDS = [" "];
/** Paragraphs handled per round trip, so long documents don't build one huge batch. */
const PARAGRAPH_BATCH = 40;
/** Cap on text read from a selection into the task pane. */
export const MAX_SELECTION_CHARS = 20_000;

export class WordUnavailableError extends Error {
  constructor() {
    super("Word is not available");
    this.name = "WordUnavailableError";
  }
}

const wordReady = () => typeof Word !== "undefined" && typeof Word.run === "function";

function ensureWord() {
  if (!wordReady()) throw new WordUnavailableError();
}

/** The selected text (trimmed to MAX_SELECTION_CHARS). Empty string when nothing is selected. */
export async function readSelectionText(): Promise<{ text: string; truncated: boolean }> {
  ensureWord();
  return Word.run(async (context) => {
    const sel = context.document.getSelection();
    sel.load("text");
    await context.sync();
    const text = sel.text ?? "";
    return { text: text.slice(0, MAX_SELECTION_CHARS), truncated: text.length > MAX_SELECTION_CHARS };
  });
}

/** Insert text right after the current selection. */
export async function insertAfterSelection(text: string): Promise<void> {
  ensureWord();
  await guardWrite(() => Word.run(async (context) => {
    context.document.getSelection().insertText(text, Word.InsertLocation.after);
    await context.sync();
  }));
}

type Planner = (pieces: readonly string[]) => Replacement[];

async function replacePieces(context: Word.RequestContext, range: Word.Range | Word.Paragraph, plan: Planner): Promise<number> {
  const pieces = range.getTextRanges(PIECE_ENDS, false);
  pieces.load("items/text");
  await context.sync();
  const changes = plan(pieces.items.map((p) => p.text));
  for (const c of changes) pieces.items[c.index]?.insertText(c.text, Word.InsertLocation.replace);
  if (changes.length) await context.sync();
  return changes.length;
}

/** Rewrite the selected text in place. Returns how many pieces changed, or null when nothing is selected. */
export async function rewriteSelection(plan: Planner): Promise<number | null> {
  ensureWord();
  return guardWrite(() => Word.run(async (context) => {
    const sel = context.document.getSelection();
    sel.load("text");
    await context.sync();
    if (!sel.text?.trim()) return null;
    return replacePieces(context, sel, plan);
  }));
}

/** Rewrite the whole document body in place, paragraph batch by batch. Returns how many pieces changed. */
export async function rewriteDocument(plan: Planner, onProgress?: (done: number, total: number) => void): Promise<number> {
  ensureWord();
  return guardWrite(() => Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    const items = paragraphs.items;
    let changed = 0;
    for (let start = 0; start < items.length; start += PARAGRAPH_BATCH) {
      const batch = items.slice(start, start + PARAGRAPH_BATCH).filter((p) => /\p{L}/u.test(p.text));
      const collections = batch.map((p) => {
        const pieces = p.getTextRanges(PIECE_ENDS, false);
        pieces.load("items/text");
        return pieces;
      });
      await context.sync();
      for (const pieces of collections) {
        const changes = plan(pieces.items.map((r) => r.text));
        for (const c of changes) pieces.items[c.index]?.insertText(c.text, Word.InsertLocation.replace);
        changed += changes.length;
      }
      await context.sync();
      onProgress?.(Math.min(start + PARAGRAPH_BATCH, items.length), items.length);
    }
    return changed;
  }));
}
