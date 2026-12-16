// Reading and changing the Word document (Office.js, WordApi 1.3).
// Changes go through small text ranges so the formatting of each word is kept.

import type { Replacement } from "../../modules/transliteration/plan";
import { guardWrite } from "./writeGuard";
import type { Block, Span } from "../../modules/chat/markdown";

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

/** The whole document's text (trimmed to `max` characters). */
export async function readDocumentText(max: number): Promise<{ text: string; truncated: boolean }> {
  ensureWord();
  return Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    const text = body.text ?? "";
    return { text: text.slice(0, max), truncated: text.length > max };
  });
}

export interface OutlineParagraph {
  text: string;
  style: string;
  list: boolean;
  table: boolean;
}

const OUTLINE_TAG: Record<string, string> = {
  Title: "Title: ", Subtitle: "Subtitle: ", Heading1: "H1: ", Heading2: "H2: ", Heading3: "H3: ", Heading4: "H4: ",
};

/**
 * The document as the chat sends it: one numbered line per paragraph ("[3] H1: Kirish"), so the
 * AI can name paragraphs by number. Lines past `max` characters are left out.
 */
export function formatOutline(paragraphs: readonly OutlineParagraph[], max: number): { text: string; truncated: boolean } {
  const lines: string[] = [];
  let size = 0;
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i] as OutlineParagraph;
    const tag = p.table ? "(table) " : p.list ? "• " : (OUTLINE_TAG[p.style] ?? "");
    const line = `[${i}] ${tag}${p.text.replace(/[\r\n\v]+/g, " ").trimEnd()}`;
    if (size + line.length + 1 > max) return { text: lines.join("\n"), truncated: true };
    lines.push(line);
    size += line.length + 1;
  }
  return { text: lines.join("\n"), truncated: false };
}

/** The numbered outline of the document, and how many paragraphs it has. */
export async function readDocumentOutline(max: number): Promise<{ text: string; truncated: boolean; paragraphs: number }> {
  ensureWord();
  return Word.run(async (context) => {
    const ps = context.document.body.paragraphs;
    ps.load("items/text,items/styleBuiltIn,items/isListItem,items/tableNestingLevel");
    await context.sync();
    const outline = formatOutline(ps.items.map((p) => ({
      text: p.text ?? "", style: String(p.styleBuiltIn), list: p.isListItem, table: p.tableNestingLevel > 0,
    })), max);
    return { ...outline, paragraphs: ps.items.length };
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

/** Hanging indent for list paragraphs (points). */
const LIST_INDENT = 18;

function writeSpans(p: Word.Paragraph, spans: readonly Span[]) {
  for (const s of spans) {
    // Set every run explicitly: text added at a paragraph's end takes the previous run's format.
    const r = p.insertText(s.text, Word.InsertLocation.end);
    r.font.bold = !!s.bold;
    r.font.italic = !!s.italic;
  }
}

/**
 * Insert formatted text (headings, paragraphs, lists, bold, italic) after the paragraph with
 * the cursor, in the document's own styles. An empty paragraph at the cursor is used, not skipped.
 */
export async function insertBlocksAfterSelection(blocks: readonly Block[]): Promise<void> {
  ensureWord();
  await guardWrite(() => Word.run(async (context) => {
    const anchor = context.document.getSelection().paragraphs.getLast();
    anchor.load("text");
    await context.sync();

    let reuse: Word.Paragraph | null = anchor.text.trim() ? null : anchor;
    let last: Word.Paragraph = anchor;
    const next = (): Word.Paragraph => {
      const p = reuse ?? last.insertParagraph("", Word.InsertLocation.after);
      reuse = null;
      last = p;
      return p;
    };
    const plain = (p: Word.Paragraph) => {
      p.styleBuiltIn = Word.BuiltInStyleName.normal;
      p.leftIndent = 0;
      p.firstLineIndent = 0;
    };

    for (const b of blocks) {
      if (b.type === "heading") {
        const p = next();
        p.styleBuiltIn = b.level === 1 ? Word.BuiltInStyleName.heading1 : b.level === 2 ? Word.BuiltInStyleName.heading2 : Word.BuiltInStyleName.heading3;
        writeSpans(p, b.spans.map((s) => ({ ...s, bold: undefined })));
      } else if (b.type === "paragraph") {
        // Each line becomes its own paragraph, as text in Word usually is.
        for (const line of b.lines) {
          const p = next();
          plain(p);
          writeSpans(p, line);
        }
      } else {
        b.items.forEach((item, i) => {
          const p = next();
          plain(p);
          p.leftIndent = LIST_INDENT;
          p.firstLineIndent = -LIST_INDENT;
          writeSpans(p, [{ text: b.ordered ? `${i + 1}.\t` : "•\t" }, ...item]);
        });
      }
    }
    last.getRange(Word.RangeLocation.end).select(Word.SelectionMode.end);
    await context.sync();
  }));
}

/** Open a .docx (base64) as a new Word document in its own window (WordApi 1.3). */
export async function openDocxAsNewDocument(base64: string): Promise<void> {
  ensureWord();
  await Word.run(async (context) => {
    context.application.createDocument(base64).open();
    await context.sync();
  });
}

const apiAtLeast = (v: string) =>
  typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("WordApi", v) === true;

/**
 * Put a .docx (base64) into this document: it replaces an empty document, otherwise it goes
 * at the end after a page break. Then the table of contents is brought up to date where Word
 * allows it (WordApi 1.5), so its page numbers are exact.
 */
export async function insertDocxIntoDocument(base64: string): Promise<void> {
  ensureWord();
  await guardWrite(() => Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    const empty = !body.text?.trim();
    let whole = false;
    if (empty && apiAtLeast("1.5")) {
      // An empty document takes the template whole: its styles (otherwise Word keeps its own
      // Normal and Heading styles, so the font and spacing come out wrong), margins and footer.
      try {
        context.document.insertFileFromBase64(base64, Word.InsertLocation.replace, {
          importStyles: true,
          importParagraphSpacing: true,
          importTheme: false,
          importPageColor: false,
        });
        await context.sync();
        whole = true;
      } catch {
        // Falls back to inserting the body below.
      }
    }
    if (!whole) {
      if (!empty) body.insertBreak(Word.BreakType.page, Word.InsertLocation.end);
      body.insertFileFromBase64(base64, empty ? Word.InsertLocation.replace : Word.InsertLocation.end);
      await context.sync();
    }

    if (!apiAtLeast("1.5")) return;
    try {
      const fields = body.fields;
      fields.load("items/code");
      await context.sync();
      const tocs = fields.items.filter((f) => /^\s*TOC\b/i.test(f.code ?? ""));
      for (const f of tocs) f.updateResult();
      if (tocs.length) await context.sync();
    } catch {
      // The contents stay as written; Word updates them on request (right click → Update field).
    }
  }));
}

/** Replace the selected text with plain text (lines become paragraphs). False when nothing is selected. */
export async function replaceSelectionText(text: string): Promise<boolean> {
  ensureWord();
  return guardWrite(() => Word.run(async (context) => {
    const sel = context.document.getSelection();
    sel.load("text");
    await context.sync();
    if (!sel.text?.trim()) return false;
    const range = sel.insertText(text.replace(/\r\n?/g, "\n").replace(/\n+/g, "\n"), Word.InsertLocation.replace);
    range.select(Word.SelectionMode.end);
    await context.sync();
    return true;
  }));
}

/**
 * Rewrite the text of the document's paragraphs, batch by batch. `translate` gets the texts
 * of a batch and returns their new texts in the same order. Paragraphs without letters
 * (empty lines, pictures, numbers) are left alone, and each paragraph keeps its style.
 */
export async function rewriteParagraphs(
  makeBatches: (texts: string[]) => number[][],
  translate: (texts: string[]) => Promise<string[]>,
  onProgress?: (done: number, total: number) => void,
): Promise<number> {
  ensureWord();
  return guardWrite(() => Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    const items = paragraphs.items;
    const texts = items.map((p) => p.text ?? "");
    const batches = makeBatches(texts);
    let changed = 0;
    for (let b = 0; b < batches.length; b++) {
      const idx = batches[b] as number[];
      const out = await translate(idx.map((i) => texts[i] as string));
      idx.forEach((i, k) => {
        const next = out[k];
        if (next !== undefined && next !== texts[i]) {
          (items[i] as Word.Paragraph).insertText(next.replace(/\s*\n\s*/g, " "), Word.InsertLocation.replace);
          changed++;
        }
      });
      await context.sync();
      onProgress?.(b + 1, batches.length);
    }
    return changed;
  }));
}

export interface ApplyFormat {
  fontName: string;
  fontSizePt: number;
  alignment: "left" | "center" | "right" | "justify";
  lineSpacing: number;
  spaceBeforePt: number;
  spaceAfterPt: number;
  firstLineIndentCm: number;
  margins: { top: number; bottom: number; left: number; right: number };
}

const PT_PER_CM = 72 / 2.54;
const HEADING_STYLES = new Set(["Title", "Subtitle", ...Array.from({ length: 9 }, (_, i) => `Heading${i + 1}`)]);
// Plain values: the Word namespace may not exist when this module loads outside Office.
const ALIGN = { left: "Left", center: "Centered", right: "Right", justify: "Justified" } as const;

/**
 * Apply formatting the way an editor would: body paragraphs get everything; headings keep their
 * size and alignment; list items keep their indents; text in tables keeps its layout. Page
 * margins are set where Word allows it (WordApiDesktop 1.3). Returns what was changed, or
 * null when the selection scope has nothing selected.
 */
export async function applyFormatting(f: ApplyFormat, scope: "selection" | "document"): Promise<{ paragraphs: number; margins: boolean } | null> {
  ensureWord();
  return guardWrite(() => Word.run(async (context) => {
    let paragraphs: Word.ParagraphCollection;
    if (scope === "selection") {
      const sel = context.document.getSelection();
      sel.load("text");
      await context.sync();
      if (!sel.text?.trim()) return null;
      paragraphs = sel.paragraphs;
    } else {
      paragraphs = context.document.body.paragraphs;
    }
    paragraphs.load("items/styleBuiltIn,items/isListItem,items/tableNestingLevel");
    await context.sync();

    for (const p of paragraphs.items) {
      p.font.name = f.fontName;
      if (p.tableNestingLevel > 0) continue;
      const heading = HEADING_STYLES.has(String(p.styleBuiltIn));
      p.lineSpacing = 12 * f.lineSpacing;
      if (heading) continue;
      p.font.size = f.fontSizePt;
      p.spaceBefore = f.spaceBeforePt;
      p.spaceAfter = f.spaceAfterPt;
      if (p.isListItem) continue;
      p.alignment = ALIGN[f.alignment];
      p.firstLineIndent = f.firstLineIndentCm * PT_PER_CM;
    }
    await context.sync();

    let margins = false;
    if (scope === "document" && Office.context?.requirements?.isSetSupported("WordApiDesktop", "1.3")) {
      try {
        const sections = context.document.sections;
        sections.load("items");
        await context.sync();
        for (const sec of sections.items) {
          sec.pageSetup.topMargin = f.margins.top * PT_PER_CM;
          sec.pageSetup.bottomMargin = f.margins.bottom * PT_PER_CM;
          sec.pageSetup.leftMargin = f.margins.left * PT_PER_CM;
          sec.pageSetup.rightMargin = f.margins.right * PT_PER_CM;
        }
        await context.sync();
        margins = true;
      } catch {
        margins = false;
      }
    }
    return { paragraphs: paragraphs.items.length, margins };
  }));
}
