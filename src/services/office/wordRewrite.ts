// Kirill ↔ Lotin and translation written into Word without breaking the document's layout.
//
// Before: a word piece (text up to a space) or a whole paragraph was replaced at once, and Word
// gives replaced text the formatting of its first letter. A bold "Ism:" and the tab and underlined
// blank after it became one bold run; a translated paragraph lost its bold words, links, pictures
// and footnote marks. Now each paragraph is read as pieces of one formatting each (a piece with
// mixed formatting is read letter by letter), and only the pieces whose text changes are written,
// each through its own range. Pictures are never inside a written range, headers and footers are
// converted too. Shared with the Office 2016 pane (ES5 after compiling: no /u regex literals).

import { guardWrite } from "./writeGuard";
import {
  fitEdges, formatKey, hasLetters, markSegments, readSegments, splitConverted, stripTags, taggedCount, edges,
  type FontLike,
} from "./wordSegments";

const FONT = ["name", "size", "bold", "italic", "underline", "color", "highlightColor", "strikeThrough", "superscript", "subscript"];
const fontPaths = (links: boolean) => {
  const out = ["items/text"];
  for (let i = 0; i < FONT.length; i++) out.push("items/font/" + FONT[i]);
  if (links) out.push("items/hyperlink");
  return out.join(",");
};
/** Control characters other than tab (line breaks, fields, objects): such a piece is read letter by letter. */
const CONTROL = /[\u0000-\u0008\u000B-\u001F]/;
/** Paragraphs read per round trip. */
const PARAGRAPH_BATCH = 40;

const supports = (v: string) => {
  try {
    return typeof Office !== "undefined" && Office.context.requirements.isSetSupported("WordApi", v) === true;
  } catch (e) {
    return false;
  }
};

/** A range with one formatting: a whole word piece, a run of letters of one piece, or one letter. */
interface Unit {
  first: Word.Range;
  last: Word.Range;
  text: string;
  key: string;
  link: string;
  /** Never written (a piece that could not be read safely). */
  locked: boolean;
}

/** The text of one space-ended piece of a paragraph, as units. */
interface Piece {
  text: string;
  units: Unit[];
}

/** A paragraph (or the selection) read for rewriting. solid: no pictures, so neighbouring units may be joined. */
interface Part {
  text: string;
  /** The paragraph's text as Word gives it now. */
  now: string;
  pieces: Piece[];
  solid: boolean;
}

function fontOf(r: Word.Range): FontLike {
  const f = r.font;
  return {
    name: f.name, size: f.size, bold: f.bold, italic: f.italic, underline: f.underline as string, color: f.color,
    highlightColor: f.highlightColor, strikeThrough: f.strikeThrough, superscript: f.superscript, subscript: f.subscript,
  };
}

const unit = (r: Word.Range, text: string, key: string, link: string, locked: boolean): Unit =>
  ({ first: r, last: r, text, key, link, locked });

/** Read paragraphs (or ranges) as pieces and units. Without links when a host cannot read them. */
async function readParts(ctx: Word.RequestContext, containers: (Word.Paragraph | Word.Range)[]): Promise<Part[]> {
  if (supports("1.3")) {
    try {
      return await readPartsWith(ctx, containers, true);
    } catch (e) {
      // read again below, without links
    }
  }
  return readPartsWith(ctx, containers, false);
}

async function readPartsWith(ctx: Word.RequestContext, containers: (Word.Paragraph | Word.Range)[], links: boolean): Promise<Part[]> {
  const pics = supports("1.2");
  const cols = containers.map((c) => {
    c.load("text");
    const col = c.getTextRanges([" "], false);
    col.load(fontPaths(links));
    const p = pics ? c.inlinePictures : null;
    if (p) p.load("items/width");
    return { col, pics: p };
  });
  await ctx.sync();

  // Pieces with mixed formatting (or pictures or special characters nearby) are read letter by letter.
  const split: { part: number; piece: number; chars: Word.RangeCollection }[] = [];
  const parts: Part[] = cols.map((c, pi) => {
    const solid = !c.pics || c.pics.items.length === 0;
    const pieces: Piece[] = c.col.items.map((r, k) => {
      const text = r.text || "";
      const link = links ? (r.hyperlink || "") : "";
      const key = formatKey(fontOf(r), link);
      if (hasLetters(text) && (key === null || !solid || CONTROL.test(text))) {
        const chars = r.search("?", { matchWildcards: true, matchCase: true });
        chars.load(fontPaths(false));
        split.push({ part: pi, piece: k, chars });
      }
      // With pictures in the paragraph, only letters read one by one are ever written.
      return { text, units: [unit(r, text, key || "mixed", link, !solid)] };
    });
    let text = "";
    for (let i = 0; i < pieces.length; i++) text += (pieces[i] as Piece).text;
    return { text, now: (containers[pi] as Word.Range).text || "", pieces, solid };
  });
  if (!split.length) return parts;

  let read = true;
  try {
    await ctx.sync();
  } catch (e) {
    read = false;
  }
  for (let s = 0; s < split.length; s++) {
    const x = split[s] as (typeof split)[number];
    const part = parts[x.part] as Part;
    const piece = part.pieces[x.piece] as Piece;
    const whole = piece.units[0] as Unit;
    let joined = "";
    if (read) for (let i = 0; i < x.chars.items.length; i++) joined += (x.chars.items[i] as Word.Range).text || "";
    if (!read || joined !== piece.text) {
      // Could not be read letter by letter: with pictures around it is left alone, else written whole.
      if (!part.solid) whole.locked = true;
      continue;
    }
    const units: Unit[] = [];
    for (let i = 0; i < x.chars.items.length; i++) {
      const r = x.chars.items[i] as Word.Range;
      const text = r.text || "";
      const key = formatKey(fontOf(r), whole.link) || "mixed";
      const prev = units[units.length - 1];
      // Letters next to each other join into one run of their formatting, unless pictures may sit between them.
      if (part.solid && prev && prev.key === key) {
        prev.last = r;
        prev.text += text;
      } else {
        units.push(unit(r, text, key, whole.link, text.length !== 1 && !part.solid));
      }
    }
    piece.units = units;
  }
  return parts;
}

/** Put new text into a unit's range. */
function writeUnit(u: Unit, text: string) {
  const r = u.first === u.last ? u.first : u.first.expandTo(u.last);
  if (!text) {
    r.insertText("", "Replace");
    return;
  }
  const out = r.insertText(text, "Replace");
  if (u.link) out.hyperlink = u.link;
}

/** For a piece, the conversion to use, or null when it stays as it is. */
export type Converter = (pieceText: string) => ((s: string) => string) | null;

/** Kirill ↔ Lotin of read parts. How many pieces changed. */
function convertParts(parts: readonly Part[], conv: Converter): number {
  let changed = 0;
  for (let p = 0; p < parts.length; p++) {
    const pieces = (parts[p] as Part).pieces;
    for (let k = 0; k < pieces.length; k++) {
      const piece = pieces[k] as Piece;
      if (!hasLetters(piece.text)) continue;
      const fn = conv(piece.text);
      if (!fn || fn(piece.text) === piece.text) continue;
      const outs = piece.units.length === 1 ? [fn(piece.text)] : splitConverted(piece.units.map((u) => u.text), fn);
      let any = false;
      piece.units.forEach((u, i) => {
        const next = outs[i] as string;
        if (u.locked || next === u.text) return;
        writeUnit(u, next);
        any = true;
      });
      if (any) changed++;
    }
  }
  return changed;
}

/** Body paragraphs, then those of every header and footer (each text once: linked ones repeat). */
async function documentParagraphs(ctx: Word.RequestContext): Promise<Word.Paragraph[]> {
  const body = ctx.document.body.paragraphs;
  body.load("items/text");
  await ctx.sync();
  const out = body.items.slice();
  try {
    const sections = ctx.document.sections;
    sections.load("items");
    await ctx.sync();
    const bodies: Word.Body[] = [];
    const kinds = ["Primary", "FirstPage", "EvenPages"] as const;
    for (let s = 0; s < sections.items.length; s++) {
      const sec = sections.items[s] as Word.Section;
      for (let k = 0; k < kinds.length; k++) {
        bodies.push(sec.getHeader(kinds[k] as Word.HeaderFooterType));
        bodies.push(sec.getFooter(kinds[k] as Word.HeaderFooterType));
      }
    }
    const lists = bodies.map((b) => {
      b.load("text");
      const ps = b.paragraphs;
      ps.load("items/text");
      return { b, ps };
    });
    await ctx.sync();
    const seen: Record<string, boolean> = {};
    for (let i = 0; i < lists.length; i++) {
      const l = lists[i] as (typeof lists)[number];
      const text = l.b.text || "";
      if (!hasLetters(text) || seen[text]) continue;
      seen[text] = true;
      for (let j = 0; j < l.ps.items.length; j++) out.push(l.ps.items[j] as Word.Paragraph);
    }
  } catch (e) {
    // Headers and footers that cannot be read stay as they are.
  }
  return out;
}

/** Kirill ↔ Lotin of the selection. How many pieces changed; null when nothing is selected. */
export async function transliterateSelection(conv: Converter): Promise<number | null> {
  return guardWrite(() => Word.run(async (ctx) => {
    const sel = ctx.document.getSelection();
    sel.load("text");
    await ctx.sync();
    if (!/\S/.test(sel.text || "")) return null;
    // Paragraph by paragraph: one piece never runs over a paragraph end.
    const ps = sel.paragraphs;
    ps.load("items/text");
    await ctx.sync();
    const containers: Word.Range[] = ps.items.length > 1
      ? ps.items.map((p) => p.getRange("Whole").intersectWith(sel))
      : [sel];
    const parts = await readParts(ctx, containers);
    const n = convertParts(parts, conv);
    if (n) await ctx.sync();
    return n;
  }));
}

/** Kirill ↔ Lotin of the whole document with its headers and footers. How many pieces changed. */
export async function transliterateDocument(conv: Converter, onProgress?: (done: number, total: number) => void): Promise<number> {
  return guardWrite(() => Word.run(async (ctx) => {
    const all = (await documentParagraphs(ctx)).filter((p) => hasLetters(p.text || ""));
    let changed = 0;
    for (let start = 0; start < all.length; start += PARAGRAPH_BATCH) {
      const batch = all.slice(start, start + PARAGRAPH_BATCH);
      const parts = await readParts(ctx, batch);
      changed += convertParts(parts, conv);
      await ctx.sync();
      if (onProgress) onProgress(Math.min(start + PARAGRAPH_BATCH, all.length), all.length);
    }
    return changed;
  }));
}

/** Units of one formatting next to each other, joined: what one tag of a translation covers. */
interface Segment {
  units: Unit[];
  text: string;
}

function segmentsOf(part: Part): Segment[] {
  const out: Segment[] = [];
  for (let k = 0; k < part.pieces.length; k++) {
    const units = (part.pieces[k] as Piece).units;
    for (let i = 0; i < units.length; i++) {
      const u = units[i] as Unit;
      const prev = out[out.length - 1];
      const prevUnit = prev ? prev.units[prev.units.length - 1] : undefined;
      if (prev && prevUnit && prevUnit.key === u.key && !prevUnit.locked && !u.locked) {
        prev.units.push(u);
        prev.text += u.text;
      } else {
        out.push({ units: [u], text: u.text });
      }
    }
  }
  return out;
}

/** Write a translation into a segment: it keeps its own spaces at both ends, its formatting and its link. */
function writeSegment(seg: Segment, next: string, solid: boolean): boolean {
  const full = fitEdges(seg.text, next);
  if (full === seg.text) return false;
  for (let i = 0; i < seg.units.length; i++) if ((seg.units[i] as Unit).locked) return false;
  const first = seg.units[0] as Unit;
  const last = seg.units[seg.units.length - 1] as Unit;
  if (solid) {
    writeUnit({ first: first.first, last: last.last, text: seg.text, key: first.key, link: first.link, locked: false }, full);
    return true;
  }
  // Pictures may sit between the letters: the first letter gets the text, the other letters go,
  // the spaces at both ends stay, and no range ever spans a picture.
  const e = edges(seg.text);
  const core = edges(full).core;
  let at = 0;
  let put = false;
  for (let i = 0; i < seg.units.length; i++) {
    const u = seg.units[i] as Unit;
    const inside = at >= e.lead.length && at < seg.text.length - e.trail.length;
    at += u.text.length;
    if (!inside) continue;
    if (!put) {
      writeUnit(u, core);
      put = true;
    } else {
      writeUnit(u, "");
    }
  }
  return put;
}

export interface TranslateDocumentOptions {
  /** Paragraphs longer than this (with their tags) are left as they are. */
  maxChars: number;
  onProgress?: (done: number, total: number) => void;
}

/**
 * Translate the document in place, headers and footers too. `translate` gets texts and returns their
 * translations in the same order. A paragraph with several formattings goes with <tN> tags around its
 * parts; when the tags do not come back whole, its parts are translated one by one instead.
 * Returns how many paragraphs changed.
 */
export async function translateDocument(
  translate: (texts: string[]) => Promise<string[]>, opts: TranslateDocumentOptions,
): Promise<number> {
  return guardWrite(() => Word.run(async (ctx) => {
    const all = (await documentParagraphs(ctx)).filter((p) => hasLetters(p.text || ""));
    const before = all.map((p) => p.text || "");
    let changed = 0;
    for (let start = 0; start < all.length; start += PARAGRAPH_BATCH) {
      const parts = await readParts(ctx, all.slice(start, start + PARAGRAPH_BATCH));
      const jobs: { part: Part; segs: Segment[]; tagged: number; text: string }[] = [];
      parts.forEach((part, i) => {
        // A paragraph already changed in this run (a linked header seen twice) is not translated again.
        if (part.now !== before[start + i]) return;
        const segs = segmentsOf(part);
        const text = markSegments(segs);
        if (!hasLetters(text) || text.length > opts.maxChars) return;
        jobs.push({ part, segs, tagged: taggedCount(segs), text });
      });
      if (!jobs.length) continue;
      const out = await translate(jobs.map((j) => j.text));

      // Per job: the new text of each tagged segment, or null to translate its segments one by one.
      const plans: (string[] | null)[] = jobs.map((j, i) => {
        const tr = out[i] as string;
        if (j.segs.length === 1) return [tr];
        return readSegments(tr, j.tagged);
      });
      const loose: string[] = [];
      jobs.forEach((j, i) => {
        if (plans[i]) return;
        for (let s = 0; s < j.segs.length; s++) {
          const t = (j.segs[s] as Segment).text;
          if (hasLetters(t)) loose.push(edges(t).core);
        }
      });
      const looseOut = loose.length ? await translate(loose) : [];
      let li = 0;

      jobs.forEach((j, i) => {
        let texts = plans[i];
        if (!texts) {
          texts = [];
          for (let s = 0; s < j.segs.length; s++) if (hasLetters((j.segs[s] as Segment).text)) texts.push(stripTags(looseOut[li++] || ""));
        }
        let n = 0;
        let any = false;
        for (let s = 0; s < j.segs.length; s++) {
          const seg = j.segs[s] as Segment;
          if (j.segs.length > 1 && !hasLetters(seg.text)) continue;
          const next = texts[n++];
          // A part the translation left empty keeps its text rather than vanish.
          if (next === undefined || !/\S/.test(next)) continue;
          if (writeSegment(seg, next, j.part.solid)) any = true;
        }
        if (any) changed++;
      });
      await ctx.sync();
      if (opts.onProgress) opts.onProgress(Math.min(start + PARAGRAPH_BATCH, all.length), all.length);
    }
    return changed;
  }));
}
