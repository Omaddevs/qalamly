// The pure half of rewriting Word text without breaking its layout (wordRewrite.ts is the Word half).
// A paragraph is cut into pieces of one formatting each; only pieces whose text really changes are
// written, each through its own range, so bold labels, underlined blanks, tabs, links, pictures and
// fonts of a template stay where they were. Shared with the Office 2016 pane: ES5 only, no /u regex.

import { LETTERS_FALLBACK, propRegex } from "../../modules/transliteration/alifbo";

const LETTER = propRegex("\\p{L}", "[" + LETTERS_FALLBACK + "]");
export const hasLetters = (s: string) => LETTER.test(s);

/** The formatting of a range as Word reports it; null or "Mixed" for a property means mixed. */
export interface FontLike {
  name?: string | null;
  size?: number | null;
  bold?: boolean | null;
  italic?: boolean | null;
  underline?: string | null;
  color?: string | null;
  highlightColor?: string | null;
  strikeThrough?: boolean | null;
  superscript?: boolean | null;
  subscript?: boolean | null;
}

/** One string per formatting, or null when the range has more than one formatting inside. */
export function formatKey(font: FontLike, link?: string | null): string | null {
  const parts = [font.name, font.size, font.bold, font.italic, font.underline, font.color, font.highlightColor,
    font.strikeThrough, font.superscript, font.subscript];
  for (let i = 0; i < parts.length; i++) {
    const v = parts[i];
    // Word says null (desktop) or "" / "Mixed" (some hosts) when the range is mixed.
    if (v === null || v === "Mixed" || (i === 0 && v === "")) return null;
  }
  return parts.join("|") + "|" + (link || "");
}

/**
 * Split a conversion of `parts.join("")` back into one piece per part, so each part keeps its own
 * formatting. Each cut is where the conversion of the text up to it ends inside the whole conversion
 * (case-blind: "Ш" alone is "Sh", inside "ШАҲАР" it is "SH"). A cut that does not line up (Latin "s" | "h"
 * becoming "ш") is moved on: that part gives its text to the next one.
 */
export function splitConverted(parts: readonly string[], conv: (s: string) => string): string[] {
  const full = conv(parts.join(""));
  // Case-blind only where lower case keeps the length (it does for every Uzbek letter).
  const blind = full.toLowerCase().length === full.length;
  const lower = blind ? full.toLowerCase() : full;
  const out: string[] = [];
  let prev = 0;
  let acc = "";
  for (let i = 0; i < parts.length - 1; i++) {
    acc += parts[i];
    const c = conv(acc);
    const p = blind && c.toLowerCase().length === c.length ? c.toLowerCase() : c;
    if (p.length >= prev && p.length <= full.length && lower.slice(0, p.length) === p) {
      out.push(full.slice(prev, p.length));
      prev = p.length;
    } else {
      out.push("");
    }
  }
  out.push(full.slice(prev));
  return out;
}

const EDGE = /^[\s\u00A0]*/;
const EDGE_END = /[\s\u00A0]*$/;

/** The spaces (and tabs) at the start and end of a text, and what is between them. */
export function edges(text: string): { lead: string; core: string; trail: string } {
  const lead = (EDGE.exec(text) as RegExpExecArray)[0];
  if (lead.length === text.length) return { lead: text, core: "", trail: "" };
  const trail = (EDGE_END.exec(text) as RegExpExecArray)[0];
  return { lead, core: text.slice(lead.length, text.length - trail.length), trail };
}

/** A translation put into a piece: the piece keeps its own spaces and tabs at both ends. */
export function fitEdges(old: string, next: string): string {
  const e = edges(old);
  const core = edges(next).core || next.replace(/[\r\n\v]+/g, " ").replace(/^\s+|\s+$/g, "");
  return e.lead + core.replace(/[\r\n\v]+/g, " ") + e.trail;
}

/** A piece of a paragraph with one formatting, as it goes to translation. */
export interface SegmentText {
  text: string;
}

/**
 * A paragraph's pieces as one text for translation. One piece: its text. More: each piece with
 * letters inside <tN>…</tN> (N from 1), the rest (tabs, blanks, numbers) as it is around them.
 */
export function markSegments(segs: readonly SegmentText[]): string {
  if (segs.length === 1) return (segs[0] as SegmentText).text;
  let out = "";
  let n = 0;
  for (let i = 0; i < segs.length; i++) {
    const t = (segs[i] as SegmentText).text;
    if (hasLetters(t)) {
      n++;
      const e = edges(t);
      out += e.lead + "<t" + n + ">" + e.core + "</t" + n + ">" + e.trail;
    } else {
      out += t;
    }
  }
  return out;
}

/** How many pieces markSegments tags. */
export function taggedCount(segs: readonly SegmentText[]): number {
  let n = 0;
  for (let i = 0; i < segs.length; i++) if (hasLetters((segs[i] as SegmentText).text)) n++;
  return n;
}

/**
 * The translation of each tagged piece, in tag order, or null when the tags did not come back whole
 * (each of <t1>…<tN> exactly once). Text outside the tags is dropped: those parts are not rewritten.
 */
export function readSegments(marked: string, count: number): string[] | null {
  const out: string[] = [];
  for (let n = 1; n <= count; n++) {
    const open = "<t" + n + ">";
    const close = "</t" + n + ">";
    const a = marked.indexOf(open);
    const b = marked.indexOf(close);
    if (a < 0 || b < a || marked.indexOf(open, a + 1) >= 0 || marked.indexOf(close, b + 1) >= 0) return null;
    const inner = marked.slice(a + open.length, b);
    if (/<\/?t\d+>/.test(inner)) return null;
    out.push(inner);
  }
  // No tag of a number beyond the ones sent.
  if (new RegExp("</?t" + (count + 1) + ">").test(marked)) return null;
  return out;
}

/** Tags stripped, for a translation that lost them. */
export const stripTags = (s: string) => s.replace(/<\/?t\d+>/g, "");
