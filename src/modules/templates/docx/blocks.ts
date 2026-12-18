// The Markdown the AI writes for templates: the chat subset (headings, paragraphs, lists,
// bold, italic) plus pipe tables and two alignment marks: a line starting with "^^ " is
// centered, one starting with ">> " is right-aligned. Parsed into blocks the .docx builder lays out.

import { propRegex } from "../../transliteration/alifbo";
import { parseInline, parseMarkdown, type Span } from "../../chat/markdown";

export type { Span };

export type DocBlock =
  /** level 0 is the document title; 1–3 are Word's Heading 1–3. */
  | { type: "heading"; level: 0 | 1 | 2 | 3; spans: Span[] }
  | { type: "paragraph"; spans: Span[]; align?: "center" | "right" }
  | { type: "list"; ordered: boolean; items: Span[][] }
  /** The first row is the header. */
  | { type: "table"; rows: Span[][][] };

const ALIGN = /^\s*(\^\^|>>)\s?(.*)$/;
const TABLE_ROW = /^\s*\|.*\|\s*$/;
const TABLE_RULE = /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/;

function cells(line: string): string[] {
  return line.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map((c) => c.trim());
}

/**
 * Parse template Markdown. `shift` moves Markdown heading levels: with shift 0, "#" is the
 * title (level 0), "##" is Heading 1; with shift 1 (a section under a plan heading), "#" and
 * "##" are Heading 2 and "###" Heading 3.
 */
export function parseTemplateMarkdown(src: string, shift: 0 | 1 = 0): DocBlock[] {
  return restoreBlanks(parseRaw(src.replace(/_{2,}/g, (m) => BLANK.repeat(m.length)), shift));
}

/** Fill-in lines ("______") are not Markdown emphasis: they are hidden from the parser and put back after. */
const BLANK = "\uE000";
const unblank = (spans: Span[]): Span[] => spans.map((sp) => ({ ...sp, text: sp.text.split(BLANK).join("_") }));
function restoreBlanks(blocks: DocBlock[]): DocBlock[] {
  return blocks.map((b) => {
    if (b.type === "heading" || b.type === "paragraph") return { ...b, spans: unblank(b.spans) };
    if (b.type === "list") return { ...b, items: b.items.map(unblank) };
    return { ...b, rows: b.rows.map((r) => r.map(unblank)) };
  });
}

function parseRaw(src: string, shift: 0 | 1): DocBlock[] {
  const out: DocBlock[] = [];
  let chunk: string[] = [];
  const flush = () => {
    if (!chunk.length) return;
    for (const b of parseMarkdown(chunk.join("\n"))) {
      if (b.type === "heading") {
        // parseMarkdown gives # → 1, ## → 2, ### → 3.
        const level = shift ? (b.level === 3 ? 3 : 2) : b.level - 1;
        out.push({ type: "heading", level: level as 0 | 1 | 2 | 3, spans: b.spans });
      } else if (b.type === "paragraph") {
        for (const line of b.lines) out.push({ type: "paragraph", spans: line });
      } else {
        out.push(b);
      }
    }
    chunk = [];
  };

  const lines = src.replace(/\r\n?/g, "\n").split("\n");
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i] as string;
    const a = ALIGN.exec(line);
    if (a && (a[2] ?? "").trim()) {
      flush();
      out.push({ type: "paragraph", spans: parseInline((a[2] as string).trim()), align: a[1] === "^^" ? "center" : "right" });
      continue;
    }
    if (TABLE_ROW.test(line) && TABLE_RULE.test(lines[i + 1] ?? "")) {
      flush();
      const rows: Span[][][] = [cells(line).map((c) => parseInline(c))];
      i += 1; // the rule under the header
      while (i + 1 < lines.length && TABLE_ROW.test(lines[i + 1] as string)) {
        i += 1;
        rows.push(cells(lines[i] as string).map((c) => parseInline(c)));
      }
      const width = rows[0]?.length ?? 0;
      out.push({ type: "table", rows: rows.map((r) => Array.from({ length: width }, (_, k) => r[k] ?? [])) });
      continue;
    }
    chunk.push(line);
  }
  flush();
  return out;
}

export const spansText = (spans: readonly Span[]) => spans.map((s) => s.text).join("");

/** Characters of text in blocks, for page estimates. */
export function blocksLength(blocks: readonly DocBlock[]): number {
  let n = 0;
  for (const b of blocks) {
    if (b.type === "heading" || b.type === "paragraph") n += spansText(b.spans).length + 60;
    else if (b.type === "list") n += b.items.reduce((m, it) => m + spansText(it).length + 40, 0);
    else n += b.rows.reduce((m, r) => m + r.reduce((k, c) => k + spansText(c).length, 0) + 120, 0);
  }
  return n;
}

// Built at run time: the Office 2016/2019 pane (IE11) shares this module and has no \p{…}.
const NOT_WORD = propRegex("[^\\p{L}\\p{N}]+", "[^A-Za-z0-9À-ɏЀ-ӿ]+", "g");
const norm = (s: string) => s.toLocaleLowerCase().replace(NOT_WORD, "");

/** Drop a leading heading that repeats the section heading the document already has. */
export function dropRepeatedHeading(blocks: DocBlock[], heading: string): DocBlock[] {
  const first = blocks[0];
  if (first?.type === "heading" && norm(spansText(first.spans)) === norm(heading)) return blocks.slice(1);
  if (first?.type === "paragraph" && first.spans.every((s) => s.bold) && norm(spansText(first.spans)) === norm(heading)) return blocks.slice(1);
  return blocks;
}
