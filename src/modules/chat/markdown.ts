// The small part of Markdown the AI uses in chat answers: headings, paragraphs, bullet and
// numbered lists, **bold**, *italic*, `code`. Parsed into plain data, so the chat can show it,
// Word can receive it as real formatting, and the clipboard can get clean text. Nothing here
// produces HTML from raw input: every piece of text is escaped where HTML is made.

import { each } from "./officeText";

export interface Span {
  text: string;
  bold?: boolean;
  italic?: boolean;
  code?: boolean;
}

export type Block =
  | { type: "heading"; level: 1 | 2 | 3; spans: Span[] }
  | { type: "paragraph"; lines: Span[][] }
  | { type: "list"; ordered: boolean; items: Span[][] };

const HEADING = /^(#{1,6})\s+(.*?)\s*#*\s*$/;
const BULLET = /^\s*[-*•–]\s+(.*)$/;
const NUMBERED = /^\s*(\d{1,3})[.)]\s+(.*)$/;
const RULE = /^\s*([-*_])(\s*\1){2,}\s*$/;

/** **bold**, __bold__, *italic*, `code`; anything else is text. Unclosed marks stay as text. */
export function parseInline(src: string): Span[] {
  const out: Span[] = [];
  // No lookbehind (the Office 2016/2019 pane, IE11, shares this): italic text ends on a character that is not a space or *.
  const re = /\*\*\*(.+?)\*\*\*|\*\*(.+?)\*\*|__(.+?)__|\*(?![\s*])(.*?[^\s*])\*|`([^`]+)`/g;
  let last = 0;
  for (const m of each(re, src)) {
    const at = m.index ?? 0;
    if (at > last) out.push({ text: src.slice(last, at) });
    if (m[1] !== undefined) out.push({ text: m[1], bold: true, italic: true });
    else if (m[2] !== undefined || m[3] !== undefined) {
      // Italic inside bold: **a *b* c**
      for (const s of parseInline((m[2] ?? m[3]) as string)) out.push({ ...s, bold: true });
    } else if (m[4] !== undefined) out.push({ text: m[4], italic: true });
    else if (m[5] !== undefined) out.push({ text: m[5], code: true });
    last = at + m[0].length;
  }
  if (last < src.length) out.push({ text: src.slice(last) });
  return out.filter((s) => s.text);
}

export function parseMarkdown(src: string): Block[] {
  const blocks: Block[] = [];
  let para: Span[][] | null = null;
  let list: { ordered: boolean; items: Span[][] } | null = null;
  const flush = () => {
    if (para) blocks.push({ type: "paragraph", lines: para });
    if (list) blocks.push({ type: "list", ...list });
    para = null;
    list = null;
  };

  for (const raw of src.replace(/\r\n?/g, "\n").split("\n")) {
    const line = raw.trimEnd();
    if (!line.trim() || RULE.test(line)) {
      flush();
      continue;
    }
    const h = HEADING.exec(line);
    if (h) {
      flush();
      blocks.push({ type: "heading", level: Math.min(3, (h[1] as string).length) as 1 | 2 | 3, spans: parseInline(h[2] as string) });
      continue;
    }
    const b = BULLET.exec(line);
    const n = b ? null : NUMBERED.exec(line);
    if (b || n) {
      const ordered = !!n;
      if (para || (list && list.ordered !== ordered)) flush();
      list ??= { ordered, items: [] };
      list.items.push(parseInline((b ? b[1] : (n as RegExpExecArray)[2]) as string));
      continue;
    }
    if (list) {
      // A line under a list item continues it.
      if (/^\s{2,}/.test(raw) && list.items.length) {
        (list.items[list.items.length - 1] as Span[]).push({ text: " " }, ...parseInline(line.trim()));
        continue;
      }
      flush();
    }
    para ??= [];
    para.push(parseInline(line));
  }
  flush();
  return blocks;
}

const plain = (spans: Span[]) => spans.map((s) => s.text).join("");

/** Clean text: no Markdown symbols, bullets as "•", numbers kept. */
export function toPlainText(blocks: Block[]): string {
  return blocks.map((b) => {
    if (b.type === "heading") return plain(b.spans);
    if (b.type === "paragraph") return b.lines.map(plain).join("\n");
    return b.items.map((it, i) => `${b.ordered ? `${i + 1}.` : "•"} ${plain(it)}`).join("\n");
  }).join("\n\n");
}

const esc = (s: string) => s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c] as string);

function spansHtml(spans: Span[]): string {
  return spans.map((s) => {
    let h = esc(s.text);
    if (s.code) h = `<code>${h}</code>`;
    if (s.italic) h = `<em>${h}</em>`;
    if (s.bold) h = `<strong>${h}</strong>`;
    return h;
  }).join("");
}

/** HTML for the clipboard (pasting into Word keeps bold, lists and headings). All text is escaped. */
export function toHtml(blocks: Block[]): string {
  return blocks.map((b) => {
    if (b.type === "heading") return `<h${b.level + 1}>${spansHtml(b.spans)}</h${b.level + 1}>`;
    if (b.type === "paragraph") return `<p>${b.lines.map(spansHtml).join("<br>")}</p>`;
    const tag = b.ordered ? "ol" : "ul";
    return `<${tag}>${b.items.map((it) => `<li>${spansHtml(it)}</li>`).join("")}</${tag}>`;
  }).join("");
}
