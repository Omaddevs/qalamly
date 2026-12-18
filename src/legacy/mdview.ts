// An AI answer on screen, as the main app's MarkdownView draws it (src/modules/chat/MarkdownView.tsx):
// the same parser and the same markup, so tables and centered or right-aligned lines look alike.
// For Word itself see md.ts. Every piece of text is escaped here.

import type { Span } from "../modules/chat/markdown";
import { parseTemplateMarkdown } from "../modules/templates/docx/blocks";

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function spansHtml(spans: readonly Span[]): string {
  let h = "";
  for (let i = 0; i < spans.length; i++) {
    const s = spans[i] as Span;
    let t = esc(s.text);
    if (s.code) t = "<code>" + t + "</code>";
    if (s.italic) t = "<em>" + t + "</em>";
    if (s.bold) t = "<strong>" + t + "</strong>";
    h += t;
  }
  return h;
}

export function mdView(text: string): string {
  const blocks = parseTemplateMarkdown(text, 0);
  let h = '<div class="md">';
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i] as (typeof blocks)[number];
    if (b.type === "heading") {
      const tag = "h" + Math.min(b.level + 3, 5);
      h += "<" + tag + ">" + spansHtml(b.spans) + "</" + tag + ">";
    } else if (b.type === "paragraph") {
      h += "<p" + (b.align ? ' class="' + b.align + '"' : "") + ">" + spansHtml(b.spans) + "</p>";
    } else if (b.type === "table") {
      h += "<table>";
      for (let r = 0; r < b.rows.length; r++) {
        const row = b.rows[r] as Span[][];
        const cell = r === 0 ? "th" : "td";
        h += (r === 0 ? "<thead>" : r === 1 ? "<tbody>" : "") + "<tr>";
        for (let k = 0; k < row.length; k++) h += "<" + cell + ">" + spansHtml(row[k] as Span[]) + "</" + cell + ">";
        h += "</tr>" + (r === 0 ? "</thead>" : "");
      }
      h += (b.rows.length > 1 ? "</tbody>" : "") + "</table>";
    } else {
      const tag = b.ordered ? "ol" : "ul";
      h += "<" + tag + ">";
      for (let k = 0; k < b.items.length; k++) h += "<li>" + spansHtml(b.items[k] as Span[]) + "</li>";
      h += "</" + tag + ">";
    }
  }
  return h + "</div>";
}

/** Alignment marks are for Word; a live preview shows plain lines. */
export const previewText = (s: string) => s.replace(/^\s*(\^\^|>>)\s?/gm, "");
