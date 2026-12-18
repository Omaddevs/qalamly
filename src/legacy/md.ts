// The Markdown the AI answers in (headings, lists, **bold**, *italic*, `code`), as HTML for the lite
// pane and for Word (setSelectedDataAsync with Html keeps it formatted). ES5 only, unlike
// src/modules/chat/markdown.ts (matchAll, lookbehind). Every piece of text is escaped here.

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function inline(src: string): string {
  let out = "";
  const re = /\*\*\*([^*]+?)\*\*\*|\*\*(.+?)\*\*|__(.+?)__|\*([^\s*][^*]*?)\*|`([^`]+)`/g;
  let last = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(src))) {
    out += esc(src.slice(last, m.index));
    if (m[1] !== undefined) out += "<b><i>" + esc(m[1]) + "</i></b>";
    else if (m[2] !== undefined || m[3] !== undefined) out += "<b>" + inline((m[2] !== undefined ? m[2] : m[3]) as string) + "</b>";
    else if (m[4] !== undefined) out += "<i>" + esc(m[4]) + "</i>";
    else if (m[5] !== undefined) out += "<code>" + esc(m[5]) + "</code>";
    last = m.index + m[0].length;
  }
  return out + esc(src.slice(last));
}

/** Markdown to HTML: h1–h3, p (lines joined with <br>), ul, ol. */
export function mdToHtml(src: string): string {
  const lines = String(src || "").replace(/\r\n?/g, "\n").split("\n");
  let html = "";
  let para: string[] = [];
  let list: { ordered: boolean; items: string[] } | null = null;
  const flushPara = () => {
    if (para.length) html += "<p>" + para.join("<br>") + "</p>";
    para = [];
  };
  const flushList = () => {
    if (list) {
      const tag = list.ordered ? "ol" : "ul";
      html += "<" + tag + ">";
      for (let i = 0; i < list.items.length; i++) html += "<li>" + list.items[i] + "</li>";
      html += "</" + tag + ">";
    }
    list = null;
  };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i] as string;
    let m: RegExpExecArray | null;
    if (!/\S/.test(line) || /^\s*([-*_])(\s*\1){2,}\s*$/.test(line)) {
      flushPara();
      flushList();
    } else if ((m = /^(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line))) {
      flushPara();
      flushList();
      const level = Math.min(3, (m[1] as string).length);
      html += "<h" + level + ">" + inline(m[2] as string) + "</h" + level + ">";
    } else if ((m = /^\s*[-*\u2022\u2013]\s+(.*)$/.exec(line)) || (m = /^\s*\d{1,3}[.)]\s+(.*)$/.exec(line))) {
      flushPara();
      const ordered = /^\s*\d/.test(line);
      if (list && (list as { ordered: boolean }).ordered !== ordered) flushList();
      if (!list) list = { ordered, items: [] };
      (list as { items: string[] }).items.push(inline(m[1] as string));
    } else {
      flushList();
      para.push(inline(line.replace(/^\s+|\s+$/g, "")));
    }
  }
  flushPara();
  flushList();
  return html;
}

/** Markdown to plain text: marks dropped, list items kept as "• " lines. */
export function mdToText(src: string): string {
  return String(src || "").replace(/\r\n?/g, "\n").split("\n").map((line) => {
    const h = /^#{1,6}\s+(.*?)\s*#*\s*$/.exec(line);
    const l = /^\s*[-*\u2022\u2013]\s+(.*)$/.exec(line);
    const s = h ? h[1] as string : l ? "\u2022 " + l[1] : line;
    return s.replace(/\*\*\*([^*]+?)\*\*\*|\*\*(.+?)\*\*|__(.+?)__/g, (_a, a, b, c) => a || b || c)
      .replace(/\*([^\s*][^*]*?)\*/g, "$1").replace(/`([^`]+)`/g, "$1");
  }).join("\n");
}

// ── templates ─────────────────────────────────────────────────────────────
// The template writer's Markdown (backend/src/ai/templates.ts): besides the above, "^^ " centres
// a line and ">> " puts it on the right, "| a | b |" rows under a "|---|" rule make a table, and
// "____" is a line to fill in, not emphasis. As HTML Word turns into its own styles.

const BLANK = "\uE000";
const blankless = (s: string) => s.replace(/_{2,}/g, (m) => new Array(m.length + 1).join(BLANK));
const inlineT = (s: string) => inline(blankless(s)).split(BLANK).join("_");
const TABLE_ROW = /^\s*\|.*\|\s*$/;
const TABLE_RULE = /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/;
const cellsOf = (line: string) => line.replace(/^\s*\|/, "").replace(/\|\s*$/, "").split("|").map((c) => c.replace(/^\s+|\s+$/g, ""));

export interface TplLook { font: string; sizePt: number; indentCm: number; align: "justify" | "left" }

/**
 * Template Markdown to HTML. shift 0 (a whole short document): "#" is the document's title, "##" a
 * heading. shift 1 (a section of a long work, its heading added apart): "#" and "##" are h2, "###" h3.
 */
export function tplToHtml(src: string, shift: 0 | 1, look: TplLook, skipHeading?: string): string {
  const p = "font-family:'" + look.font + "';font-size:" + look.sizePt + "pt;";
  const body = p + "text-align:" + look.align + ";text-indent:" + look.indentCm + "cm;margin:0;";
  const lines = String(src || "").replace(/\r\n?/g, "\n").split("\n");
  const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9\u00C0-\u024F\u0400-\u04FF]+/g, "");
  let html = "";
  let list: { ordered: boolean; items: string[] } | null = null;
  let first = true;
  const flushList = () => {
    if (!list) return;
    const tag = list.ordered ? "ol" : "ul";
    html += "<" + tag + ' style="margin-top:0;margin-bottom:0">';
    for (let i = 0; i < list.items.length; i++) html += '<li style="' + p + 'text-align:' + look.align + '">' + list.items[i] + "</li>";
    html += "</" + tag + ">";
    list = null;
  };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i] as string;
    let m: RegExpExecArray | null;
    if (!/\S/.test(line) || /^\s*([-*_])(\s*\1){2,}\s*$/.test(line) && !/^\s*_{2,}\s*$/.test(line)) {
      flushList();
      continue;
    }
    if ((m = /^\s*(\^\^|>>)\s?(.*)$/.exec(line)) && /\S/.test(m[2] as string)) {
      flushList();
      html += '<p style="' + p + "margin:0;text-indent:0;text-align:" + (m[1] === "^^" ? "center" : "right") + '">' + inlineT(m[2] as string) + "</p>";
      first = false;
      continue;
    }
    if (TABLE_ROW.test(line) && TABLE_RULE.test(lines[i + 1] || "")) {
      flushList();
      const rows: string[][] = [cellsOf(line)];
      i += 1;
      while (i + 1 < lines.length && TABLE_ROW.test(lines[i + 1] as string)) rows.push(cellsOf(lines[++i] as string));
      const width = (rows[0] as string[]).length;
      html += '<table border="1" cellspacing="0" cellpadding="4" style="border-collapse:collapse;width:100%">';
      for (let r = 0; r < rows.length; r++) {
        html += "<tr>";
        for (let c = 0; c < width; c++) {
          const cell = inlineT((rows[r] as string[])[c] || "");
          html += '<td style="' + p + 'border:1px solid #000">' + (r === 0 ? "<b>" + cell + "</b>" : cell) + "</td>";
        }
        html += "</tr>";
      }
      html += "</table><p style=\"" + p + "margin:0\">&nbsp;</p>";
      first = false;
      continue;
    }
    if ((m = /^(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line))) {
      flushList();
      const n = (m[1] as string).length;
      const text = m[2] as string;
      if (first && skipHeading && norm(text) === norm(skipHeading)) {
        first = false;
        continue;
      }
      first = false;
      if (shift === 0 && n === 1) {
        html += '<p style="' + p + 'margin:0 0 12pt;text-indent:0;text-align:center;font-size:' + (look.sizePt + 2) + 'pt"><b>' + inlineT(text).toUpperCase() + "</b></p>";
      } else {
        const level = shift === 0 ? Math.min(3, n - 1) : n >= 3 ? 3 : 2;
        html += "<h" + level + ' style="font-family:\'' + look.font + "'\">" + inlineT(text) + "</h" + level + ">";
      }
      continue;
    }
    if ((m = /^\s*[-*\u2022\u2013]\s+(.*)$/.exec(line)) || (m = /^\s*\d{1,3}[.)]\s+(.*)$/.exec(line))) {
      const ordered = /^\s*\d/.test(line);
      if (list && (list as { ordered: boolean }).ordered !== ordered) flushList();
      if (!list) list = { ordered, items: [] };
      (list as { items: string[] }).items.push(inlineT(m[1] as string));
      first = false;
      continue;
    }
    flushList();
    html += '<p style="' + body + '">' + inlineT(line.replace(/^\s+|\s+$/g, "")) + "</p>";
    first = false;
  }
  flushList();
  return html;
}

/**
 * The chat's Markdown for Word (insert_content, replace_paragraphs): headings as Word's Heading
 * 1–3, lists, bold and italic, "| a | b |" tables, "^^ " centred and ">> " right-aligned lines.
 * No fonts are set: the text takes the document's own styles.
 */
export function mdToWordHtml(src: string): string {
  const lines = String(src || "").replace(/\r\n?/g, "\n").split("\n");
  let html = "";
  let list: { ordered: boolean; items: string[] } | null = null;
  const flushList = () => {
    if (!list) return;
    const tag = list.ordered ? "ol" : "ul";
    html += "<" + tag + ">";
    for (let i = 0; i < list.items.length; i++) html += "<li>" + list.items[i] + "</li>";
    html += "</" + tag + ">";
    list = null;
  };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i] as string;
    let m: RegExpExecArray | null;
    if (!/\S/.test(line) || /^\s*([-*_])(\s*\1){2,}\s*$/.test(line) && !/^\s*_{2,}\s*$/.test(line)) {
      flushList();
      continue;
    }
    if ((m = /^\s*(\^\^|>>)\s?(.*)$/.exec(line)) && /\S/.test(m[2] as string)) {
      flushList();
      html += '<p style="text-align:' + (m[1] === "^^" ? "center" : "right") + '">' + inlineT(m[2] as string) + "</p>";
      continue;
    }
    if (TABLE_ROW.test(line) && TABLE_RULE.test(lines[i + 1] || "")) {
      flushList();
      const rows: string[][] = [cellsOf(line)];
      i += 1;
      while (i + 1 < lines.length && TABLE_ROW.test(lines[i + 1] as string)) rows.push(cellsOf(lines[++i] as string));
      const width = (rows[0] as string[]).length;
      html += '<table border="1" cellspacing="0" cellpadding="4" style="border-collapse:collapse">';
      for (let r = 0; r < rows.length; r++) {
        html += "<tr>";
        for (let c = 0; c < width; c++) {
          const cell = inlineT((rows[r] as string[])[c] || "");
          html += '<td style="border:1px solid #000">' + (r === 0 ? "<b>" + cell + "</b>" : cell) + "</td>";
        }
        html += "</tr>";
      }
      html += "</table>";
      continue;
    }
    if ((m = /^(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line))) {
      flushList();
      const level = Math.min(3, (m[1] as string).length);
      html += "<h" + level + ">" + inlineT(m[2] as string) + "</h" + level + ">";
      continue;
    }
    if ((m = /^\s*[-*\u2022\u2013]\s+(.*)$/.exec(line)) || (m = /^\s*\d{1,3}[.)]\s+(.*)$/.exec(line))) {
      const ordered = /^\s*\d/.test(line);
      if (list && (list as { ordered: boolean }).ordered !== ordered) flushList();
      if (!list) list = { ordered, items: [] };
      (list as { items: string[] }).items.push(inlineT(m[1] as string));
      continue;
    }
    flushList();
    html += "<p>" + inlineT(line.replace(/^\s+|\s+$/g, "")) + "</p>";
  }
  flushList();
  return html;
}
