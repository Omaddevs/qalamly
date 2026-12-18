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
    } else if ((m = /^\s*[-*•–]\s+(.*)$/.exec(line)) || (m = /^\s*\d{1,3}[.)]\s+(.*)$/.exec(line))) {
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
    const l = /^\s*[-*•–]\s+(.*)$/.exec(line);
    const s = h ? h[1] as string : l ? "• " + l[1] : line;
    return s.replace(/\*\*\*([^*]+?)\*\*\*|\*\*(.+?)\*\*|__(.+?)__/g, (_a, a, b, c) => a || b || c)
      .replace(/\*([^\s*][^*]*?)\*/g, "$1").replace(/`([^`]+)`/g, "$1");
  }).join("\n");
}
