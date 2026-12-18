// The words of a .docx, .xlsx or .pptx, from its XML parts. Used by the main app (attachments.ts,
// after unzipping with the browser) and by the Office 2016/2019 pane (src/legacy/files.ts, with an
// unzipper of its own), so it runs in IE11: no matchAll, no String.fromCodePoint.

/** Every match of a global regex (String#matchAll without iterators). */
export function each(re: RegExp, text: string): RegExpExecArray[] {
  const g = new RegExp(re.source, "g");
  const out: RegExpExecArray[] = [];
  let m: RegExpExecArray | null;
  while ((m = g.exec(text))) {
    out.push(m);
    if (!m[0]) g.lastIndex++;
  }
  return out;
}

/** A character from its code point, astral ones as surrogate pairs. */
function fromCode(cp: number): string {
  if (!(cp >= 0 && cp <= 0x10ffff)) return "";
  if (cp <= 0xffff) return String.fromCharCode(cp);
  const v = cp - 0x10000;
  return String.fromCharCode(0xd800 + (v >> 10), 0xdc00 + (v & 0x3ff));
}

export const decodeXml = (s: string) => s
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => fromCode(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d: string) => fromCode(Number(d)))
  .replace(/&amp;/g, "&");

/** Paragraph texts of WordprocessingML (document.xml, headers, footnotes). */
export function wordXmlToText(xml: string): string {
  const paras: string[] = [];
  for (const p of each(/<w:p[\s>][\s\S]*?<\/w:p>/, xml)) {
    let line = "";
    for (const m of each(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>/, p[0])) {
      if (m[1] !== undefined) line += decodeXml(m[1]);
      else line += m[2] === "tab" ? "\t" : "\n";
    }
    paras.push(line);
  }
  return paras.join("\n").replace(/\n{3,}/g, "\n\n").trim();
}

export function sheetToText(xml: string, shared: string[]): string {
  const rows: string[] = [];
  for (const row of each(/<row\b[^>]*>([\s\S]*?)<\/row>/, xml)) {
    const cells: string[] = [];
    for (const c of each(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/, row[1] ?? "")) {
      const attrs = c[1] ?? "";
      const body = c[2] ?? "";
      const v = /<v>([\s\S]*?)<\/v>/.exec(body)?.[1];
      const inline = each(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/, body).map((m) => m[1]).join("");
      const type = /\bt="(\w+)"/.exec(attrs)?.[1];
      const text = type === "s" && v !== undefined ? shared[Number(v)] ?? "" : type === "inlineStr" ? decodeXml(inline) : decodeXml(v ?? "");
      cells.push(text);
    }
    if (cells.some((x) => !!x.trim())) rows.push(cells.join("\t"));
  }
  return rows.join("\n");
}

const byNumber = (a: string, b: string) => Number(/(\d+)\.xml$/.exec(a)?.[1] ?? 0) - Number(/(\d+)\.xml$/.exec(b)?.[1] ?? 0);

/** Which parts of a package officeXmlToText reads. */
export function officePartWanted(ext: string, name: string): boolean {
  if (ext === "docx") return name === "word/document.xml" || /^word\/(footnotes|endnotes)\.xml$/.test(name);
  if (ext === "xlsx") return name === "xl/sharedStrings.xml" || /^xl\/worksheets\/sheet\d+\.xml$/.test(name);
  return /^ppt\/slides\/slide\d+\.xml$/.test(name);
}

/** Text of a .docx, .xlsx or .pptx package, from its wanted parts (name → XML). */
export function officeXmlToText(parts: Record<string, string>, ext: string): string {
  const names = Object.keys(parts);
  if (ext === "docx") {
    return ["word/document.xml", "word/footnotes.xml", "word/endnotes.xml"]
      .map((n) => parts[n]).filter((x): x is string => typeof x === "string")
      .map(wordXmlToText).filter(Boolean).join("\n\n");
  }
  if (ext === "xlsx") {
    const sharedXml = parts["xl/sharedStrings.xml"];
    const shared = sharedXml
      ? each(/<si>([\s\S]*?)<\/si>/, sharedXml).map((si) => each(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/, si[1] ?? "").map((m) => decodeXml(m[1] ?? "")).join(""))
      : [];
    return names.filter((n) => n.indexOf("worksheets/") >= 0).sort(byNumber)
      .map((n, i) => `# Sheet ${i + 1}\n${sheetToText(parts[n] as string, shared)}`).join("\n\n");
  }
  return names.sort(byNumber).map((n, i) => {
    const paras = each(/<a:p>([\s\S]*?)<\/a:p>/, parts[n] as string)
      .map((p) => each(/<a:t>([\s\S]*?)<\/a:t>/, p[1] ?? "").map((m) => decodeXml(m[1] ?? "")).join(""))
      .filter((s) => !!s.trim());
    return `# Slide ${i + 1}\n${paras.join("\n")}`;
  }).join("\n\n");
}
