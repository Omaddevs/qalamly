// Mail merge on a .docx package: the open document is the template, its {{Field}} marks are
// filled from each row of a table, and every row becomes one copy of the whole body, each in
// its own section (new page), in one document. Styles, headers, footers, pictures and page
// setup are the template's own, untouched.

import { unzip } from "../chat/attachments";
import { zip } from "../templates/docx/zip";

export const FIELD = /\{\{\s*([^{}<>]{1,60}?)\s*\}\}/g;

/** Field names written in a text, in order, without repeats. */
export function fieldsInText(text: string): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const m of text.matchAll(FIELD)) {
    const name = (m[1] as string).trim();
    if (name && !seen.has(key(name))) {
      seen.add(key(name));
      out.push(name);
    }
  }
  return out;
}

/** How names are matched: case, spacing and the shape of oʻ/gʻ apostrophes do not count. */
export const key = (name: string) => name.toLowerCase().replace(/[ʻʼ‘’`']/g, "'").replace(/\s+/g, " ").trim();

const escapeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const decodeXml = (s: string) => s
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
  .replace(/&amp;/g, "&");

/** Where a field stands once marked: its (escaped) name between two private-use characters. */
const OPEN = "";
const CLOSE = "";
const MARK = new RegExp(`${OPEN}([^${CLOSE}]*)${CLOSE}`, "g");

/**
 * Word often splits "{{Name}}" over several runs. Join each field into the first text element it
 * starts in, as a mark, and take its other characters out of the rest. A field never spans paragraphs.
 */
export function markFields(xml: string): string {
  const T = /<w:t(\s[^>]*)?>([^<]*)<\/w:t>/g;
  const tokens: { start: number; end: number; attrs: string; text: string }[] = [];
  for (const m of xml.matchAll(T)) {
    tokens.push({ start: m.index ?? 0, end: (m.index ?? 0) + m[0].length, attrs: m[1] ?? "", text: decodeXml(m[2] ?? "") });
  }
  if (!tokens.length) return xml;
  // The text of all elements in a row, and where each element's text begins in it.
  const begins: number[] = [];
  let all = "";
  for (const t of tokens) {
    begins.push(all.length);
    all += t.text;
  }
  const at = (pos: number) => {
    let lo = 0;
    let hi = tokens.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if ((begins[mid] as number) <= pos) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };
  const texts = tokens.map((t) => t.text);
  const touched = new Set<number>();
  // From the right, so cutting an element's text never moves a place still to be cut.
  for (const m of [...all.matchAll(FIELD)].reverse()) {
    const from = m.index ?? 0;
    const to = from + m[0].length;
    const i = at(from);
    const j = at(to - 1);
    // Not across paragraphs.
    if (xml.slice((tokens[i] as { start: number }).start, (tokens[j] as { end: number }).end).includes("</w:p>")) continue;
    const ofsI = from - (begins[i] as number);
    const ofsJ = to - (begins[j] as number);
    const mark = OPEN + (m[1] as string).trim() + CLOSE;
    // A field inside one element is marked below.
    if (i === j) continue;
    texts[i] = (texts[i] as string).slice(0, ofsI) + mark;
    for (let k = i + 1; k < j; k++) texts[k] = "";
    texts[j] = (texts[j] as string).slice(ofsJ);
    touched.add(i).add(j);
    for (let k = i + 1; k < j; k++) touched.add(k);
  }
  // Fields inside a single element.
  texts.forEach((s, k) => {
    const next = s.replace(FIELD, (_m, name: string) => OPEN + name.trim() + CLOSE);
    if (next !== s) {
      texts[k] = next;
      touched.add(k);
    }
  });
  if (!touched.size) return xml;
  let out = "";
  let last = 0;
  tokens.forEach((t, k) => {
    if (!touched.has(k)) return;
    out += xml.slice(last, t.start);
    const attrs = /xml:space=/.test(t.attrs) ? t.attrs : `${t.attrs} xml:space="preserve"`;
    out += `<w:t${attrs}>${escapeXml(texts[k] as string)}</w:t>`;
    last = t.end;
  });
  return out + xml.slice(last);
}

/** Fill the marks of a marked body with a row's values (by field name); a line break in a value becomes a break in Word. */
export function fillMarks(xml: string, value: (field: string) => string | undefined): string {
  return xml.replace(MARK, (_m, name: string) => {
    const v = value(decodeXml(name));
    if (v === undefined) return `{{${name}}}`;
    return escapeXml(v).replace(/\r\n?|\n/g, '</w:t><w:br/><w:t xml:space="preserve">');
  });
}

/** Make ids unique in copy n (from 1) of the body: pictures and bookmarks; Word's own paragraph ids are dropped. */
function renumber(xml: string, n: number): string {
  if (n === 0) return xml;
  const shift = n * 100_000;
  return xml
    .replace(/(<wp:docPr\b[^>]*?\sid=")(\d+)"/g, (_m, a: string, id: string) => `${a}${Number(id) + shift}"`)
    .replace(/(<w:bookmark(?:Start|End)\b[^>]*?\sw:id=")(\d+)"/g, (_m, a: string, id: string) => `${a}${Number(id) + shift}"`)
    .replace(/\s(?:w14:paraId|w14:textId)="[^"]*"/g, "")
    // A comment belongs to one place: only the first copy keeps it.
    .replace(/<w:commentRange(?:Start|End)\b[^>]*\/>/g, "")
    .replace(/<w:r\b[^>]*>(?:(?!<\/w:r>)[\s\S])*?<w:commentReference\b[^>]*\/>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g, "");
}

/**
 * The document.xml of the merged document: the template body once per row, each copy ending its
 * own section (a new page), with the template's last section settings.
 */
export function mergeDocumentXml(documentXml: string, rows: readonly ((field: string) => string | undefined)[]): string {
  const open = documentXml.search(/<w:body>/);
  const close = documentXml.lastIndexOf("</w:body>");
  if (open < 0 || close < 0) throw new Error("no body");
  const inner = documentXml.slice(open + "<w:body>".length, close);
  const sect = inner.lastIndexOf("<w:sectPr");
  const tail = sect >= 0 && /^<w:sectPr[\s\S]*<\/w:sectPr>\s*$|^<w:sectPr[^>]*\/>\s*$/.test(inner.slice(sect)) ? inner.slice(sect).trim() : "";
  const body = markFields(tail ? inner.slice(0, sect) : inner);
  // A section break that starts the next copy on a new page.
  const breakSect = tail
    ? tail.replace(/<w:type\b[^>]*\/>/, "").replace(/^<w:sectPr([^>]*)\/>$/, "<w:sectPr$1></w:sectPr>").replace(/^(<w:sectPr[^>]*>)/, '$1<w:type w:val="nextPage"/>')
    : '<w:sectPr><w:type w:val="nextPage"/></w:sectPr>';
  const copies = rows.map((row, n) => renumber(fillMarks(body, row), n));
  const joined = copies.join(`<w:p><w:pPr>${breakSect}</w:pPr></w:p>`);
  return documentXml.slice(0, open) + "<w:body>" + joined + tail + "</w:body>" + documentXml.slice(close + "</w:body>".length);
}

// ── The package ───────────────────────────────────────────────────────────────


/** A .docx with its body repeated and filled once per row. */
export async function mergeDocx(template: Uint8Array, rows: readonly ((field: string) => string | undefined)[]): Promise<Uint8Array> {
  const files = await unzip(template, () => true);
  const name = "word/document.xml";
  const doc = files.get(name);
  if (!doc) throw new Error("no document.xml");
  const merged = mergeDocumentXml(new TextDecoder().decode(doc), rows);
  return zip([...files].map(([n, data]) => ({ name: n, data: n === name ? merged : data })));
}
