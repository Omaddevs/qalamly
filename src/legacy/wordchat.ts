// The chat's document actions in Word 2016/2019 (Internet Explorer 11): the same as the main app's
// (src/services/office/wordActions.ts, the outline of src/services/office/document.ts), written in
// ES5 with Office's own promises (no Promise, no async). The server proposes the actions
// (backend/src/ai/wordTools.ts) against a numbered outline of the document; they run here as soon
// as the answer ends. What these versions of Word can't do (comments, footnotes, tracked changes,
// page setup: WordApi 1.4+ / WordApiDesktop) reports "not in this version of Word" for that action.
//
// Word 2016 (Click-to-Run) and 2019 have WordApi 1.3; Word 2016 from an MSI only 1.1, where
// tables and lists are read as plain paragraphs and the table and list actions report unsupported.

import type { ActionError, ActionResult, FindScope, FontSettings, ParagraphSettings, Target, WordAction } from "../services/office/wordActions";
import { mdToWordHtml } from "./md";

type T = (key: string, vars?: Record<string, string | number>) => string;
type P = OfficeExtension.IPromise<unknown>;

function has(set: string, v: string): boolean {
  try {
    return !!(Office.context && Office.context.requirements && Office.context.requirements.isSetSupported(set, v));
  } catch (e) {
    return false;
  }
}
/** Tables, lists, built-in style names, paragraph table levels, hyperlinks (Word 2016 C2R, 2019). */
const api13 = () => has("WordApi", "1.3");

// ── the outline (document.ts formatOutline, same text) ────────────────────
interface Fmt {
  font?: string | null; size?: number | null; bold?: boolean | null; italic?: boolean | null; underline?: boolean | null;
  color?: string | null; alignment?: string; lineSpacing?: number; firstLineIndent?: number; leftIndent?: number;
  spaceBefore?: number; spaceAfter?: number;
}
interface OP { text: string; style: string; list: boolean; table: boolean; format?: Fmt }
interface OT { values: string[][]; style?: string; headerRows?: number }

const TAG: Record<string, string> = {
  Title: "Title: ", Subtitle: "Subtitle: ", Heading1: "H1: ", Heading2: "H2: ", Heading3: "H3: ", Heading4: "H4: ",
};
const CM_PER_PT = 2.54 / 72;
const PT_PER_CM = 72 / 2.54;
const round = (n: number, step: number) => Math.round(n / step) * step;
const num = (n: number) => String(Number(n.toFixed(2)));
const ALIGN_NAME: Record<string, string> = { Left: "left", Centered: "center", Right: "right", Justified: "justify" };
const flag = (on: boolean | null | undefined, yes: string, no: string) => (on === null ? "partly " + yes : on ? yes : no);

function words(f: Fmt): string[][] {
  const out: string[][] = [];
  if (f.font !== undefined) out.push(["font", f.font || "mixed fonts"]);
  if (f.size !== undefined) out.push(["size", f.size ? num(f.size) + "pt" : "mixed sizes"]);
  if (f.bold !== undefined) out.push(["bold", flag(f.bold, "bold", "not bold")]);
  if (f.italic !== undefined) out.push(["italic", flag(f.italic, "italic", "not italic")]);
  if (f.underline !== undefined) out.push(["underline", flag(f.underline, "underlined", "not underlined")]);
  if (f.color !== undefined) out.push(["color", f.color ? "colour " + f.color : "mixed colours"]);
  if (f.alignment) out.push(["align", ALIGN_NAME[f.alignment] || f.alignment.toLowerCase()]);
  if (f.lineSpacing) out.push(["line", "line " + num(round(f.lineSpacing / 12, 0.05))]);
  if (f.firstLineIndent !== undefined) {
    const cm = round(f.firstLineIndent * CM_PER_PT, 0.05);
    out.push(["first", cm < 0 ? "hanging " + num(-cm) + "cm" : "first-line " + num(cm) + "cm"]);
  }
  if (f.leftIndent !== undefined) out.push(["left", "left indent " + num(round(f.leftIndent * CM_PER_PT, 0.05)) + "cm"]);
  if (f.spaceBefore !== undefined) out.push(["before", "before " + num(f.spaceBefore) + "pt"]);
  if (f.spaceAfter !== undefined) out.push(["after", "after " + num(f.spaceAfter) + "pt"]);
  return out;
}

/** The most common value of each setting among body paragraphs, keys in first-seen order. */
function bodyFormat(ps: OP[]): { keys: string[]; val: Record<string, string> } {
  const keys: string[] = [];
  const counts: Record<string, { vals: string[]; n: Record<string, number> }> = {};
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i] as OP;
    if (!p.format || p.table || !/\S/.test(p.text) || TAG[p.style]) continue;
    const w = words(p.format);
    for (let j = 0; j < w.length; j++) {
      const k = (w[j] as string[])[0] as string;
      const v = (w[j] as string[])[1] as string;
      let c = counts[k];
      if (!c) {
        c = counts[k] = { vals: [], n: {} };
        keys.push(k);
      }
      if (!c.n[v]) {
        c.n[v] = 0;
        c.vals.push(v);
      }
      c.n[v] = (c.n[v] as number) + 1;
    }
  }
  const val: Record<string, string> = {};
  for (let i = 0; i < keys.length; i++) {
    const c = counts[keys[i] as string] as { vals: string[]; n: Record<string, number> };
    let best = c.vals[0] as string;
    for (let j = 1; j < c.vals.length; j++) if ((c.n[c.vals[j] as string] as number) > (c.n[best] as number)) best = c.vals[j] as string;
    val[keys[i] as string] = best;
  }
  return { keys, val };
}

const oneLine = (s: string) => s.replace(/[\r\n\v]+/g, " ").replace(/\s+$/, "");
const cellText = (s: string) => s.replace(/\r/g, " / ").replace(/[\n\v\t]+/g, " ").replace(/^\s+|\s+$/g, "").slice(0, 300);
const styleLabel = (s: string) => s.replace(/([a-z])([A-Z0-9])/g, "$1 $2").replace(/_/g, " - ");

export function formatOutline(ps: OP[], max: number, tables: OT[], extras: { header?: string; footer?: string }): string {
  const runs: number[][] = [];
  for (let i = 0; i < ps.length; i++) {
    if (!(ps[i] as OP).table) continue;
    const last = runs[runs.length - 1];
    if (last && last[1] === i - 1) last[1] = i;
    else runs.push([i, i]);
  }
  const asTables = tables.length > 0 && runs.length === tables.length;
  const head: string[] = [];
  if (extras.header && /\S/.test(extras.header)) head.push("Header: " + oneLine(extras.header).slice(0, 300));
  if (extras.footer && /\S/.test(extras.footer)) head.push("Footer: " + oneLine(extras.footer).slice(0, 300));
  const base = bodyFormat(ps);
  if (base.keys.length) {
    const vals: string[] = [];
    for (let i = 0; i < base.keys.length; i++) vals.push(base.val[base.keys[i] as string] as string);
    head.push("Body text: " + vals.join(" · "));
    head.push("Paragraph formatting in {…} is given where it differs from the body text.");
  }
  const lines: string[] = [];
  let size = 0;
  const add = (line: string) => {
    if (size + line.length + 1 > max) return false;
    lines.push(line);
    size += line.length + 1;
    return true;
  };
  for (let i = 0; i < head.length; i++) if (!add(head[i] as string)) return lines.join("\n");
  let tableNo = 0;
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i] as OP;
    if (p.table && asTables) {
      const run = runs[tableNo] as number[];
      const t = tables[tableNo] as OT;
      tableNo++;
      let cols = 0;
      for (let r = 0; r < t.values.length; r++) cols = Math.max(cols, (t.values[r] as string[]).length);
      const info: string[] = [t.values.length + "×" + cols];
      if (t.style && t.style !== "Other") info.push(styleLabel(t.style));
      if (t.headerRows) info.push(t.headerRows + " header row");
      const block = ["[" + run[0] + "-" + run[1] + "] T" + tableNo + " table, " + info.join(", ")];
      for (let r = 0; r < t.values.length; r++) {
        const cells: string[] = [];
        const row = t.values[r] as string[];
        for (let c = 0; c < row.length; c++) cells.push(cellText(String(row[c] || "")));
        block.push("  r" + (r + 1) + ": " + cells.join(" | "));
      }
      if (!add(block.join("\n"))) return lines.join("\n");
      i = run[1] as number;
      continue;
    }
    const tag = p.table ? "(table) " : p.list ? "• " : (TAG[p.style] || "");
    const diff: string[] = [];
    if (p.format && /\S/.test(p.text) && !p.table) {
      const w = words(p.format);
      for (let j = 0; j < w.length; j++) if (base.val[(w[j] as string[])[0] as string] !== (w[j] as string[])[1]) diff.push((w[j] as string[])[1] as string);
    }
    if (!add("[" + i + "] " + tag + oneLine(p.text) + (diff.length ? " {" + diff.join(" · ") + "}" : ""))) return lines.join("\n");
  }
  return lines.join("\n");
}

export interface Outline { text: string; paragraphs: number; texts: string[]; tables: number }

/** "Heading 1" (WordApi 1.1's style name) → "Heading1", as styleBuiltIn names it. */
const styleKey = (s: string) => String(s || "").replace(/\s+/g, "");

/** The document's numbered outline, as the main app sends it; null when Word can't be read. */
export function readOutline(max: number, done: (o: Outline | null) => void) {
  const full = api13();
  Word.run((ctx) => {
    const body = ctx.document.body;
    const ps = body.paragraphs;
    const fields = ["items/text", full ? "items/styleBuiltIn" : "items/style", "items/alignment", "items/lineSpacing", "items/firstLineIndent",
      "items/leftIndent", "items/spaceBefore", "items/spaceAfter", "items/font/name", "items/font/size", "items/font/bold",
      "items/font/italic", "items/font/underline", "items/font/color"];
    if (full) fields.push("items/isListItem", "items/tableNestingLevel");
    ps.load(fields.join(","));
    const ts = full ? body.tables : null;
    if (ts) ts.load("items/nestingLevel,items/values,items/styleBuiltIn,items/headerRowCount");
    const secs = ctx.document.sections;
    secs.load("items");
    return ctx.sync().then(() => {
      let header: Word.Body | null = null;
      let footer: Word.Body | null = null;
      const first = secs.items[0];
      if (first) {
        header = first.getHeader("Primary");
        footer = first.getFooter("Primary");
        header.load("text");
        footer.load("text");
      }
      return ctx.sync().then(() => ({ header: header ? header.text : "", footer: footer ? footer.text : "" }), () => ({ header: "", footer: "" }));
    }).then((extras) => {
      const tables: OT[] = [];
      if (ts) {
        for (let i = 0; i < ts.items.length; i++) {
          const t = ts.items[i] as Word.Table;
          if (t.nestingLevel === 1) tables.push({ values: t.values || [], style: String(t.styleBuiltIn || ""), headerRows: t.headerRowCount || 0 });
        }
      }
      const items: OP[] = [];
      const texts: string[] = [];
      for (let i = 0; i < ps.items.length; i++) {
        const p = ps.items[i] as Word.Paragraph;
        const f = p.font;
        const u = f.underline as unknown as string | null;
        texts.push(p.text || "");
        items.push({
          text: p.text || "",
          style: full ? String(p.styleBuiltIn) : styleKey(p.style),
          list: full ? !!p.isListItem : false,
          table: full ? p.tableNestingLevel > 0 : false,
          format: {
            font: f.name || null, size: f.size || null,
            bold: f.bold === undefined ? null : f.bold, italic: f.italic === undefined ? null : f.italic,
            underline: u == null || u === "Mixed" ? null : u !== "None",
            color: f.color || null, alignment: p.alignment as string, lineSpacing: p.lineSpacing,
            firstLineIndent: p.firstLineIndent, leftIndent: p.leftIndent, spaceBefore: p.spaceBefore, spaceAfter: p.spaceAfter,
          },
        });
      }
      done({ text: formatOutline(items, max, tables, extras), paragraphs: items.length, texts, tables: tables.length });
    });
  }).then(null, () => done(null));
}

// ── running the actions (wordActions.ts applyWordActions) ─────────────────

/** Where each paragraph of an earlier outline is now, or -1 (wordActions.ts mapParagraphs). */
export function mapParagraphs(before: string[], now: string[]): number[] {
  let head = 0;
  while (head < before.length && head < now.length && before[head] === now[head]) head++;
  let tail = 0;
  while (tail < before.length - head && tail < now.length - head && before[before.length - 1 - tail] === now[now.length - 1 - tail]) tail++;
  const shift = now.length - before.length;
  const midEnd = before.length - tail;
  const nowMid = now.slice(head, now.length - tail);
  const out: number[] = [];
  for (let i = 0; i < before.length; i++) {
    const text = before[i] as string;
    if (i < head) out.push(i);
    else if (i >= midEnd) out.push(i + shift);
    else if (!shift) out.push(i);
    else {
      const at = nowMid.indexOf(text);
      out.push(at >= 0 && nowMid.indexOf(text, at + 1) < 0 && /\S/.test(text) ? head + at : -1);
    }
  }
  return out;
}

const ALIGN: Record<string, string> = { left: "Left", center: "Centered", right: "Right", justify: "Justified" };
const searchText = (s: string) => s.replace(/\^/g, "^^");
const MAX_PICTURE_CM = 16;

function setFont(font: Word.Font, f: FontSettings) {
  if (f.name) font.name = f.name;
  if (f.size) font.size = f.size;
  if (f.bold !== undefined) font.bold = f.bold;
  if (f.italic !== undefined) font.italic = f.italic;
  if (f.underline !== undefined) font.underline = f.underline ? "Single" : "None";
  if (f.strike !== undefined) font.strikeThrough = f.strike;
  if (f.color) font.color = f.color;
  if (f.highlight) font.highlightColor = f.highlight === "none" ? (null as unknown as string) : f.highlight;
}

function setParagraph(p: Word.Paragraph, s: ParagraphSettings) {
  if (s.alignment) p.alignment = ALIGN[s.alignment] as Word.Alignment;
  if (s.line_spacing) p.lineSpacing = 12 * s.line_spacing;
  if (s.space_before_pt !== undefined) p.spaceBefore = s.space_before_pt;
  if (s.space_after_pt !== undefined) p.spaceAfter = s.space_after_pt;
  if (s.first_line_indent_cm !== undefined) p.firstLineIndent = s.first_line_indent_cm * PT_PER_CM;
  if (s.left_indent_cm !== undefined) p.leftIndent = s.left_indent_cm * PT_PER_CM;
}

const pkg = (body: string) =>
  '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
  '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" ' +
  'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  "</Relationships></pkg:xmlData></pkg:part>" +
  '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
  '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
  body + "</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>";
const xmlText = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const field = (instr: string, placeholder: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' + instr + " </w:instrText></w:r>" +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">' + xmlText(placeholder) + "</w:t></w:r>" +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
const pageNumberXml = (align: string) => pkg('<w:p><w:pPr><w:jc w:val="' + align + '"/></w:pPr>' + field("PAGE", "1") + "</w:p>");
const tocXml = (title: string | undefined, placeholder: string) => pkg(
  (title ? '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>' + xmlText(title) + "</w:t></w:r></w:p>" : "") +
  "<w:p>" + field('TOC \\o "1-3" \\h \\z \\u', placeholder) + "</w:p>");
function captionXml(text: string, kind: string, align: string): string {
  const parts = text.split("#");
  const seq = field("SEQ " + (kind === "table" ? "Table" : "Figure") + " \\* ARABIC", "1");
  const runs: string[] = [];
  for (let i = 0; i < parts.length; i++) runs.push(parts[i] ? '<w:r><w:t xml:space="preserve">' + xmlText(parts[i] as string) + "</w:t></w:r>" : "");
  return pkg('<w:p><w:pPr><w:pStyle w:val="Caption"/><w:jc w:val="' + align + '"/></w:pPr>' + runs.join(seq) + "</w:p>");
}

interface Failure { qlCode: ActionError }
const fail = (code: ActionError): Failure => ({ qlCode: code });

export interface ApplyOpts {
  outlineParagraphs?: number;
  outlineTexts?: string[];
  outlineTables?: number;
  /** Pictures attached in the conversation, by file name (base64 without the data: prefix). */
  images: Record<string, string>;
  tocPlaceholder: string;
}

/** Run an answer's actions in order, each with its own result; one failing doesn't stop the rest. */
export function applyActions(actions: WordAction[], opts: ApplyOpts, done: (results: ActionResult[] | null) => void) {
  const full = api13();
  const results: ActionResult[] = [];
  Word.run((ctx) => {
    const doc = ctx.document;
    const body = doc.body;
    const outline = body.paragraphs;
    outline.load(full ? "items/text,items/tableNestingLevel" : "items/text");
    const allTables = full ? body.tables : null;
    if (allTables) allTables.load("items/nestingLevel,items/rowCount,items/values");

    /** A promise that fails with `err` once the queue is synced: how a step reports a failure. */
    const reject = (err: unknown): P => ctx.sync().then(() => { throw err; });

    return ctx.sync().then(() => {
      const snapshot = outline.items;
      const nowTexts: string[] = [];
      for (let i = 0; i < snapshot.length; i++) nowTexts.push((snapshot[i] as Word.Paragraph).text || "");
      const same = opts.outlineParagraphs === undefined || opts.outlineParagraphs === snapshot.length;
      const where = opts.outlineTexts && opts.outlineTexts.length === (opts.outlineParagraphs === undefined ? opts.outlineTexts.length : opts.outlineParagraphs)
        ? mapParagraphs(opts.outlineTexts, nowTexts) : null;
      const locate = (n: number): number | null => {
        if (where) return n >= 0 && n < where.length ? where[n] as number : n;
        return same ? n : null;
      };
      const span = (from: number, to: number): Word.Paragraph[] => {
        if (from < 0 || to < from) throw fail("notFound");
        const a = locate(from);
        const b = locate(to);
        if (a === null || b === null || a < 0 || b < 0 || b - a !== to - from) throw fail("changed");
        const ps = snapshot.slice(a, b + 1);
        if (ps.length !== to - from + 1) throw fail("notFound");
        return ps;
      };
      const paragraphAt = (n: number | undefined): Word.Paragraph => span(n === undefined ? -1 : n, n === undefined ? -1 : n)[0] as Word.Paragraph;
      const tableSnapshot: Word.Table[] = [];
      if (allTables) for (let i = 0; i < allTables.items.length; i++) if ((allTables.items[i] as Word.Table).nestingLevel === 1) tableSnapshot.push(allTables.items[i] as Word.Table);
      const sameTables = opts.outlineTables === undefined || opts.outlineTables === tableSnapshot.length;
      const tableAt = (n: number): { table: Word.Table; values: string[][] } => {
        if (!full) throw fail("unsupported");
        if (!sameTables) throw fail("changed");
        const table = tableSnapshot[n - 1];
        if (!table) throw fail("notFound");
        return { table, values: table.values || [] };
      };
      const cellExists = (values: string[][], row: number, column: number) => {
        if (row < 1 || column < 1 || row > values.length || column > ((values[row - 1] || []) as string[]).length) throw fail("notFound");
      };
      const noTableParagraphs = (ps: Word.Paragraph[]) => {
        if (!full) return;
        for (let i = 0; i < ps.length; i++) if ((ps[i] as Word.Paragraph).tableNestingLevel > 0) throw fail("unsupported");
      };

      /** Occurrences of a text in the scope; onlyFirst when the action wants one place by default. */
      const findRanges = (find: string, scope: FindScope & { match_case?: boolean; whole_word?: boolean }, onlyFirst: boolean, then: (rs: Word.Range[]) => P): P => {
        let area: Word.Body | Word.Range = body;
        if (scope.in_paragraphs) {
          const ps = span(scope.in_paragraphs.from, scope.in_paragraphs.to);
          area = (ps[0] as Word.Paragraph).getRange("Whole").expandTo((ps[ps.length - 1] as Word.Paragraph).getRange("Whole"));
        }
        const found = area.search(searchText(find), { matchCase: !!scope.match_case, matchWholeWord: !!scope.whole_word });
        found.load("items");
        return ctx.sync().then(() => {
          if (scope.occurrence) {
            const r = found.items[scope.occurrence - 1];
            if (!r) throw fail("notFound");
            return then([r]);
          }
          if (!found.items.length) throw fail("notFound");
          return then(onlyFirst ? [found.items[0] as Word.Range] : found.items);
        });
      };

      /** The paragraphs and ranges a target stands for, looked up now. */
      const resolve = (t: Target, then: (ps: Word.Paragraph[], ranges: Array<Word.Range | Word.Paragraph>) => P): P => {
        if (t.type === "paragraphs") {
          const ps = span(t.from, t.to);
          return then(ps, ps);
        }
        if (t.type === "selection") {
          const sel = doc.getSelection();
          const ps = sel.paragraphs;
          sel.load("text");
          ps.load("items");
          return ctx.sync().then(() => {
            if (!/\S/.test(sel.text || "")) throw fail("noSelection");
            return then(ps.items, [sel]);
          });
        }
        if (t.type === "document") {
          const ps = body.paragraphs;
          ps.load("items");
          return ctx.sync().then(() => then(ps.items, [body.getRange("Whole")]));
        }
        if (t.type === "style") {
          const ps = body.paragraphs;
          ps.load(full ? "items/styleBuiltIn,items/isListItem" : "items/style");
          return ctx.sync().then(() => {
            const want = t.style;
            const list = want === "ListBullet" || want === "ListNumber";
            if (list && !full) throw fail("unsupported");
            const items: Word.Paragraph[] = [];
            for (let i = 0; i < ps.items.length; i++) {
              const p = ps.items[i] as Word.Paragraph;
              if (list ? p.isListItem : (full ? String(p.styleBuiltIn) : styleKey(p.style)) === want) items.push(p);
            }
            if (!items.length) throw fail("notFound");
            return then(items, items);
          });
        }
        const found = body.search(searchText(t.text), { matchCase: !!t.match_case });
        found.load("items");
        return ctx.sync().then(() => {
          if (!found.items.length) throw fail("notFound");
          const firsts: Word.Paragraph[] = [];
          for (let i = 0; i < found.items.length; i++) firsts.push((found.items[i] as Word.Range).paragraphs.getFirst());
          return then(firsts, found.items);
        });
      };

      /** Markdown as Word content at a place (insert_content, replace_paragraphs with structure). */
      const insertMd = (markdown: string, at: Word.Body | Word.Range | Word.Paragraph, loc: "Before" | "After" | "Start" | "End" | "Replace"): P => {
        const html = mdToWordHtml(markdown);
        if (!html) return ctx.sync();
        // A paragraph takes HTML only in its place (Replace/Start/End): next to it goes a new paragraph first.
        if (loc === "Before" || loc === "After") (at as Word.Paragraph).insertParagraph("", loc).insertHtml(html, "Replace");
        else (at as Word.Range).insertHtml(html, loc as Word.InsertLocation);
        return ctx.sync();
      };

      const run = (a: WordAction): P | number | void => {
        switch (a.tool) {
          case "insert_content": {
            if (a.position === "after_paragraph") return insertMd(a.markdown, paragraphAt(a.paragraph), "After");
            if (a.position === "before_paragraph") return insertMd(a.markdown, paragraphAt(a.paragraph), "Before");
            if (a.position === "start") return insertMd(a.markdown, body, "Start");
            if (a.position === "end") return insertMd(a.markdown, body, "End");
            const sel = doc.getSelection();
            if (a.position === "replace_selection") {
              sel.load("text");
              return ctx.sync().then(() => {
                if (!/\S/.test(sel.text || "")) throw fail("noSelection");
                return insertMd(a.markdown, sel, "Replace");
              });
            }
            return insertMd(a.markdown, sel.paragraphs.getLast(), "After");
          }
          case "replace_text":
            return findRanges(a.find, a, false, (rs) => {
              for (let i = 0; i < rs.length; i++) (rs[i] as Word.Range).insertText(a.replace, "Replace");
              return ctx.sync().then(() => rs.length);
            });
          case "format_text":
            return resolve(a.target, (ps, ranges) => {
              if (a.font) for (let i = 0; i < ranges.length; i++) setFont((ranges[i] as Word.Range).font, a.font);
              if (a.paragraph) for (let i = 0; i < ps.length; i++) setParagraph(ps[i] as Word.Paragraph, a.paragraph);
              return ctx.sync().then(() => ranges.length);
            });
          case "apply_style":
            return resolve(a.target, (ps) => {
              if (!full) throw fail("unsupported");
              if (a.style === "ListBullet" || a.style === "ListNumber") {
                const first = ps[0] as Word.Paragraph;
                const list = first.startNewList();
                list.load("id");
                return ctx.sync().then(() => {
                  for (let i = 1; i < ps.length; i++) (ps[i] as Word.Paragraph).attachToList(list.id, 0);
                  if (a.style === "ListNumber") list.setLevelNumbering(0, "Arabic", [0, "."]);
                  else list.setLevelBullet(0, "Solid");
                  return ctx.sync().then(() => ps.length);
                });
              }
              for (let i = 0; i < ps.length; i++) (ps[i] as Word.Paragraph).styleBuiltIn = a.style as Word.BuiltInStyleName;
              return ctx.sync().then(() => ps.length);
            });
          case "format_tables": {
            if (!full) throw fail("unsupported");
            const style = (list: Word.Table[]): P => {
              if (!list.length) throw fail("notFound");
              for (let i = 0; i < list.length; i++) {
                const t = list[i] as Word.Table;
                if (a.style) t.styleBuiltIn = a.style as Word.BuiltInStyleName;
                if (a.header_row !== undefined) {
                  t.headerRowCount = a.header_row ? 1 : 0;
                  t.rows.getFirst().font.bold = a.header_row;
                }
                if (a.fit === "window") t.autoFitWindow();
                if (a.alignment) t.alignment = ALIGN[a.alignment] as Word.Alignment;
              }
              return ctx.sync().then(() => list.length);
            };
            if (a.which === "table") return style([tableAt(a.table || 0).table]);
            const tables = a.which === "selection" ? doc.getSelection().tables : body.tables;
            tables.load("items");
            return ctx.sync().then(() => style(tables.items));
          }
          case "header_footer": {
            if (a.page_numbers === "none") throw fail("unsupported");
            const secs = doc.sections;
            secs.load("items");
            return ctx.sync().then(() => {
              for (let i = 0; i < secs.items.length; i++) {
                const sec = secs.items[i] as Word.Section;
                const header = sec.getHeader("Primary");
                const footer = sec.getFooter("Primary");
                if (a.header !== undefined) header.insertText(a.header, "Replace");
                if (a.footer !== undefined) footer.insertText(a.footer, "Replace");
                if (a.page_numbers) (a.page_numbers === "header_right" ? header : footer).insertOoxml(pageNumberXml(a.page_numbers === "footer_center" ? "center" : "right"), "End");
              }
              return ctx.sync().then(() => secs.items.length);
            });
          }
          case "insert_break": {
            const type = (a.kind === "page" ? "Page" : "SectionNext") as Word.BreakType;
            if (a.position === "end") body.insertBreak(type, "End");
            else doc.getSelection().paragraphs.getLast().getRange("End").insertBreak(type, "After");
            return ctx.sync();
          }
          case "insert_toc": {
            const xml = tocXml(a.title, opts.tocPlaceholder);
            if (a.position === "start") body.insertOoxml(xml, "Start");
            else doc.getSelection().paragraphs.getLast().insertParagraph("", "After").insertOoxml(xml, "Replace");
            return ctx.sync();
          }
          case "clean_up": {
            let n = 0;
            const replaceAll = (find: string, by: string, pass: number): P => {
              const found = body.search(find);
              found.load("items");
              return ctx.sync().then(() => {
                if (!found.items.length || pass >= 6) return ctx.sync();
                for (let i = 0; i < found.items.length; i++) (found.items[i] as Word.Range).insertText(by, "Replace");
                n += found.items.length;
                return ctx.sync().then(() => replaceAll(find, by, pass + 1));
              });
            };
            let chain: P = ctx.sync();
            if (a.tabs_to_spaces) chain = chain.then(() => replaceAll("^t", " ", 0));
            if (a.double_spaces) chain = chain.then(() => replaceAll("  ", " ", 0));
            if (a.empty_paragraphs) {
              chain = chain.then(() => {
                const ps = body.paragraphs;
                ps.load(full ? "items/text,items/tableNestingLevel" : "items/text");
                return ctx.sync().then(() => {
                  const empty: Word.Paragraph[] = [];
                  for (let i = 0; i < ps.items.length - 1; i++) {
                    const p = ps.items[i] as Word.Paragraph;
                    if (p.text === "" && (!full || p.tableNestingLevel === 0)) empty.push(p);
                  }
                  const pics: Word.InlinePictureCollection[] = [];
                  for (let i = 0; i < empty.length; i++) {
                    const c = (empty[i] as Word.Paragraph).inlinePictures;
                    c.load("items");
                    pics.push(c);
                  }
                  return ctx.sync().then(() => {
                    for (let i = 0; i < empty.length; i++) {
                      if (!(pics[i] as Word.InlinePictureCollection).items.length) {
                        (empty[i] as Word.Paragraph).delete();
                        n++;
                      }
                    }
                    return ctx.sync();
                  });
                });
              });
            }
            return chain.then(() => n);
          }
          case "edit_table_cells": {
            const ta = tableAt(a.table);
            for (let i = 0; i < a.cells.length; i++) cellExists(ta.values, (a.cells[i] as { row: number }).row, (a.cells[i] as { column: number }).column);
            for (let i = 0; i < a.cells.length; i++) {
              const c = a.cells[i] as { row: number; column: number; text?: string; bold?: boolean; shading?: string; align?: string };
              const cell = ta.table.getCell(c.row - 1, c.column - 1);
              if (c.text !== undefined) cell.value = c.text;
              if (c.bold !== undefined) cell.body.font.bold = c.bold;
              if (c.shading) cell.shadingColor = c.shading;
              if (c.align) cell.horizontalAlignment = ALIGN[c.align] as Word.Alignment;
            }
            return ctx.sync().then(() => a.cells.length);
          }
          case "edit_table_rows": {
            const ta = tableAt(a.table);
            const count = (a.values && a.values.length) || a.count || 1;
            if (a.action === "delete") {
              if (a.row < 1 || a.row + count - 1 > ta.values.length) throw fail("notFound");
              if (count >= ta.values.length) ta.table.delete();
              else ta.table.deleteRows(a.row - 1, count);
              return ctx.sync().then(() => count);
            }
            if (a.row < 1 || a.row > ta.values.length) throw fail("notFound");
            const rows = ta.table.rows;
            rows.load("items");
            return ctx.sync().then(() => {
              const row = rows.items[a.row - 1];
              if (row) row.insertRows(a.position === "before" ? "Before" : "After", count, a.values);
              return ctx.sync().then(() => count);
            });
          }
          case "edit_table_columns": {
            const ta = tableAt(a.table);
            let cols = 0;
            for (let i = 0; i < ta.values.length; i++) cols = Math.max(cols, (ta.values[i] as string[]).length);
            const count = a.count || (a.values && a.values[0] && a.values[0].length) || 1;
            if (a.column < 1 || a.column > cols) throw fail("notFound");
            if (a.action === "delete") {
              if (a.column + count - 1 > cols) throw fail("notFound");
              if (count >= cols) ta.table.delete();
              else ta.table.deleteColumns(a.column - 1, count);
            } else {
              ta.table.getCell(0, a.column - 1).insertColumns(a.position === "before" ? "Before" : "After", count, a.values);
            }
            return ctx.sync().then(() => count);
          }
          case "delete_table":
            tableAt(a.table).table.delete();
            return ctx.sync();
          case "replace_paragraphs": {
            const ps = span(a.from, a.to);
            noTableParagraphs(ps);
            const md = a.markdown;
            // Plain lines are written into the old paragraphs, which keep their own style and formatting.
            const lines = md.replace(/\r\n?/g, "\n").split(/\n+/);
            let plain = true;
            for (let i = 0; i < lines.length; i++) {
              if (/^\s*(#{1,6}\s|[-*\u2022\u2013]\s|\d{1,3}[.)]\s|\||\^\^|>>)/.test(lines[i] as string) || /\*|`/.test(lines[i] as string)) plain = false;
            }
            const texts: string[] = [];
            for (let i = 0; i < lines.length; i++) if (/\S/.test(lines[i] as string)) texts.push((lines[i] as string).replace(/^\s+|\s+$/g, ""));
            if (!texts.length) throw fail("failed");
            if (plain) {
              let last = ps[0] as Word.Paragraph;
              for (let i = 0; i < texts.length; i++) {
                const p = i < ps.length ? ps[i] as Word.Paragraph : last.insertParagraph("", "After");
                last = p;
                p.insertText(texts[i] as string, "Replace");
              }
              for (let i = texts.length; i < ps.length; i++) (ps[i] as Word.Paragraph).delete();
              return ctx.sync().then(() => ps.length);
            }
            const anchor = (ps[0] as Word.Paragraph).insertParagraph("", "Before");
            for (let i = 0; i < ps.length; i++) (ps[i] as Word.Paragraph).delete();
            return insertMd(md, anchor, "Replace").then(() => ps.length);
          }
          case "delete_paragraphs": {
            const ps = span(a.from, a.to);
            noTableParagraphs(ps);
            for (let i = 0; i < ps.length; i++) (ps[i] as Word.Paragraph).delete();
            return ctx.sync().then(() => ps.length);
          }
          case "insert_image": {
            if (!has("WordApi", "1.2")) throw fail("unsupported");
            const data = opts.images[a.image];
            if (!data) throw fail("notFound");
            const anchor = a.position === "after_paragraph" ? paragraphAt(a.paragraph)
              : a.position === "end" ? body.paragraphs.getLast() : doc.getSelection().paragraphs.getLast();
            const p = anchor.insertParagraph("", "After");
            p.leftIndent = 0;
            p.firstLineIndent = 0;
            p.alignment = ALIGN[a.align || "center"] as Word.Alignment;
            const pic = p.insertInlinePictureFromBase64(data, "Start");
            pic.load("width");
            return ctx.sync().then(() => {
              pic.lockAspectRatio = true;
              const want = a.width_cm ? a.width_cm * PT_PER_CM : Math.min(pic.width, MAX_PICTURE_CM * PT_PER_CM);
              if (want !== pic.width) pic.width = want;
              return ctx.sync();
            });
          }
          case "resize_images": {
            const pics = a.which === "selection" ? doc.getSelection().inlinePictures : body.inlinePictures;
            pics.load("items/width");
            return ctx.sync().then(() => {
              if (!pics.items.length) throw fail("notFound");
              let n = 0;
              for (let i = 0; i < pics.items.length; i++) {
                const pic = pics.items[i] as Word.InlinePicture;
                const want = a.width_cm ? a.width_cm * PT_PER_CM
                  : a.max_width_cm && pic.width > a.max_width_cm * PT_PER_CM ? a.max_width_cm * PT_PER_CM : null;
                if (want === null) continue;
                pic.lockAspectRatio = true;
                pic.width = want;
                n++;
              }
              return ctx.sync().then(() => n);
            });
          }
          case "add_link":
            if (!full) throw fail("unsupported");
            return findRanges(a.find, a, false, (rs) => {
              for (let i = 0; i < rs.length; i++) (rs[i] as Word.Range).hyperlink = a.url;
              return ctx.sync().then(() => rs.length);
            });
          case "list_level":
            if (!full) throw fail("unsupported");
            return resolve(a.target, (ps) => {
              for (let i = 0; i < ps.length; i++) (ps[i] as Word.Paragraph).load("isListItem");
              return ctx.sync().then(() => {
                const items: Word.Paragraph[] = [];
                for (let i = 0; i < ps.length; i++) if ((ps[i] as Word.Paragraph).isListItem) items.push(ps[i] as Word.Paragraph);
                if (!items.length) throw fail("notFound");
                for (let i = 0; i < items.length; i++) (items[i] as Word.Paragraph).listItem.level = a.level - 1;
                return ctx.sync().then(() => items.length);
              });
            });
          case "table_borders": {
            const ta = tableAt(a.table);
            const border = ta.table.getBorder((a.where === "all" ? "All" : a.where === "outside" ? "Outside" : "Inside") as Word.BorderLocation);
            border.type = (a.style === "none" ? "None" : a.style === "double" ? "Double" : "Single") as Word.BorderType;
            if (a.style !== "none") {
              if (a.width_pt) border.width = a.width_pt;
              if (a.color) border.color = a.color;
            }
            return ctx.sync();
          }
          case "insert_caption": {
            const loc = a.position === "above" ? "Before" : "After";
            const p = a.kind === "table" && a.table !== undefined
              ? tableAt(a.table).table.insertParagraph("", loc)
              : paragraphAt(a.paragraph).insertParagraph("", loc);
            p.insertOoxml(captionXml(a.text, a.kind, a.align || (a.kind === "table" ? "right" : "center")), "Replace");
            return ctx.sync();
          }
          // Comments, footnotes, tracked changes, merged cells, page setup and text columns need
          // WordApi 1.4+ or WordApiDesktop: Word 2016/2019 has neither.
          default:
            throw fail("unsupported");
        }
      };

      const one = (i: number): P => {
        if (i >= actions.length) return ctx.sync();
        let p: P;
        try {
          const out = run(actions[i] as WordAction);
          p = out && typeof (out as P).then === "function" ? out as P : ctx.sync().then(() => out);
        } catch (e) {
          p = reject(e);
        }
        return p.then((count) => {
          results.push(typeof count === "number" ? { ok: true, count } : { ok: true });
        }, (err) => {
          const code = err && (err as Failure).qlCode;
          results.push({ ok: false, error: code || "failed" });
        }).then(() => one(i + 1));
      };
      return one(0);
    });
  }).then(() => done(results), () => done(results.length ? fillFailed(results, actions.length) : null));
}

function fillFailed(results: ActionResult[], total: number): ActionResult[] {
  const out = results.slice();
  while (out.length < total) out.push({ ok: false, error: "failed" });
  return out;
}

// ── the card (ActionsCard.tsx) ────────────────────────────────────────────
const styleName = (s: string) => s.replace(/([a-z])([A-Z0-9])/g, "$1 $2");
const quote = (s: string) => "«" + (s.length > 40 ? s.slice(0, 40) + "…" : s) + "»";

function target(t: T, x: Target): string {
  switch (x.type) {
    case "selection": return t("chat.act.t.selection");
    case "document": return t("chat.act.t.document");
    case "paragraphs": return x.from === x.to ? t("chat.act.t.paragraph", { n: x.from + 1 }) : t("chat.act.t.paragraphs", { from: x.from + 1, to: x.to + 1 });
    case "text": return quote(x.text);
    default: return t("chat.act.t.style", { style: styleName((x as { style: string }).style) });
  }
}

export function describeAction(t: T, a: WordAction): string {
  switch (a.tool) {
    case "insert_content": return t("chat.act.insert." + a.position, { n: (a.paragraph || 0) + 1 });
    case "replace_text": return a.replace ? t("chat.act.replace", { find: quote(a.find), replace: quote(a.replace) }) : t("chat.act.delete", { find: quote(a.find) });
    case "format_text": return t("chat.act.format", { target: target(t, a.target) });
    case "apply_style": return t("chat.act.style", { style: styleName(a.style), target: target(t, a.target) });
    case "format_tables": return a.which === "table" ? t("chat.act.tableFormat", { n: a.table || "?" }) : t("chat.act.tables");
    case "page_setup": return t("chat.act.page");
    case "header_footer": return t(a.page_numbers && a.page_numbers !== "none" ? "chat.act.pageNumbers" : "chat.act.headerFooter");
    case "insert_break": return t(a.kind === "page" ? "chat.act.pageBreak" : "chat.act.sectionBreak");
    case "insert_toc": return t("chat.act.toc");
    case "add_comment": return t("chat.act.comment", { find: quote(a.find) });
    case "clean_up": return t("chat.act.cleanup");
    case "track_changes": return t(a.on ? "chat.act.trackOn" : "chat.act.trackOff");
    case "edit_table_cells": return t("chat.act.tableCells", { n: a.table, count: a.cells.length });
    case "edit_table_rows": return t(a.action === "insert" ? "chat.act.tableRowsInsert" : "chat.act.tableRowsDelete", { n: a.table });
    case "edit_table_columns": return t(a.action === "insert" ? "chat.act.tableColsInsert" : "chat.act.tableColsDelete", { n: a.table });
    case "merge_table_cells": return t("chat.act.tableMerge", { n: a.table });
    case "delete_table": return t("chat.act.tableDelete", { n: a.table });
    case "replace_paragraphs": return t("chat.act.replaceParagraphs", { target: target(t, { type: "paragraphs", from: a.from, to: a.to }) });
    case "delete_paragraphs": return t("chat.act.deleteParagraphs", { target: target(t, { type: "paragraphs", from: a.from, to: a.to }) });
    case "insert_image": return t("chat.act.image", { name: a.image });
    case "resize_images": return t("chat.act.resizeImages");
    case "add_footnote": return t("chat.act.footnote", { find: quote(a.find) });
    case "add_link": return t("chat.act.link", { find: quote(a.find) });
    case "list_level": return t("chat.act.listLevel", { level: a.level, target: target(t, a.target) });
    case "text_columns": return t("chat.act.columns", { count: a.count });
    case "table_borders": return t("chat.act.tableBorders", { n: a.table });
    case "insert_caption": return t("chat.act.caption", { text: quote(a.text.replace(/#/g, "1")) });
    case "review_changes": return t(a.action === "accept_all" ? "chat.act.acceptAll" : "chat.act.rejectAll");
    case "reply_comment": return t("chat.act.replyComment", { n: a.comment });
    case "resolve_comment": return t("chat.act.resolveComment", { n: a.comment });
    default: return (a as { tool: string }).tool;
  }
}

/** Keep only well-formed actions of the kinds this pane knows (the server checks them too). */
export function readActions(raw: unknown): WordAction[] {
  const out: WordAction[] = [];
  if (!raw || Object.prototype.toString.call(raw) !== "[object Array]") return out;
  const list = raw as unknown[];
  for (let i = 0; i < list.length; i++) {
    const a = list[i] as { tool?: unknown } | null;
    if (a && typeof a === "object" && typeof a.tool === "string") out.push(a as WordAction);
  }
  return out;
}

/** The card under an answer: each change with its result, then a summary (or Apply when not run yet). */
export function cardHtml(
  t: T, esc: (s: string) => string, icon: (name: string, size: number, duo?: boolean) => string,
  actions: WordAction[], results: ActionResult[] | undefined, applying: boolean, index: number,
): string {
  let h = '<div class="ql-xa"><div class="ql-xa-h">' + icon("MagicWand", 14) + esc(t("chat.act.title", { count: actions.length })) + '</div><ol class="ql-xa-l">';
  let ok = 0;
  for (let i = 0; i < actions.length; i++) {
    const r = results ? results[i] : undefined;
    if (r && r.ok) ok++;
    const res = !r ? "" : r.ok
      ? (r.count !== undefined ? t("chat.act.doneCount", { count: r.count }) : t("chat.act.done"))
      : t("chat.act.err." + (r.error || "failed"));
    h += '<li class="' + (r ? (r.ok ? "ok" : "fail") : "") + '"><span class="ql-xa-ic">' +
      icon(r ? (r.ok ? "CheckCircle" : "WarningCircle") : "MagicWand", 14) + '</span><span class="ql-xa-t">' +
      esc(describeAction(t, actions[i] as WordAction)) + (res ? "<i>" + esc(res) + "</i>" : "") + "</span></li>";
  }
  h += "</ol>";
  if (results) {
    h += '<div class="ql-xa-f"><span>' + esc(t("chat.act.applied", { ok, total: actions.length })) + '</span><span class="ql-xa-hint">' + esc(t("chat.act.undo")) + "</span></div>";
  } else if (applying) {
    h += '<div class="ql-xa-f"><span class="ql-xa-hint">' + esc(t("chat.act.applying")) + "</span></div>";
  } else {
    h += '<button type="button" class="ql-btn ql-xa-go" data-apply="' + index + '">' + icon("CheckCircle", 14) + esc(t("chat.act.apply")) + "</button>";
  }
  return h + "</div>";
}

/** The card's look (qalam.css .chat-acts), in CSS Internet Explorer 11 reads. */
export const CARD_CSS = [
  ".ql-xa{margin-top:8px;padding:9px 10px;border:1px solid #dff58f;border-radius:12px;background:#f4fcdb;white-space:normal}",
  ".ql-xa-h{font-size:12px;font-weight:700;color:#4f6b00}",
  ".ql-xa-h .ql-ic{margin:-2px 6px 0 0}",
  ".ql-xa-l{margin:7px 0 8px;padding:0;list-style:none}",
  ".ql-xa-l li{position:relative;margin:0 0 4px;padding-left:27px;min-height:20px;font-size:12.5px;line-height:1.4;color:#4b5160}",
  ".ql-xa-ic{position:absolute;left:0;top:0;width:20px;height:20px;border-radius:6px;background:#fff;color:#4f6b00;text-align:center;line-height:20px}",
  ".ql-xa-ic .ql-ic{margin:0;vertical-align:middle}",
  ".ql-xa-l li.ok .ql-xa-ic{color:#2f9e44}",
  ".ql-xa-l li.fail .ql-xa-ic{color:#c92a2a}",
  ".ql-xa-t{word-wrap:break-word}",
  ".ql-xa-t i{margin-left:6px;font-style:normal;font-size:11.5px;color:#8b919a}",
  ".ql-xa-f{font-size:12px;font-weight:600;color:#4b5160}",
  ".ql-xa-f span{display:block}",
  ".ql-xa-hint{font-weight:400;color:#8b919a}",
  ".ql-xa-go{height:30px;margin:0;padding:0 12px;font-size:12px;line-height:30px}",
].join("");
