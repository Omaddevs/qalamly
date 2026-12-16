// Document actions proposed by the chat (backend/src/ai/wordTools.ts) and run here, in Word,
// once the user presses Apply. All actions of one answer run in a single Word.run, in order:
// paragraphs named by outline number are looked up before anything changes, so later inserts
// don't move them. Each action reports its own result; one failing doesn't stop the rest.

import { parseTemplateMarkdown, spansText, type DocBlock, type Span } from "../../modules/templates/docx/blocks";
import { guardWrite } from "./writeGuard";
import { topLevelTables } from "./document";

export type ParagraphStyle =
  | "Normal" | "Title" | "Subtitle" | "Heading1" | "Heading2" | "Heading3" | "Heading4" | "Quote" | "IntenseQuote"
  | "ListBullet" | "ListNumber";

export type Target =
  | { type: "selection" }
  | { type: "document" }
  | { type: "paragraphs"; from: number; to: number }
  | { type: "text"; text: string; match_case?: boolean }
  | { type: "style"; style: ParagraphStyle };

export interface FontSettings {
  name?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean;
  color?: string; highlight?: string; all_caps?: boolean;
}
export interface ParagraphSettings {
  alignment?: "left" | "center" | "right" | "justify";
  line_spacing?: number; space_before_pt?: number; space_after_pt?: number;
  first_line_indent_cm?: number; left_indent_cm?: number;
}

export type WordAction =
  | { tool: "insert_content"; markdown: string; position: "cursor" | "replace_selection" | "start" | "end" }
  | { tool: "replace_text"; find: string; replace: string; match_case?: boolean; whole_word?: boolean }
  | { tool: "format_text"; target: Target; font?: FontSettings; paragraph?: ParagraphSettings }
  | { tool: "apply_style"; target: Target; style: ParagraphStyle }
  | { tool: "format_tables"; which: "all" | "selection" | "table"; table?: number; style?: string; header_row?: boolean; fit?: "window"; alignment?: "left" | "center" | "right" }
  | { tool: "page_setup"; orientation?: "portrait" | "landscape"; paper?: string; margins_cm?: { top: number; bottom: number; left: number; right: number } }
  | { tool: "header_footer"; header?: string; footer?: string; page_numbers?: "none" | "footer_center" | "footer_right" | "header_right" }
  | { tool: "insert_break"; kind: "page" | "section"; position: "cursor" | "end" }
  | { tool: "insert_toc"; position: "cursor" | "start"; title?: string }
  | { tool: "add_comment"; find: string; comment: string }
  | { tool: "clean_up"; empty_paragraphs?: boolean; double_spaces?: boolean; tabs_to_spaces?: boolean }
  | { tool: "track_changes"; on: boolean }
  | { tool: "edit_table_cells"; table: number; cells: TableCellEdit[] }
  | { tool: "edit_table_rows"; table: number; action: "insert" | "delete"; row: number; count?: number; position?: "before" | "after"; values?: string[][] }
  | { tool: "edit_table_columns"; table: number; action: "insert" | "delete"; column: number; count?: number; position?: "before" | "after"; values?: string[][] }
  | { tool: "merge_table_cells"; table: number; from_row: number; from_column: number; to_row: number; to_column: number }
  | { tool: "delete_table"; table: number };

/** Rows and columns count from 1, as the outline shows them. */
export interface TableCellEdit {
  row: number; column: number; text?: string; bold?: boolean; shading?: string; align?: "left" | "center" | "right";
}

const TOOLS = new Set<WordAction["tool"]>([
  "insert_content", "replace_text", "format_text", "apply_style", "format_tables", "page_setup",
  "header_footer", "insert_break", "insert_toc", "add_comment", "clean_up", "track_changes",
  "edit_table_cells", "edit_table_rows", "edit_table_columns", "merge_table_cells", "delete_table",
]);

/** Keep only well-formed actions of known kinds (the server checks them too). */
export function readActions(raw: unknown): WordAction[] {
  if (!Array.isArray(raw)) return [];
  return raw.filter((a): a is WordAction =>
    !!a && typeof a === "object" && TOOLS.has((a as { tool?: unknown }).tool as WordAction["tool"]));
}

export type ActionError = "notFound" | "unsupported" | "changed" | "noSelection" | "failed";
export interface ActionResult {
  ok: boolean;
  /** How many places changed, where that is countable. */
  count?: number;
  error?: ActionError;
}

/** Thrown inside an action to report a specific failure. */
class ActionFailure extends Error {
  constructor(public readonly code: ActionError) {
    super(code);
  }
}

export interface ApplyOptions {
  /** Paragraph count of the outline the answer was based on: index targets need the same document. */
  outlineParagraphs?: number;
  /** Top-level table count of that outline: table numbers need the same tables. */
  outlineTables?: number;
  /** Placeholder text of a new table of contents, shown until Word updates it. */
  tocPlaceholder: string;
}

// ── Helpers ───────────────────────────────────────────────────────────────────

const PT_PER_CM = 72 / 2.54;
const ALIGN = { left: "Left", center: "Centered", right: "Right", justify: "Justified" } as const;

const supports = (set: string, v: string) =>
  typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported(set, v) === true;

/** Word's search treats ^ as a special character. */
const searchText = (s: string) => s.replace(/\^/g, "^^");

function setFont(font: Word.Font, f: FontSettings) {
  if (f.name) font.name = f.name;
  if (f.size) font.size = f.size;
  if (f.bold !== undefined) font.bold = f.bold;
  if (f.italic !== undefined) font.italic = f.italic;
  if (f.underline !== undefined) font.underline = f.underline ? "Single" : "None";
  if (f.strike !== undefined) font.strikeThrough = f.strike;
  if (f.color) font.color = f.color;
  if (f.highlight) font.highlightColor = f.highlight === "none" ? (null as unknown as string) : f.highlight;
  if (f.all_caps !== undefined && supports("WordApiDesktop", "1.1")) font.allCaps = f.all_caps;
}

function setParagraph(p: Word.Paragraph, s: ParagraphSettings) {
  if (s.alignment) p.alignment = ALIGN[s.alignment];
  if (s.line_spacing) p.lineSpacing = 12 * s.line_spacing;
  if (s.space_before_pt !== undefined) p.spaceBefore = s.space_before_pt;
  if (s.space_after_pt !== undefined) p.spaceAfter = s.space_after_pt;
  if (s.first_line_indent_cm !== undefined) p.firstLineIndent = s.first_line_indent_cm * PT_PER_CM;
  if (s.left_indent_cm !== undefined) p.leftIndent = s.left_indent_cm * PT_PER_CM;
}

function writeSpans(p: Word.Paragraph, spans: readonly Span[]) {
  for (const s of spans) {
    // Set every run explicitly: text added at a paragraph's end takes the previous run's format.
    const r = p.insertText(s.text, "End");
    r.font.bold = !!s.bold;
    r.font.italic = !!s.italic;
  }
}

/** Hanging indent of list items written by insert_content (points). */
const LIST_INDENT = 18;
const HEADING = ["Heading1", "Heading2", "Heading3", "Heading3"] as const;

/**
 * Write blocks after `anchor`. With `reuse`, the (empty) anchor itself takes the first block.
 * Returns the last paragraph written.
 */
async function writeBlocks(context: Word.RequestContext, anchor: Word.Paragraph, reuse: boolean, blocks: readonly DocBlock[]): Promise<Word.Paragraph> {
  let last = anchor;
  let take = reuse;
  const next = (): Word.Paragraph => {
    const p = take ? last : last.insertParagraph("", "After");
    take = false;
    last = p;
    p.styleBuiltIn = Word.BuiltInStyleName.normal;
    p.leftIndent = 0;
    p.firstLineIndent = 0;
    return p;
  };
  for (const b of blocks) {
    if (b.type === "heading") {
      const p = next();
      p.styleBuiltIn = HEADING[b.level];
      writeSpans(p, b.spans.map((s) => ({ ...s, bold: undefined })));
    } else if (b.type === "paragraph") {
      const p = next();
      if (b.align) p.alignment = b.align === "center" ? "Centered" : "Right";
      writeSpans(p, b.spans);
    } else if (b.type === "list") {
      b.items.forEach((item, i) => {
        const p = next();
        p.leftIndent = LIST_INDENT;
        p.firstLineIndent = -LIST_INDENT;
        writeSpans(p, [{ text: b.ordered ? `${i + 1}.\t` : "•\t" }, ...item]);
      });
    } else {
      const values = b.rows.map((r) => r.map(spansText));
      const cols = values[0]?.length ?? 0;
      if (!values.length || !cols) continue;
      // A table hangs off a paragraph; an unused empty anchor stays in front of it.
      take = false;
      const table = last.insertTable(values.length, cols, "After", values);
      table.styleBuiltIn = Word.BuiltInStyleName.tableGrid;
      table.headerRowCount = 1;
      table.rows.getFirst().font.bold = true;
      last = table.insertParagraph("", "After");
      take = true;
    }
  }
  await context.sync();
  return last;
}

/** Insert Markdown content at a position. False when replace_selection has nothing selected. */
async function insertContent(context: Word.RequestContext, markdown: string, position: Extract<WordAction, { tool: "insert_content" }>["position"]): Promise<void> {
  const blocks = parseTemplateMarkdown(markdown, 0);
  if (!blocks.length) return;
  const body = context.document.body;

  if (position === "replace_selection") {
    const sel = context.document.getSelection();
    sel.load("text");
    await context.sync();
    if (!sel.text?.trim()) throw new ActionFailure("noSelection");
    const only = blocks[0];
    if (blocks.length === 1 && only?.type === "paragraph" && !only.align && !sel.text.includes("\r")) {
      // A passage inside one paragraph: replace it in place, keeping the paragraph.
      let r = sel.insertText(only.spans[0]?.text ?? "", "Replace");
      only.spans.forEach((s, i) => {
        if (i > 0) r = r.insertText(s.text, "After");
        r.font.bold = !!s.bold;
        r.font.italic = !!s.italic;
      });
      await context.sync();
      return;
    }
    // Whole paragraphs: the new content takes their place.
    const anchor = sel.paragraphs.getFirst().insertParagraph("", "Before");
    sel.delete();
    await writeBlocks(context, anchor, true, blocks);
    return;
  }
  if (position === "start") {
    await writeBlocks(context, body.insertParagraph("", "Start"), true, blocks);
    return;
  }
  if (position === "end") {
    const last = body.paragraphs.getLast();
    last.load("text");
    await context.sync();
    await writeBlocks(context, last, !last.text.trim(), blocks);
    return;
  }
  const anchor = context.document.getSelection().paragraphs.getLast();
  anchor.load("text");
  await context.sync();
  const end = await writeBlocks(context, anchor, !anchor.text.trim(), blocks);
  end.getRange("End").select("End");
  await context.sync();
}

/** Insert Markdown after the paragraph with the cursor (the chat's Insert button). */
export async function insertMarkdown(markdown: string): Promise<void> {
  await guardWrite(() => Word.run((context) => insertContent(context, markdown, "cursor")));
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

const xmlText = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c] as string);

const field = (instr: string, placeholder: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `<w:r><w:t xml:space="preserve">${xmlText(placeholder)}</w:t></w:r>` +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

const pageNumberXml = (align: "center" | "right") =>
  pkg(`<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>${field("PAGE", "1")}</w:p>`);

const tocXml = (title: string | undefined, placeholder: string) => pkg(
  (title ? `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${xmlText(title)}</w:t></w:r></w:p>` : "") +
  `<w:p>${field('TOC \\o "1-3" \\h \\z \\u', placeholder)}</w:p>`,
);

/** Bring tables of contents up to date where Word allows it (WordApi 1.5). */
async function updateTocs(context: Word.RequestContext) {
  if (!supports("WordApi", "1.5")) return;
  try {
    const fields = context.document.body.fields;
    fields.load("items/code");
    await context.sync();
    const tocs = fields.items.filter((f) => /^\s*TOC\b/i.test(f.code ?? ""));
    for (const f of tocs) f.updateResult();
    if (tocs.length) await context.sync();
  } catch {
    // Word updates it on request (right click → Update field).
  }
}

async function makeList(context: Word.RequestContext, paragraphs: Word.Paragraph[], ordered: boolean) {
  const [first, ...rest] = paragraphs;
  if (!first) return;
  const list = first.startNewList();
  list.load("id");
  await context.sync();
  for (const p of rest) p.attachToList(list.id, 0);
  if (ordered) list.setLevelNumbering(0, "Arabic", [0, "."]);
  else list.setLevelBullet(0, "Solid");
  await context.sync();
}

// ── Running the actions ───────────────────────────────────────────────────────

export async function applyWordActions(actions: readonly WordAction[], opts: ApplyOptions): Promise<ActionResult[]> {
  return guardWrite(() => Word.run(async (context) => {
    const doc = context.document;
    const body = doc.body;
    const outline = body.paragraphs;
    outline.load("items");
    const allTables = body.tables;
    allTables.load("items/nestingLevel,items/rowCount,items/values");
    await context.sync();
    const snapshot = outline.items;
    const sameDocument = opts.outlineParagraphs === undefined || opts.outlineParagraphs === snapshot.length;
    // Tables are numbered as the outline numbered them, before anything changes.
    const tableSnapshot = topLevelTables(allTables);
    const sameTables = opts.outlineTables === undefined || opts.outlineTables === tableSnapshot.length;

    /** Table number n (from 1), and its rows of cell texts as they were. */
    const tableAt = (n: number): { table: Word.Table; values: string[][] } => {
      if (!sameTables) throw new ActionFailure("changed");
      const table = tableSnapshot[n - 1];
      if (!table) throw new ActionFailure("notFound");
      return { table, values: table.values ?? [] };
    };
    /** Check that a cell exists (rows and columns from 1). */
    const cellExists = (values: string[][], row: number, column: number) => {
      if (row < 1 || column < 1 || row > values.length || column > (values[row - 1]?.length ?? 0)) throw new ActionFailure("notFound");
    };

    /** Paragraphs and ranges a target stands for, looked up now. */
    const resolve = async (t: Target): Promise<{ paragraphs: Word.Paragraph[]; ranges: (Word.Range | Word.Paragraph)[] }> => {
      if (t.type === "paragraphs") {
        if (!sameDocument) throw new ActionFailure("changed");
        const ps = snapshot.slice(t.from, t.to + 1);
        if (!ps.length) throw new ActionFailure("notFound");
        return { paragraphs: ps, ranges: ps };
      }
      if (t.type === "selection") {
        const sel = doc.getSelection();
        const ps = sel.paragraphs;
        sel.load("text");
        ps.load("items");
        await context.sync();
        if (!sel.text?.trim()) throw new ActionFailure("noSelection");
        return { paragraphs: ps.items, ranges: [sel] };
      }
      if (t.type === "document") {
        const ps = body.paragraphs;
        ps.load("items");
        await context.sync();
        return { paragraphs: ps.items, ranges: [body.getRange("Whole")] };
      }
      if (t.type === "style") {
        const ps = body.paragraphs;
        ps.load("items/styleBuiltIn,items/isListItem");
        await context.sync();
        const want = t.style;
        const items = ps.items.filter((p) =>
          want === "ListBullet" || want === "ListNumber" ? p.isListItem : String(p.styleBuiltIn) === want);
        if (!items.length) throw new ActionFailure("notFound");
        return { paragraphs: items, ranges: items };
      }
      const found = body.search(searchText(t.text), { matchCase: !!t.match_case });
      found.load("items");
      await context.sync();
      if (!found.items.length) throw new ActionFailure("notFound");
      const firsts = found.items.map((r) => r.paragraphs.getFirst());
      firsts.forEach((p) => p.load("text"));
      await context.sync();
      return { paragraphs: firsts, ranges: found.items };
    };

    const run = async (a: WordAction): Promise<number | undefined> => {
      switch (a.tool) {
        case "insert_content":
          await insertContent(context, a.markdown, a.position);
          return undefined;

        case "replace_text": {
          const found = body.search(searchText(a.find), { matchCase: !!a.match_case, matchWholeWord: !!a.whole_word });
          found.load("items");
          await context.sync();
          if (!found.items.length) throw new ActionFailure("notFound");
          for (const r of found.items) r.insertText(a.replace, "Replace");
          await context.sync();
          return found.items.length;
        }

        case "format_text": {
          const { paragraphs, ranges } = await resolve(a.target);
          if (a.font) for (const r of ranges) setFont(r.font, a.font);
          if (a.paragraph) for (const p of paragraphs) setParagraph(p, a.paragraph);
          await context.sync();
          return ranges.length;
        }

        case "apply_style": {
          const { paragraphs } = await resolve(a.target);
          if (a.style === "ListBullet" || a.style === "ListNumber") {
            await makeList(context, paragraphs, a.style === "ListNumber");
          } else {
            for (const p of paragraphs) p.styleBuiltIn = a.style;
            await context.sync();
          }
          return paragraphs.length;
        }

        case "format_tables": {
          let list: Word.Table[];
          if (a.which === "table") {
            list = [tableAt(a.table ?? 0).table];
          } else {
            const tables = a.which === "selection" ? doc.getSelection().tables : body.tables;
            tables.load("items");
            await context.sync();
            list = tables.items;
          }
          if (!list.length) throw new ActionFailure("notFound");
          for (const t of list) {
            if (a.style) t.styleBuiltIn = a.style as Word.BuiltInStyleName;
            if (a.header_row !== undefined) {
              t.headerRowCount = a.header_row ? 1 : 0;
              t.rows.getFirst().font.bold = a.header_row;
            }
            if (a.fit === "window") t.autoFitWindow();
            if (a.alignment) t.alignment = ALIGN[a.alignment];
          }
          await context.sync();
          return list.length;
        }

        case "page_setup": {
          if (!supports("WordApiDesktop", "1.3")) throw new ActionFailure("unsupported");
          const sections = doc.sections;
          sections.load("items");
          await context.sync();
          for (const sec of sections.items) {
            const ps = sec.pageSetup;
            if (a.paper) ps.paperSize = a.paper as Word.PaperSize;
            if (a.orientation) ps.orientation = a.orientation === "landscape" ? "Landscape" : "Portrait";
            if (a.margins_cm) {
              ps.topMargin = a.margins_cm.top * PT_PER_CM;
              ps.bottomMargin = a.margins_cm.bottom * PT_PER_CM;
              ps.leftMargin = a.margins_cm.left * PT_PER_CM;
              ps.rightMargin = a.margins_cm.right * PT_PER_CM;
            }
          }
          await context.sync();
          return sections.items.length;
        }

        case "header_footer": {
          const sections = doc.sections;
          sections.load("items");
          await context.sync();
          for (const sec of sections.items) {
            const header = sec.getHeader("Primary");
            const footer = sec.getFooter("Primary");
            if (a.header !== undefined) header.insertText(a.header, "Replace");
            if (a.footer !== undefined) footer.insertText(a.footer, "Replace");
            if (a.page_numbers && a.page_numbers !== "none") {
              const where = a.page_numbers === "header_right" ? header : footer;
              where.insertOoxml(pageNumberXml(a.page_numbers === "footer_center" ? "center" : "right"), "End");
            }
          }
          await context.sync();
          if (a.page_numbers === "none") {
            if (!supports("WordApi", "1.5")) throw new ActionFailure("unsupported");
            const bodies = sections.items.flatMap((sec) => [sec.getHeader("Primary"), sec.getFooter("Primary")]);
            const all = bodies.map((b) => {
              const f = b.fields;
              f.load("items/code");
              return f;
            });
            await context.sync();
            for (const f of all) for (const x of f.items) if (/^\s*PAGE\b/i.test(x.code ?? "")) x.delete();
            await context.sync();
          }
          return sections.items.length;
        }

        case "insert_break": {
          const type = a.kind === "page" ? "Page" : "SectionNext";
          if (a.position === "end") body.insertBreak(type, "End");
          else doc.getSelection().paragraphs.getLast().getRange("End").insertBreak(type, "After");
          await context.sync();
          return undefined;
        }

        case "insert_toc": {
          const xml = tocXml(a.title, opts.tocPlaceholder);
          if (a.position === "start") body.insertOoxml(xml, "Start");
          else doc.getSelection().paragraphs.getLast().insertParagraph("", "After").insertOoxml(xml, "Replace");
          await context.sync();
          await updateTocs(context);
          return undefined;
        }

        case "add_comment": {
          if (!supports("WordApi", "1.4")) throw new ActionFailure("unsupported");
          const found = body.search(searchText(a.find), { matchCase: false });
          found.load("items");
          await context.sync();
          const first = found.items[0];
          if (!first) throw new ActionFailure("notFound");
          first.insertComment(a.comment);
          await context.sync();
          return 1;
        }

        case "clean_up": {
          let n = 0;
          const replaceAll = async (find: string, by: string) => {
            // Each pass halves runs of the pattern; a few passes clear long runs.
            for (let pass = 0; pass < 6; pass++) {
              const found = body.search(find);
              found.load("items");
              await context.sync();
              if (!found.items.length) return;
              for (const r of found.items) r.insertText(by, "Replace");
              n += found.items.length;
              await context.sync();
            }
          };
          if (a.tabs_to_spaces) await replaceAll("^t", " ");
          if (a.double_spaces) await replaceAll("  ", " ");
          if (a.empty_paragraphs) {
            const ps = body.paragraphs;
            ps.load("items/text,items/tableNestingLevel");
            await context.sync();
            const empty = ps.items.slice(0, -1).filter((p) => p.text === "" && p.tableNestingLevel === 0);
            // Pictures have no text: keep paragraphs that hold one.
            const pictures = empty.map((p) => {
              const pics = p.inlinePictures;
              pics.load("items");
              return pics;
            });
            await context.sync();
            empty.forEach((p, i) => {
              if (!pictures[i]?.items.length) {
                p.delete();
                n++;
              }
            });
            await context.sync();
          }
          return n;
        }

        case "track_changes": {
          if (!supports("WordApi", "1.4")) throw new ActionFailure("unsupported");
          doc.changeTrackingMode = a.on ? "TrackAll" : "Off";
          await context.sync();
          return undefined;
        }

        case "edit_table_cells": {
          const { table, values } = tableAt(a.table);
          for (const c of a.cells) cellExists(values, c.row, c.column);
          for (const c of a.cells) {
            const cell = table.getCell(c.row - 1, c.column - 1);
            if (c.text !== undefined) cell.value = c.text;
            if (c.bold !== undefined) cell.body.font.bold = c.bold;
            if (c.shading) cell.shadingColor = c.shading;
            if (c.align) cell.horizontalAlignment = ALIGN[c.align];
          }
          await context.sync();
          return a.cells.length;
        }

        case "edit_table_rows": {
          const { table, values } = tableAt(a.table);
          const count = a.values?.length || a.count || 1;
          if (a.action === "delete") {
            if (a.row < 1 || a.row + count - 1 > values.length) throw new ActionFailure("notFound");
            if (count >= values.length) table.delete();
            else table.deleteRows(a.row - 1, count);
          } else {
            if (a.row < 1 || a.row > values.length) throw new ActionFailure("notFound");
            const rows = table.rows;
            rows.load("items");
            await context.sync();
            rows.items[a.row - 1]?.insertRows(a.position === "before" ? "Before" : "After", count, a.values);
          }
          await context.sync();
          return count;
        }

        case "edit_table_columns": {
          const { table, values } = tableAt(a.table);
          const cols = Math.max(0, ...values.map((r) => r.length));
          const count = a.count || a.values?.[0]?.length || 1;
          if (a.column < 1 || a.column > cols) throw new ActionFailure("notFound");
          if (a.action === "delete") {
            if (a.column + count - 1 > cols) throw new ActionFailure("notFound");
            if (count >= cols) table.delete();
            else table.deleteColumns(a.column - 1, count);
          } else {
            table.getCell(0, a.column - 1).insertColumns(a.position === "before" ? "Before" : "After", count, a.values);
          }
          await context.sync();
          return count;
        }

        case "merge_table_cells": {
          if (!supports("WordApi", "1.4")) throw new ActionFailure("unsupported");
          const { table, values } = tableAt(a.table);
          cellExists(values, a.from_row, a.from_column);
          cellExists(values, a.to_row, a.to_column);
          table.mergeCells(a.from_row - 1, a.from_column - 1, a.to_row - 1, a.to_column - 1);
          await context.sync();
          return undefined;
        }

        case "delete_table": {
          tableAt(a.table).table.delete();
          await context.sync();
          return undefined;
        }
      }
    };

    const results: ActionResult[] = [];
    for (const a of actions) {
      try {
        const count = await run(a);
        results.push(count === undefined ? { ok: true } : { ok: true, count });
      } catch (err) {
        results.push({ ok: false, error: err instanceof ActionFailure ? err.code : "failed" });
      }
    }
    return results;
  }));
}
