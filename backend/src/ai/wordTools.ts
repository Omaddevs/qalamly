// Word actions the chat can propose. Claude calls these tools; the server checks each call and
// collects it, and the add-in runs the collected actions in the user's document (Office.js) once
// the user confirms. Nothing here touches a document: the tools only describe changes.
//
// Paragraph numbers refer to the outline the add-in sends as the document ("[12] H1: …").

import type Anthropic from "@anthropic-ai/sdk";
import { z } from "zod";

export const PARAGRAPH_STYLES = [
  "Normal", "Title", "Subtitle", "Heading1", "Heading2", "Heading3", "Heading4", "Quote", "IntenseQuote", "ListBullet", "ListNumber",
] as const;
export const TABLE_STYLES = [
  "TableGrid", "PlainTable1", "PlainTable3", "GridTable1Light", "GridTable4_Accent1", "GridTable4_Accent6",
  "GridTable5Dark_Accent1", "ListTable3_Accent1", "ListTable4_Accent1", "GridTable6Colorful",
] as const;

/** Office.js search takes at most 255 characters. */
const FIND_MAX = 255;
const HEX = /^#[0-9a-fA-F]{6}$/;

const findText = z.string().min(1).max(FIND_MAX);
const position = z.enum(["cursor", "replace_selection", "start", "end"]);

const target = z.discriminatedUnion("type", [
  z.object({ type: z.literal("selection") }),
  z.object({ type: z.literal("document") }),
  z.object({ type: z.literal("paragraphs"), from: z.number().int().min(0), to: z.number().int().min(0) })
    .refine((t) => t.to >= t.from, "to must not be less than from"),
  z.object({ type: z.literal("text"), text: findText, match_case: z.boolean().optional() }),
  z.object({ type: z.literal("style"), style: z.enum(PARAGRAPH_STYLES) }),
]);

const font = z.object({
  name: z.string().min(1).max(60).optional(),
  size: z.number().min(1).max(400).optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  strike: z.boolean().optional(),
  color: z.string().regex(HEX).optional(),
  highlight: z.union([z.string().regex(HEX), z.literal("none")]).optional(),
  all_caps: z.boolean().optional(),
}).strict();

const paragraph = z.object({
  alignment: z.enum(["left", "center", "right", "justify"]).optional(),
  line_spacing: z.number().min(0.5).max(5).optional(),
  space_before_pt: z.number().min(0).max(200).optional(),
  space_after_pt: z.number().min(0).max(200).optional(),
  first_line_indent_cm: z.number().min(-10).max(10).optional(),
  left_indent_cm: z.number().min(0).max(20).optional(),
}).strict();

const margin = z.number().min(0).max(10);

/** Tables are numbered T1, T2… in the outline; rows and columns count from 1. */
const tableNo = z.number().int().min(1).max(1000);
const rowCol = z.number().int().min(1).max(5000);
const tableValues = z.array(z.array(z.string().max(2_000)).max(63)).min(1).max(500);

/** The actions, as the add-in receives them. */
export const WordAction = z.discriminatedUnion("tool", [
  z.object({ tool: z.literal("insert_content"), markdown: z.string().min(1).max(60_000), position }),
  z.object({
    tool: z.literal("replace_text"), find: findText, replace: z.string().max(FIND_MAX),
    match_case: z.boolean().optional(), whole_word: z.boolean().optional(),
  }),
  z.object({ tool: z.literal("format_text"), target, font: font.optional(), paragraph: paragraph.optional() })
    .refine((a) => a.font || a.paragraph, "give font or paragraph settings"),
  z.object({ tool: z.literal("apply_style"), target, style: z.enum(PARAGRAPH_STYLES) }),
  z.object({
    tool: z.literal("format_tables"), which: z.enum(["all", "selection", "table"]), table: tableNo.optional(),
    style: z.enum(TABLE_STYLES).optional(), header_row: z.boolean().optional(),
    fit: z.literal("window").optional(), alignment: z.enum(["left", "center", "right"]).optional(),
  }).refine((a) => a.which !== "table" || a.table !== undefined, "which: table needs the table number"),
  z.object({
    tool: z.literal("page_setup"),
    orientation: z.enum(["portrait", "landscape"]).optional(),
    paper: z.enum(["A4", "A5", "A3", "Letter", "Legal"]).optional(),
    margins_cm: z.object({ top: margin, bottom: margin, left: margin, right: margin }).optional(),
  }).refine((a) => a.orientation || a.paper || a.margins_cm, "give at least one page setting"),
  z.object({
    tool: z.literal("header_footer"),
    header: z.string().max(500).optional(),
    footer: z.string().max(500).optional(),
    page_numbers: z.enum(["none", "footer_center", "footer_right", "header_right"]).optional(),
  }).refine((a) => a.header !== undefined || a.footer !== undefined || a.page_numbers, "give header, footer or page_numbers"),
  z.object({ tool: z.literal("insert_break"), kind: z.enum(["page", "section"]), position: z.enum(["cursor", "end"]) }),
  z.object({ tool: z.literal("insert_toc"), position: z.enum(["cursor", "start"]), title: z.string().max(100).optional() }),
  z.object({ tool: z.literal("add_comment"), find: findText, comment: z.string().min(1).max(2_000) }),
  z.object({
    tool: z.literal("clean_up"),
    empty_paragraphs: z.boolean().optional(), double_spaces: z.boolean().optional(), tabs_to_spaces: z.boolean().optional(),
  }).refine((a) => a.empty_paragraphs || a.double_spaces || a.tabs_to_spaces, "choose at least one clean-up"),
  z.object({ tool: z.literal("track_changes"), on: z.boolean() }),
  z.object({
    tool: z.literal("edit_table_cells"), table: tableNo,
    cells: z.array(z.object({
      row: rowCol, column: rowCol, text: z.string().max(5_000).optional(), bold: z.boolean().optional(),
      shading: z.string().regex(HEX).optional(), align: z.enum(["left", "center", "right"]).optional(),
    }).strict().refine((c) => c.text !== undefined || c.bold !== undefined || c.shading || c.align, "give text, bold, shading or align"))
      .min(1).max(500),
  }),
  z.object({
    tool: z.literal("edit_table_rows"), table: tableNo, action: z.enum(["insert", "delete"]), row: rowCol,
    count: z.number().int().min(1).max(500).optional(), position: z.enum(["before", "after"]).optional(), values: tableValues.optional(),
  }),
  z.object({
    tool: z.literal("edit_table_columns"), table: tableNo, action: z.enum(["insert", "delete"]), column: rowCol,
    count: z.number().int().min(1).max(63).optional(), position: z.enum(["before", "after"]).optional(), values: tableValues.optional(),
  }),
  z.object({
    tool: z.literal("merge_table_cells"), table: tableNo, from_row: rowCol, from_column: rowCol, to_row: rowCol, to_column: rowCol,
  }).refine((a) => a.to_row >= a.from_row && a.to_column >= a.from_column, "to_row/to_column must not be less than from_row/from_column"),
  z.object({ tool: z.literal("delete_table"), table: tableNo }),
]);
export type WordAction = z.infer<typeof WordAction>;
export type WordToolName = WordAction["tool"];

/** At most this many actions in one answer. */
export const MAX_ACTIONS = 30;

// ── Tool definitions for Claude ───────────────────────────────────────────────

const TARGET_SCHEMA = {
  type: "object",
  description:
    "What to change. selection: the user's selection. document: the whole body. paragraphs: outline paragraphs " +
    "[from]..[to] inclusive. text: every occurrence of an exact text. style: every paragraph in that style.",
  properties: {
    type: { type: "string", enum: ["selection", "document", "paragraphs", "text", "style"] },
    from: { type: "integer", description: "paragraphs: first outline number" },
    to: { type: "integer", description: "paragraphs: last outline number (inclusive)" },
    text: { type: "string", description: "text: exact text to find, at most 255 characters" },
    match_case: { type: "boolean" },
    style: { type: "string", enum: [...PARAGRAPH_STYLES] },
  },
  required: ["type"],
  additionalProperties: false,
} as const;

const POSITION_SCHEMA = {
  type: "string",
  enum: ["cursor", "replace_selection", "start", "end"],
  description: "cursor: after the paragraph with the cursor. replace_selection: in place of the selected text. start/end: of the document.",
} as const;

const TABLE_NO = { type: "integer", description: "table number from the outline (T2 → 2)" } as const;
const TABLE_VALUES = {
  type: "array",
  items: { type: "array", items: { type: "string" } },
  description: "texts of the new cells: one array per new row, one string per column",
} as const;

type Tool = Anthropic.Beta.BetaTool;
const tool = (name: WordToolName, description: string, properties: Record<string, unknown>, required: string[]): Tool => ({
  name,
  description,
  input_schema: { type: "object", properties, required, additionalProperties: false },
});

export const WORD_TOOLS: Tool[] = [
  tool("insert_content",
    "Insert new formatted content: text, headings, lists, tables. Use it to write, add or rewrite text in the document " +
      "(to rewrite a passage, insert the new text with replace_selection when it is selected; otherwise use replace_text " +
      "for short changes). Markdown: '# '/'## '/'### ' headings, paragraphs separated by a blank line, **bold**, *italic*, " +
      "'- ' and '1. ' lists, pipe tables (| a | b | then | --- | --- |), a line starting '^^ ' is centered, '>> ' right-aligned.",
    { markdown: { type: "string" }, position: POSITION_SCHEMA }, ["markdown", "position"]),
  tool("replace_text",
    "Replace every occurrence of an exact text (at most 255 characters) with new text; empty replace deletes it. Keeps formatting. " +
      "Use for corrections, renames, filling placeholders like [Full name].",
    { find: { type: "string" }, replace: { type: "string" }, match_case: { type: "boolean" }, whole_word: { type: "boolean" } },
    ["find", "replace"]),
  tool("format_text",
    "Change character formatting (font, size, bold, colour, highlight…) and/or paragraph formatting (alignment, line spacing, " +
      "spacing, indents) of a target. Sizes in points; colours as #RRGGBB.",
    {
      target: TARGET_SCHEMA,
      font: {
        type: "object",
        properties: {
          name: { type: "string" }, size: { type: "number" }, bold: { type: "boolean" }, italic: { type: "boolean" },
          underline: { type: "boolean" }, strike: { type: "boolean" }, color: { type: "string" },
          highlight: { type: "string", description: "#RRGGBB or none" }, all_caps: { type: "boolean" },
        },
        additionalProperties: false,
      },
      paragraph: {
        type: "object",
        properties: {
          alignment: { type: "string", enum: ["left", "center", "right", "justify"] },
          line_spacing: { type: "number", description: "multiple: 1, 1.15, 1.5, 2" },
          space_before_pt: { type: "number" }, space_after_pt: { type: "number" },
          first_line_indent_cm: { type: "number" }, left_indent_cm: { type: "number" },
        },
        additionalProperties: false,
      },
    }, ["target"]),
  tool("apply_style",
    "Give paragraphs a built-in Word style: headings (so they appear in a table of contents), title, quote, bullet or numbered list, or Normal.",
    { target: TARGET_SCHEMA, style: { type: "string", enum: [...PARAGRAPH_STYLES] } }, ["target", "style"]),
  tool("format_tables",
    "Format tables: a built-in table style, a repeating bold header row, full page width, table alignment. " +
      "which: all tables, the ones in the selection, or one table (give its number).",
    {
      which: { type: "string", enum: ["all", "selection", "table"] },
      table: { type: "integer", description: "which: table: the table number (T3 → 3)" },
      style: { type: "string", enum: [...TABLE_STYLES] },
      header_row: { type: "boolean" },
      fit: { type: "string", enum: ["window"], description: "window: stretch to the page width" },
      alignment: { type: "string", enum: ["left", "center", "right"] },
    }, ["which"]),
  tool("page_setup",
    "Page layout for the whole document: orientation, paper size, margins in centimetres.",
    {
      orientation: { type: "string", enum: ["portrait", "landscape"] },
      paper: { type: "string", enum: ["A4", "A5", "A3", "Letter", "Legal"] },
      margins_cm: {
        type: "object",
        properties: { top: { type: "number" }, bottom: { type: "number" }, left: { type: "number" }, right: { type: "number" } },
        required: ["top", "bottom", "left", "right"],
        additionalProperties: false,
      },
    }, []),
  tool("header_footer",
    "Set the header and/or footer text of every section (empty string clears it) and/or add page numbers.",
    {
      header: { type: "string" }, footer: { type: "string" },
      page_numbers: { type: "string", enum: ["none", "footer_center", "footer_right", "header_right"] },
    }, []),
  tool("insert_break", "Insert a page break or a section break (next page).",
    { kind: { type: "string", enum: ["page", "section"] }, position: { type: "string", enum: ["cursor", "end"] } }, ["kind", "position"]),
  tool("insert_toc",
    "Insert an automatic table of contents built from Heading 1–3 paragraphs. Make sure headings have heading styles first (apply_style).",
    { position: { type: "string", enum: ["cursor", "start"] }, title: { type: "string" } }, ["position"]),
  tool("add_comment", "Add a review comment to the first occurrence of an exact text.",
    { find: { type: "string" }, comment: { type: "string" } }, ["find", "comment"]),
  tool("clean_up", "Tidy the document: remove empty paragraphs, collapse double spaces, turn tabs into spaces.",
    { empty_paragraphs: { type: "boolean" }, double_spaces: { type: "boolean" }, tabs_to_spaces: { type: "boolean" } }, []),
  tool("track_changes", "Turn Word's Track Changes on or off.", { on: { type: "boolean" } }, ["on"]),
  tool("edit_table_cells",
    "Change cells of an existing table: replace a cell's text, make it bold or not, fill it with a colour, align it. " +
      "Rows and columns count from 1 as in the outline (r2 is row 2).",
    {
      table: TABLE_NO,
      cells: {
        type: "array",
        items: {
          type: "object",
          properties: {
            row: { type: "integer" }, column: { type: "integer" },
            text: { type: "string", description: "new text of the whole cell" },
            bold: { type: "boolean" },
            shading: { type: "string", description: "fill colour #RRGGBB" },
            align: { type: "string", enum: ["left", "center", "right"] },
          },
          required: ["row", "column"],
          additionalProperties: false,
        },
      },
    }, ["table", "cells"]),
  tool("edit_table_rows",
    "Insert rows next to a row of a table (optionally with their cell texts), or delete rows starting at a row.",
    {
      table: TABLE_NO,
      action: { type: "string", enum: ["insert", "delete"] },
      row: { type: "integer", description: "insert: the row to insert next to; delete: the first row to delete" },
      count: { type: "integer", description: "how many rows (default 1; with values, one per values row)" },
      position: { type: "string", enum: ["before", "after"], description: "insert: before or after that row (default after)" },
      values: TABLE_VALUES,
    }, ["table", "action", "row"]),
  tool("edit_table_columns",
    "Insert columns next to a column of a table (optionally with their cell texts), or delete columns starting at a column.",
    {
      table: TABLE_NO,
      action: { type: "string", enum: ["insert", "delete"] },
      column: { type: "integer", description: "insert: the column to insert next to; delete: the first column to delete" },
      count: { type: "integer", description: "how many columns (default 1)" },
      position: { type: "string", enum: ["before", "after"], description: "insert: before or after that column (default after)" },
      values: { ...TABLE_VALUES, description: "texts of the new cells: one array per table row, one string per new column" },
    }, ["table", "action", "column"]),
  tool("merge_table_cells", "Merge a rectangle of cells of a table into one cell (from the top-left to the bottom-right cell).",
    {
      table: TABLE_NO, from_row: { type: "integer" }, from_column: { type: "integer" },
      to_row: { type: "integer" }, to_column: { type: "integer" },
    }, ["table", "from_row", "from_column", "to_row", "to_column"]),
  tool("delete_table", "Delete a whole table.", { table: TABLE_NO }, ["table"]),
];

/** Check a tool call. Returns the action, or a message for Claude saying what is wrong. */
export function parseToolCall(name: string, input: unknown): { ok: true; action: WordAction } | { ok: false; error: string } {
  const res = WordAction.safeParse({ ...(typeof input === "object" && input ? input : {}), tool: name });
  if (res.success) return { ok: true, action: res.data };
  const issues = res.error.issues.slice(0, 3).map((i) => `${i.path.join(".") || "input"}: ${i.message}`).join("; ");
  return { ok: false, error: `Invalid ${name} call (${issues}). Fix the input and call the tool again.` };
}
