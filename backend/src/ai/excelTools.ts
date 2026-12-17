// Excel actions the chat can make. Claude calls these tools; the server checks each call and
// collects it, and the add-in runs the collected actions in the user's workbook (Office.js) once
// the answer ends. Nothing here touches a workbook: the tools only describe changes.
//
// A range is written as Excel writes it: "B2:D9", "Sotuv!A1", "'Oylik hisobot'!A:C", whole rows "5:7",
// whole columns "C:D", a table "Table1", a table column "Table1[Narx]", or a defined name.
// Without a sheet name the range is on the sheet that was active when the user asked.

import type Anthropic from "@anthropic-ai/sdk";
import { z } from "zod";

const HEX = /^#[0-9a-fA-F]{6}$/;
const hex = z.string().regex(HEX, "colour as #RRGGBB");

const range = z.string().trim().min(1).max(300);
const sheetName = z.string().trim().min(1).max(31).refine((s) => !/[\\/?*[\]:]/.test(s), "a sheet name cannot have \\ / ? * [ ] :");
/** A column of a range: its letter ("C") or its header text. */
const column = z.string().trim().min(1).max(255);
const cellValue = z.union([z.string().max(32_767), z.number().finite(), z.boolean(), z.null()]);
const grid = z.array(z.array(cellValue).min(1).max(1_000)).min(1).max(20_000)
  .refine((rows) => rows.reduce((n, r) => n + r.length, 0) <= 100_000, "at most 100 000 cells in one call");

export const CHART_TYPES = [
  "column", "stacked_column", "stacked_column_100", "bar", "stacked_bar", "line", "line_markers", "stacked_line",
  "pie", "doughnut", "area", "stacked_area", "scatter", "scatter_lines", "radar", "bubble", "waterfall", "histogram", "funnel", "treemap",
] as const;
export const PAPER_SIZES = ["A3", "A4", "A5", "Letter", "Legal"] as const;
export const ICON_SETS = [
  "three_arrows", "three_arrows_gray", "three_flags", "three_traffic_lights", "three_signs", "three_symbols", "three_stars",
  "four_arrows", "four_rating", "four_traffic_lights", "five_arrows", "five_rating", "five_quarters",
] as const;
export const SUMMARIES = ["sum", "count", "average", "max", "min", "product", "count_numbers", "std_dev", "var"] as const;
export const TOTALS = ["sum", "average", "count", "count_numbers", "max", "min", "std_dev", "var", "none"] as const;
const OPERATORS = ["between", "not_between", "equal", "not_equal", "greater", "less", "greater_or_equal", "less_or_equal"] as const;
const TABLE_STYLE = /^TableStyle(Light([1-9]|1\d|2[01])|Medium([1-9]|1\d|2[0-8])|Dark([1-9]|1[01]))$/;
const PIVOT_STYLE = /^PivotStyle(Light([1-9]|1\d|2[0-8])|Medium([1-9]|1\d|2[0-8])|Dark([1-9]|1\d|2[0-8]))$/;
const NAME = /^[\p{L}_\\][\p{L}\p{N}_.]{0,254}$/u;

const font = z.object({
  name: z.string().min(1).max(60).optional(),
  size: z.number().min(1).max(409).optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  strike: z.boolean().optional(),
  color: hex.optional(),
}).strict();

const style = z.object({ fill: hex.optional(), font_color: hex.optional(), bold: z.boolean().optional() }).strict();
const margin = z.number().min(0).max(10);
const atLeastOne = (keys: string[]) => (a: Record<string, unknown>) => keys.some((k) => a[k] !== undefined);

/** The actions, as the add-in receives them. */
export const ExcelAction = z.discriminatedUnion("tool", [
  // ── Cells and data ──
  z.object({ tool: z.literal("write_cells"), range, values: grid }),
  z.object({ tool: z.literal("fill_formula"), range, formula: z.string().min(2).max(8_192).startsWith("=") }),
  z.object({ tool: z.literal("clear_range"), range, what: z.enum(["all", "contents", "formats"]) }),
  z.object({ tool: z.literal("insert_cells"), range, shift: z.enum(["down", "right"]) }),
  z.object({ tool: z.literal("delete_cells"), range, shift: z.enum(["up", "left"]) }),
  z.object({
    tool: z.literal("copy_range"), source: range, destination: range,
    paste: z.enum(["all", "values", "formulas", "formats"]).optional(), transpose: z.boolean().optional(),
  }),
  z.object({ tool: z.literal("move_range"), source: range, destination: range }),
  z.object({ tool: z.literal("autofill"), source: range, destination: range, kind: z.enum(["default", "copy", "series", "formats", "values"]).optional() }),
  z.object({
    tool: z.literal("sort_range"), range,
    by: z.array(z.object({ column, ascending: z.boolean().optional() }).strict()).min(1).max(64),
    has_headers: z.boolean().optional(), match_case: z.boolean().optional(),
  }),
  z.object({
    tool: z.literal("filter_range"), range, column: column.optional(),
    values: z.array(z.string().max(255)).min(1).max(1_000).optional(),
    condition: z.object({ operator: z.enum([">", "<", ">=", "<=", "=", "<>", "contains", "begins_with", "ends_with"]), value: z.union([z.string().max(255), z.number()]) }).strict().optional(),
    top: z.object({ count: z.number().int().min(1).max(10_000), percent: z.boolean().optional(), bottom: z.boolean().optional() }).strict().optional(),
    clear: z.boolean().optional(),
  }).refine((a) => a.clear || (a.column && [a.values, a.condition, a.top].filter(Boolean).length === 1),
    "give column and exactly one of values, condition, top; or clear: true"),
  z.object({ tool: z.literal("remove_duplicates"), range, columns: z.array(column).min(1).max(64).optional(), has_headers: z.boolean().optional() }),
  z.object({
    tool: z.literal("find_replace"), find: z.string().min(1).max(255), replace: z.string().max(255),
    sheet: sheetName.optional(), match_case: z.boolean().optional(), whole_cell: z.boolean().optional(),
  }),
  z.object({ tool: z.literal("transliterate"), range, to: z.enum(["latin", "new_latin", "cyrillic"]) }),

  // ── Formatting ──
  z.object({
    tool: z.literal("format_cells"), range,
    number_format: z.string().min(1).max(255).optional(), font: font.optional(),
    fill: z.union([hex, z.literal("none")]).optional(),
    align: z.enum(["general", "left", "center", "right", "justify", "center_across"]).optional(),
    valign: z.enum(["top", "middle", "bottom"]).optional(),
    wrap: z.boolean().optional(), indent: z.number().int().min(0).max(250).optional(), rotation: z.number().int().min(-90).max(90).optional(),
  }).refine(atLeastOne(["number_format", "font", "fill", "align", "valign", "wrap", "indent", "rotation"]), "give at least one format"),
  z.object({
    tool: z.literal("set_borders"), range,
    where: z.enum(["all", "outline", "inside", "inside_horizontal", "inside_vertical", "top", "bottom", "left", "right", "none"]),
    style: z.enum(["thin", "medium", "thick", "double", "dashed", "dotted"]).optional(), color: hex.optional(),
  }),
  z.object({ tool: z.literal("merge_cells"), range, action: z.enum(["merge", "merge_across", "unmerge"]), center: z.boolean().optional() }),
  z.object({
    tool: z.literal("rows_columns"), range,
    column_width: z.number().min(0).max(255).optional(), row_height: z.number().min(0).max(409).optional(),
    autofit: z.enum(["columns", "rows", "both"]).optional(), hidden: z.boolean().optional(),
  }).refine(atLeastOne(["column_width", "row_height", "autofit", "hidden"]), "give a width, height, autofit or hidden"),
  z.object({
    tool: z.literal("conditional_format"), range,
    type: z.enum(["color_scale", "data_bar", "icon_set", "cell_value", "text_contains", "top_bottom", "above_average", "below_average", "duplicates", "unique", "blanks", "formula", "clear"]),
    colors: z.array(hex).min(2).max(3).optional(),
    color: hex.optional(),
    icons: z.enum(ICON_SETS).optional(),
    operator: z.enum(OPERATORS).optional(),
    value: z.union([z.string().max(255), z.number()]).optional(),
    value2: z.union([z.string().max(255), z.number()]).optional(),
    text: z.string().min(1).max(255).optional(),
    rank: z.number().int().min(1).max(1_000).optional(), percent: z.boolean().optional(), bottom: z.boolean().optional(),
    formula: z.string().min(2).max(255).startsWith("=").optional(),
    style: style.optional(),
  }).superRefine((a, ctx) => {
    const need = (ok: boolean, msg: string) => ok || ctx.addIssue({ code: "custom", message: msg });
    if (a.type === "cell_value") need(!!a.operator && a.value !== undefined && (!a.operator.includes("between") || a.value2 !== undefined), "cell_value needs operator and value (between: value2 too)");
    if (a.type === "text_contains") need(!!a.text, "text_contains needs text");
    if (a.type === "top_bottom") need(!!a.rank, "top_bottom needs rank");
    if (a.type === "formula") need(!!a.formula, "formula needs formula");
    if (["cell_value", "text_contains", "top_bottom", "above_average", "below_average", "duplicates", "unique", "blanks", "formula"].includes(a.type)) {
      need(!!a.style && Object.keys(a.style).length > 0, `${a.type} needs style (fill, font_color or bold)`);
    }
  }),
  z.object({
    tool: z.literal("data_validation"), range,
    type: z.enum(["list", "whole_number", "decimal", "date", "text_length", "custom", "clear"]),
    list: z.array(z.string().min(1).max(255)).min(1).max(500).optional(),
    source: range.optional(),
    operator: z.enum(OPERATORS).optional(),
    min: z.union([z.number(), z.string().max(255)]).optional(),
    max: z.union([z.number(), z.string().max(255)]).optional(),
    formula: z.string().min(2).max(255).startsWith("=").optional(),
    input_message: z.string().max(255).optional(), error_message: z.string().max(225).optional(),
    allow_blank: z.boolean().optional(),
  }).superRefine((a, ctx) => {
    const need = (ok: boolean, msg: string) => ok || ctx.addIssue({ code: "custom", message: msg });
    if (a.type === "list") need(!!a.list !== !!a.source, "list needs either list (values) or source (a range)");
    if (["whole_number", "decimal", "date", "text_length"].includes(a.type)) {
      need(!!a.operator && a.min !== undefined && (!a.operator.includes("between") || a.max !== undefined), `${a.type} needs operator and min (between: max too)`);
    }
    if (a.type === "custom") need(!!a.formula, "custom needs formula");
  }),
  z.object({ tool: z.literal("freeze_panes"), sheet: sheetName.optional(), rows: z.number().int().min(0).max(1_000), columns: z.number().int().min(0).max(200) }),

  // ── Tables, charts, pivot tables ──
  z.object({
    tool: z.literal("create_table"), range, has_headers: z.boolean(),
    name: z.string().regex(NAME, "a table name starts with a letter and has no spaces").max(255).optional(),
    style: z.string().regex(TABLE_STYLE, "TableStyleLight1-21, TableStyleMedium1-28 or TableStyleDark1-11").optional(),
  }),
  z.object({
    tool: z.literal("edit_table"), table: z.string().min(1).max(255),
    rename: z.string().regex(NAME).max(255).optional(),
    style: z.string().regex(TABLE_STYLE).optional(),
    show_totals: z.boolean().optional(),
    totals: z.array(z.object({ column, function: z.enum(TOTALS) }).strict()).min(1).max(100).optional(),
    banded_rows: z.boolean().optional(), banded_columns: z.boolean().optional(),
    first_column: z.boolean().optional(), last_column: z.boolean().optional(), filter_buttons: z.boolean().optional(),
    add_rows: grid.optional(),
    add_column: z.object({ name: z.string().min(1).max(255), formula: z.string().min(2).max(8_192).startsWith("=").optional(), values: z.array(cellValue).max(100_000).optional() }).strict().optional(),
    convert_to_range: z.boolean().optional(),
  }).refine(atLeastOne(["rename", "style", "show_totals", "totals", "banded_rows", "banded_columns", "first_column", "last_column", "filter_buttons", "add_rows", "add_column", "convert_to_range"]), "give at least one change"),
  z.object({
    tool: z.literal("create_chart"), source: range, type: z.enum(CHART_TYPES),
    sheet: sheetName.optional(), position: range.optional(),
    title: z.string().max(255).optional(), name: z.string().min(1).max(255).optional(),
    series_by: z.enum(["auto", "rows", "columns"]).optional(),
    legend: z.enum(["right", "bottom", "top", "left", "none"]).optional(),
    data_labels: z.boolean().optional(),
    x_title: z.string().max(255).optional(), y_title: z.string().max(255).optional(),
    width_cm: z.number().min(2).max(60).optional(), height_cm: z.number().min(2).max(60).optional(),
  }),
  z.object({
    tool: z.literal("edit_chart"), chart: z.string().min(1).max(255), sheet: sheetName.optional(),
    type: z.enum(CHART_TYPES).optional(), title: z.string().max(255).optional(), source: range.optional(),
    legend: z.enum(["right", "bottom", "top", "left", "none"]).optional(), data_labels: z.boolean().optional(),
    x_title: z.string().max(255).optional(), y_title: z.string().max(255).optional(),
    colors: z.array(hex).min(1).max(50).optional(), delete: z.boolean().optional(),
  }).refine(atLeastOne(["type", "title", "source", "legend", "data_labels", "x_title", "y_title", "colors", "delete"]), "give at least one change"),
  z.object({
    tool: z.literal("create_pivot"), source: range,
    destination: range.optional(), new_sheet: sheetName.optional(),
    name: z.string().regex(NAME).max(255).optional(),
    rows: z.array(column).max(10).optional(), columns: z.array(column).max(10).optional(),
    values: z.array(z.object({ field: column, summarize: z.enum(SUMMARIES).optional(), number_format: z.string().max(255).optional() }).strict()).min(1).max(20),
    filters: z.array(column).max(10).optional(),
    style: z.string().regex(PIVOT_STYLE).optional(),
  }).refine((a) => !!a.destination !== !!a.new_sheet, "give destination (a cell) or new_sheet, not both")
    .refine((a) => (a.rows?.length ?? 0) + (a.columns?.length ?? 0) > 0, "give rows or columns"),

  // ── Sheets and workbook ──
  z.object({
    tool: z.literal("manage_sheet"), action: z.enum(["add", "rename", "delete", "copy", "hide", "unhide", "activate", "tab_color", "move"]),
    sheet: sheetName, new_name: sheetName.optional(), position: z.number().int().min(0).max(1_000).optional(),
    color: z.union([hex, z.literal("none")]).optional(),
  }).refine((a) => a.action !== "rename" || !!a.new_name, "rename needs new_name")
    .refine((a) => a.action !== "tab_color" || !!a.color, "tab_color needs color")
    .refine((a) => a.action !== "move" || a.position !== undefined, "move needs position"),
  z.object({
    tool: z.literal("define_name"), name: z.string().regex(NAME, "a name starts with a letter and has no spaces").max(255),
    refers_to: z.string().min(1).max(1_000).optional(), comment: z.string().max(255).optional(), delete: z.boolean().optional(),
  }).refine((a) => a.delete || !!a.refers_to, "give refers_to, or delete: true"),
  z.object({ tool: z.literal("add_comment"), cell: range, text: z.string().min(1).max(2_000) }),
  z.object({
    tool: z.literal("set_hyperlink"), cell: range,
    url: z.string().max(2_000).refine((u) => /^(https?:|mailto:)/i.test(u), "http, https or mailto links only").optional(),
    place: range.optional(), text: z.string().max(255).optional(), tooltip: z.string().max(255).optional(),
  }).refine((a) => !!a.url !== !!a.place, "give url (a web link) or place (a cell in the workbook)"),
  z.object({ tool: z.literal("group_rows_columns"), range, action: z.enum(["group", "ungroup"]), collapse: z.boolean().optional() }),
  z.object({
    tool: z.literal("protect_sheet"), sheet: sheetName.optional(), protect: z.boolean(), password: z.string().max(255).optional(),
    allow_formatting: z.boolean().optional(), allow_sorting: z.boolean().optional(), allow_filtering: z.boolean().optional(),
    allow_insert_rows: z.boolean().optional(), allow_delete_rows: z.boolean().optional(),
  }),
  z.object({
    tool: z.literal("page_layout"), sheet: sheetName.optional(),
    orientation: z.enum(["portrait", "landscape"]).optional(), paper: z.enum(PAPER_SIZES).optional(),
    margins_cm: z.object({ top: margin, bottom: margin, left: margin, right: margin }).strict().optional(),
    fit_width: z.number().int().min(0).max(100).optional(), fit_height: z.number().int().min(0).max(100).optional(),
    print_area: range.optional(), title_rows: z.string().max(50).optional(),
    center_horizontally: z.boolean().optional(), gridlines: z.boolean().optional(),
    header: z.string().max(255).optional(), footer: z.string().max(255).optional(),
  }).refine(atLeastOne(["orientation", "paper", "margins_cm", "fit_width", "fit_height", "print_area", "title_rows", "center_horizontally", "gridlines", "header", "footer"]), "give at least one setting"),
  z.object({ tool: z.literal("sheet_view"), sheet: sheetName.optional(), gridlines: z.boolean().optional(), headings: z.boolean().optional() })
    .refine(atLeastOne(["gridlines", "headings"]), "give gridlines or headings"),
  z.object({ tool: z.literal("insert_image"), image: z.string().min(1).max(200), cell: range, width_cm: z.number().min(0.5).max(60).optional() }),
  z.object({ tool: z.literal("select_range"), range }),
]);
export type ExcelAction = z.infer<typeof ExcelAction>;
export type ExcelToolName = ExcelAction["tool"];

/** At most this many actions in one answer. */
export const MAX_EXCEL_ACTIONS = 40;

// ── Tool definitions for Claude ───────────────────────────────────────────────

const RANGE = {
  type: "string",
  description: "Excel reference: \"B2:D9\", \"Sotuv!A1\", \"'Oylik hisobot'!A:C\", rows \"5:7\", columns \"C:D\", a table \"Table1\", " +
    "a table column \"Table1[Narx]\" or a defined name. Without a sheet name: the active sheet.",
} as const;
const COLUMN = { type: "string", description: "a column of the range: its letter (\"C\") or its header text" } as const;
const CELL_VALUE = { type: ["string", "number", "boolean", "null"] } as const;
const GRID = {
  type: "array",
  items: { type: "array", items: CELL_VALUE },
  description: "rows of cell values. Numbers as JSON numbers (12.5, not \"12,5\"), text as strings, formulas as strings starting " +
    "with \"=\" (English function names, comma separators, e.g. \"=SUM(B2:B9)\"), null leaves a cell unchanged, \"\" empties it. " +
    "Dates: a formula like \"=DATE(2025,3,15)\" or an ISO string \"2025-03-15\".",
} as const;
const HEXS = { type: "string", description: "#RRGGBB" } as const;
const STYLE = {
  type: "object",
  description: "how matching cells look",
  properties: { fill: HEXS, font_color: HEXS, bold: { type: "boolean" } },
  additionalProperties: false,
} as const;
const OPS = { type: "string", enum: [...OPERATORS] } as const;
const SHEET = { type: "string", description: "sheet name (default: the active sheet)" } as const;

type Tool = Anthropic.Beta.BetaTool;
const tool = (name: ExcelToolName, description: string, properties: Record<string, unknown>, required: string[]): Tool => ({
  name,
  description,
  input_schema: { type: "object", properties, required, additionalProperties: false },
});

export const EXCEL_TOOLS: Tool[] = [
  tool("write_cells",
    "Write values and formulas into cells, starting at the top-left cell of range (the block takes the size of values). The way to " +
      "enter data, build a table, add headers, add a calculated column or fix values. A formula with relative references " +
      "that should repeat down a column is better done with fill_formula.",
    { range: RANGE, values: GRID }, ["range", "values"]),
  tool("fill_formula",
    "Put one formula into every cell of a range, written for its top-left cell: relative references move as if the fill handle " +
      "dragged it (\"=C2*D2\" in E2:E50 gives =C3*D3 in E3…). English function names, commas between arguments. " +
      "Dynamic-array formulas (FILTER, UNIQUE, SORT, XLOOKUP…) go in one cell with write_cells.",
    { range: RANGE, formula: { type: "string" } }, ["range", "formula"]),
  tool("clear_range", "Clear cells: all (contents and formats), only contents, or only formats.",
    { range: RANGE, what: { type: "string", enum: ["all", "contents", "formats"] } }, ["range", "what"]),
  tool("insert_cells",
    "Insert empty cells, shifting the others: whole rows (\"5:7\" inserts three rows above row 5, shift down), whole columns " +
      "(\"C:C\" inserts one before C, shift right), or a block.",
    { range: RANGE, shift: { type: "string", enum: ["down", "right"] } }, ["range", "shift"]),
  tool("delete_cells", "Delete cells, shifting the rest: whole rows (\"5:7\", shift up), whole columns (\"C:D\", shift left), or a block.",
    { range: RANGE, shift: { type: "string", enum: ["up", "left"] } }, ["range", "shift"]),
  tool("copy_range", "Copy cells to another place (top-left cell is enough): everything, only values (turns formulas into their results), only formulas, or only formats; optionally transposed.",
    { source: RANGE, destination: RANGE, paste: { type: "string", enum: ["all", "values", "formulas", "formats"] }, transpose: { type: "boolean" } },
    ["source", "destination"]),
  tool("move_range", "Move (cut and paste) cells to another place; formulas pointing at them follow.",
    { source: RANGE, destination: RANGE }, ["source", "destination"]),
  tool("autofill", "Continue a series or pattern like Excel's fill handle: source holds the start (\"A2:A3\" with 1, 2 or Jan, Feb), destination the whole range including source (\"A2:A50\").",
    { source: RANGE, destination: RANGE, kind: { type: "string", enum: ["default", "copy", "series", "formats", "values"] } }, ["source", "destination"]),
  tool("sort_range",
    "Sort a range or table by one or more columns (first is the main key). has_headers: the first row is a header that stays on top (default true; ignored for tables).",
    {
      range: RANGE,
      by: { type: "array", items: { type: "object", properties: { column: COLUMN, ascending: { type: "boolean", description: "default true" } }, required: ["column"], additionalProperties: false } },
      has_headers: { type: "boolean" }, match_case: { type: "boolean" },
    }, ["range", "by"]),
  tool("filter_range",
    "AutoFilter a range or table by one column: keep only some values, or a condition, or the top/bottom items. clear: true removes the filters of the range's sheet (or of the table).",
    {
      range: RANGE, column: COLUMN,
      values: { type: "array", items: { type: "string" }, description: "show only these values (as displayed)" },
      condition: {
        type: "object",
        properties: { operator: { type: "string", enum: [">", "<", ">=", "<=", "=", "<>", "contains", "begins_with", "ends_with"] }, value: { type: ["string", "number"] } },
        required: ["operator", "value"], additionalProperties: false,
      },
      top: {
        type: "object",
        properties: { count: { type: "integer" }, percent: { type: "boolean" }, bottom: { type: "boolean" } },
        required: ["count"], additionalProperties: false,
      },
      clear: { type: "boolean" },
    }, ["range"]),
  tool("remove_duplicates", "Delete rows that repeat, comparing the given columns (default: all columns of the range). has_headers default true.",
    { range: RANGE, columns: { type: "array", items: COLUMN }, has_headers: { type: "boolean" } }, ["range"]),
  tool("find_replace", "Find and replace text in cell values (and formulas) of one sheet, or of every sheet when sheet is not given.",
    { find: { type: "string" }, replace: { type: "string" }, sheet: SHEET, match_case: { type: "boolean" }, whole_cell: { type: "boolean" } },
    ["find", "replace"]),
  tool("transliterate",
    "Convert the Uzbek text of cells between alphabets, exactly and locally (no AI rewriting): to latin (oʻ, gʻ, sh, ch), " +
      "new_latin (ö, ğ, ş, ç) or cyrillic. Formulas and numbers are left alone. Prefer it to rewriting the text yourself.",
    { range: RANGE, to: { type: "string", enum: ["latin", "new_latin", "cyrillic"] } }, ["range", "to"]),

  tool("format_cells",
    "Format cells: number format (Excel codes: \"#,##0\", \"#,##0.00\", \"0%\", \"0.0%\", \"dd.mm.yyyy\", \"mmm yyyy\", " +
      "\"# ##0 \\\"soʻm\\\"\", \"[$$-en-US]#,##0.00\", \"@\" for text), font, fill colour (or none), horizontal/vertical alignment, " +
      "wrap text, indent, text rotation.",
    {
      range: RANGE, number_format: { type: "string" },
      font: {
        type: "object",
        properties: {
          name: { type: "string" }, size: { type: "number" }, bold: { type: "boolean" }, italic: { type: "boolean" },
          underline: { type: "boolean" }, strike: { type: "boolean" }, color: HEXS,
        },
        additionalProperties: false,
      },
      fill: { type: "string", description: "#RRGGBB or none" },
      align: { type: "string", enum: ["general", "left", "center", "right", "justify", "center_across"] },
      valign: { type: "string", enum: ["top", "middle", "bottom"] },
      wrap: { type: "boolean" }, indent: { type: "integer" }, rotation: { type: "integer", description: "degrees, -90..90" },
    }, ["range"]),
  tool("set_borders", "Draw cell borders: all lines, the outline, inside lines, one side, or none (removes them). Default thin black.",
    {
      range: RANGE,
      where: { type: "string", enum: ["all", "outline", "inside", "inside_horizontal", "inside_vertical", "top", "bottom", "left", "right", "none"] },
      style: { type: "string", enum: ["thin", "medium", "thick", "double", "dashed", "dotted"] }, color: HEXS,
    }, ["range", "where"]),
  tool("merge_cells", "Merge cells into one (merge), merge each row separately (merge_across), or unmerge. center: also center the text.",
    { range: RANGE, action: { type: "string", enum: ["merge", "merge_across", "unmerge"] }, center: { type: "boolean" } }, ["range", "action"]),
  tool("rows_columns",
    "Size or hide rows and columns: column_width in characters (Excel's unit, default 8.43), row_height in points (default 15), " +
      "autofit to the contents, hidden.",
    {
      range: RANGE, column_width: { type: "number" }, row_height: { type: "number" },
      autofit: { type: "string", enum: ["columns", "rows", "both"] }, hidden: { type: "boolean" },
    }, ["range"]),
  tool("conditional_format",
    "Add conditional formatting: color_scale (colors: 2 or 3, low→high), data_bar (color), icon_set (icons), cell_value " +
      "(operator, value, value2 for between), text_contains (text), top_bottom (rank, percent, bottom), above_average, " +
      "below_average, duplicates, unique, blanks, formula (a formula for the top-left cell that is TRUE where the format applies, " +
      "e.g. \"=$D2<TODAY()\"). All but scales, bars and icons need style. clear removes the range's conditional formats.",
    {
      range: RANGE,
      type: { type: "string", enum: ["color_scale", "data_bar", "icon_set", "cell_value", "text_contains", "top_bottom", "above_average", "below_average", "duplicates", "unique", "blanks", "formula", "clear"] },
      colors: { type: "array", items: HEXS }, color: HEXS, icons: { type: "string", enum: [...ICON_SETS] },
      operator: OPS, value: { type: ["string", "number"], description: "a number, text or formula (\"=$B$1\")" }, value2: { type: ["string", "number"] },
      text: { type: "string" }, rank: { type: "integer" }, percent: { type: "boolean" }, bottom: { type: "boolean" },
      formula: { type: "string" }, style: STYLE,
    }, ["range", "type"]),
  tool("data_validation",
    "Restrict what can be typed in cells: a dropdown list (list of values, or source: a range holding them), whole numbers, " +
      "decimals, dates (min/max as \"2025-01-01\" or a formula), text length, or a custom formula. Optional input and error " +
      "messages. clear removes the rule.",
    {
      range: RANGE,
      type: { type: "string", enum: ["list", "whole_number", "decimal", "date", "text_length", "custom", "clear"] },
      list: { type: "array", items: { type: "string" } }, source: RANGE, operator: OPS,
      min: { type: ["number", "string"] }, max: { type: ["number", "string"] }, formula: { type: "string" },
      input_message: { type: "string" }, error_message: { type: "string" }, allow_blank: { type: "boolean" },
    }, ["range", "type"]),
  tool("freeze_panes", "Freeze the top rows and/or left columns of a sheet so they stay visible while scrolling; 0 and 0 unfreezes.",
    { sheet: SHEET, rows: { type: "integer" }, columns: { type: "integer" } }, ["rows", "columns"]),

  tool("create_table",
    "Turn a range into an Excel table (filter buttons, banded rows, structured references like Table1[Narx]). Styles: " +
      "TableStyleLight1-21, TableStyleMedium1-28 (Medium2 is the default blue), TableStyleDark1-11.",
    { range: RANGE, has_headers: { type: "boolean" }, name: { type: "string", description: "no spaces, e.g. Sotuvlar" }, style: { type: "string" } },
    ["range", "has_headers"]),
  tool("edit_table",
    "Change an existing table (by name): rename, style, total row (show_totals and functions per column), banded rows/columns, " +
      "first/last column emphasis, filter buttons, add rows at the end, add a column (name plus a formula with structured references " +
      "such as \"=[@Soni]*[@Narx]\", or values), or convert it back to a normal range.",
    {
      table: { type: "string" }, rename: { type: "string" }, style: { type: "string" }, show_totals: { type: "boolean" },
      totals: { type: "array", items: { type: "object", properties: { column: COLUMN, function: { type: "string", enum: [...TOTALS] } }, required: ["column", "function"], additionalProperties: false } },
      banded_rows: { type: "boolean" }, banded_columns: { type: "boolean" }, first_column: { type: "boolean" }, last_column: { type: "boolean" },
      filter_buttons: { type: "boolean" }, add_rows: GRID,
      add_column: {
        type: "object",
        properties: { name: { type: "string" }, formula: { type: "string" }, values: { type: "array", items: CELL_VALUE } },
        required: ["name"], additionalProperties: false,
      },
      convert_to_range: { type: "boolean" },
    }, ["table"]),
  tool("create_chart",
    "Make a chart from data (headers included, first column usually the categories). Put it at position (a cell: its top-left " +
      "corner; default next to the data) on sheet (default the data's sheet). Sizes in cm (default 15×7.5).",
    {
      source: RANGE, type: { type: "string", enum: [...CHART_TYPES] }, sheet: SHEET, position: RANGE,
      title: { type: "string" }, name: { type: "string" },
      series_by: { type: "string", enum: ["auto", "rows", "columns"] },
      legend: { type: "string", enum: ["right", "bottom", "top", "left", "none"] }, data_labels: { type: "boolean" },
      x_title: { type: "string" }, y_title: { type: "string" }, width_cm: { type: "number" }, height_cm: { type: "number" },
    }, ["source", "type"]),
  tool("edit_chart",
    "Change an existing chart (by name, on sheet): type, title (\"\" removes it), data source, legend, data labels, axis titles, " +
      "series colours (in order), or delete it.",
    {
      chart: { type: "string" }, sheet: SHEET, type: { type: "string", enum: [...CHART_TYPES] }, title: { type: "string" }, source: RANGE,
      legend: { type: "string", enum: ["right", "bottom", "top", "left", "none"] }, data_labels: { type: "boolean" },
      x_title: { type: "string" }, y_title: { type: "string" }, colors: { type: "array", items: HEXS }, delete: { type: "boolean" },
    }, ["chart"]),
  tool("create_pivot",
    "Make a pivot table (svodka) from a range with headers or a table: rows, columns and filters are header names; values are " +
      "fields with how to summarize them (default sum). Put it at destination (a cell on an existing sheet, away from data) or on " +
      "a new sheet named new_sheet.",
    {
      source: RANGE, destination: RANGE, new_sheet: { type: "string" }, name: { type: "string" },
      rows: { type: "array", items: COLUMN }, columns: { type: "array", items: COLUMN },
      values: {
        type: "array",
        items: {
          type: "object",
          properties: { field: COLUMN, summarize: { type: "string", enum: [...SUMMARIES] }, number_format: { type: "string" } },
          required: ["field"], additionalProperties: false,
        },
      },
      filters: { type: "array", items: COLUMN }, style: { type: "string", description: "PivotStyleLight16, PivotStyleMedium9…" },
    }, ["source", "values"]),

  tool("manage_sheet",
    "Work with sheets: add (sheet: the new name), rename (new_name), delete, copy (new_name for the copy), hide, unhide, activate, " +
      "tab_color (color or none), move (position from 0).",
    {
      action: { type: "string", enum: ["add", "rename", "delete", "copy", "hide", "unhide", "activate", "tab_color", "move"] },
      sheet: { type: "string" }, new_name: { type: "string" }, position: { type: "integer" }, color: { type: "string", description: "#RRGGBB or none" },
    }, ["action", "sheet"]),
  tool("define_name", "Define a workbook name for a range or constant (refers_to: \"=Sozlamalar!$B$2\" or \"=0.12\"), point an existing name somewhere else, or delete one.",
    { name: { type: "string" }, refers_to: { type: "string" }, comment: { type: "string" }, delete: { type: "boolean" } }, ["name"]),
  tool("add_comment", "Add a comment to a cell.", { cell: RANGE, text: { type: "string" } }, ["cell", "text"]),
  tool("set_hyperlink", "Make a cell a link: to a web address (url) or to a place in the workbook (place: \"Hisobot!A1\"); text is what the cell shows.",
    { cell: RANGE, url: { type: "string" }, place: RANGE, text: { type: "string" }, tooltip: { type: "string" } }, ["cell"]),
  tool("group_rows_columns", "Group (outline) rows (\"5:12\") or columns (\"C:F\") so they can be collapsed, optionally collapsed now; or ungroup.",
    { range: RANGE, action: { type: "string", enum: ["group", "ungroup"] }, collapse: { type: "boolean" } }, ["range", "action"]),
  tool("protect_sheet", "Protect a sheet from changes (optionally with a password and allowed operations) or unprotect it.",
    {
      sheet: SHEET, protect: { type: "boolean" }, password: { type: "string" },
      allow_formatting: { type: "boolean" }, allow_sorting: { type: "boolean" }, allow_filtering: { type: "boolean" },
      allow_insert_rows: { type: "boolean" }, allow_delete_rows: { type: "boolean" },
    }, ["protect"]),
  tool("page_layout",
    "Print setup of a sheet: orientation, paper, margins in cm, fit to N pages wide/tall (0 = automatic), print area, rows " +
      "repeated on each page (title_rows \"1:2\"), center horizontally, print gridlines, header and footer text (centre; &P page " +
      "number, &N page count, &D date).",
    {
      sheet: SHEET, orientation: { type: "string", enum: ["portrait", "landscape"] }, paper: { type: "string", enum: [...PAPER_SIZES] },
      margins_cm: {
        type: "object", properties: { top: { type: "number" }, bottom: { type: "number" }, left: { type: "number" }, right: { type: "number" } },
        required: ["top", "bottom", "left", "right"], additionalProperties: false,
      },
      fit_width: { type: "integer" }, fit_height: { type: "integer" }, print_area: RANGE, title_rows: { type: "string" },
      center_horizontally: { type: "boolean" }, gridlines: { type: "boolean" }, header: { type: "string" }, footer: { type: "string" },
    }, []),
  tool("sheet_view", "Show or hide a sheet's gridlines and row/column headings on screen.",
    { sheet: SHEET, gridlines: { type: "boolean" }, headings: { type: "boolean" } }, []),
  tool("insert_image", "Put a picture the user attached in this conversation (by file name) on a sheet, its top-left corner at cell.",
    { image: { type: "string", description: "the attached file's name" }, cell: RANGE, width_cm: { type: "number" } }, ["image", "cell"]),
  tool("select_range", "Select a range (activating its sheet), to show the user the result. Use it last.", { range: RANGE }, ["range"]),
];

/** Check a tool call. Returns the action, or a message for Claude saying what is wrong. */
export function parseExcelToolCall(name: string, input: unknown): { ok: true; action: ExcelAction } | { ok: false; error: string } {
  const res = ExcelAction.safeParse({ ...(typeof input === "object" && input ? input : {}), tool: name });
  if (res.success) return { ok: true, action: res.data };
  const issues = res.error.issues.slice(0, 3).map((i) => `${i.path.join(".") || "input"}: ${i.message}`).join("; ");
  return { ok: false, error: `Invalid ${name} call (${issues}). Fix the input and call the tool again.` };
}
