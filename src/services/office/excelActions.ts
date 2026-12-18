// Workbook actions made by the chat (backend/src/ai/excelTools.ts), run here in Excel as soon as the
// answer ends. Each action runs in its own Excel.run, in order, and reports its own result; one
// failing doesn't stop the rest. Before an action changes cells, what it will change is saved
// (contents, number formats and cell formatting), so the whole answer can be undone in one click
// when every action that ran is one that can be undone.

import { convert, detectScript, type Script } from "../../modules/transliteration/alifbo";
import { columnIndex, excelSupports } from "./excelWorkbook";

export type CellValue = string | number | boolean | null;
type Op = "between" | "not_between" | "equal" | "not_equal" | "greater" | "less" | "greater_or_equal" | "less_or_equal";
interface CfStyle { fill?: string; font_color?: string; bold?: boolean }

export type ExcelAction =
  | { tool: "write_cells"; range: string; values: CellValue[][] }
  | { tool: "fill_formula"; range: string; formula: string }
  | { tool: "clear_range"; range: string; what: "all" | "contents" | "formats" }
  | { tool: "insert_cells"; range: string; shift: "down" | "right" }
  | { tool: "delete_cells"; range: string; shift: "up" | "left" }
  | { tool: "copy_range"; source: string; destination: string; paste?: "all" | "values" | "formulas" | "formats"; transpose?: boolean }
  | { tool: "move_range"; source: string; destination: string }
  | { tool: "autofill"; source: string; destination: string; kind?: "default" | "copy" | "series" | "formats" | "values" }
  | { tool: "sort_range"; range: string; by: { column: string; ascending?: boolean }[]; has_headers?: boolean; match_case?: boolean }
  | {
    tool: "filter_range"; range: string; column?: string; values?: string[];
    condition?: { operator: ">" | "<" | ">=" | "<=" | "=" | "<>" | "contains" | "begins_with" | "ends_with"; value: string | number };
    top?: { count: number; percent?: boolean; bottom?: boolean }; clear?: boolean;
  }
  | { tool: "remove_duplicates"; range: string; columns?: string[]; has_headers?: boolean }
  | { tool: "find_replace"; find: string; replace: string; sheet?: string; match_case?: boolean; whole_cell?: boolean }
  | { tool: "transliterate"; range: string; to: "latin" | "new_latin" | "cyrillic" }
  | {
    tool: "format_cells"; range: string; number_format?: string;
    font?: { name?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; color?: string };
    fill?: string; align?: "general" | "left" | "center" | "right" | "justify" | "center_across"; valign?: "top" | "middle" | "bottom";
    wrap?: boolean; indent?: number; rotation?: number;
  }
  | {
    tool: "set_borders"; range: string;
    where: "all" | "outline" | "inside" | "inside_horizontal" | "inside_vertical" | "top" | "bottom" | "left" | "right" | "none";
    style?: "thin" | "medium" | "thick" | "double" | "dashed" | "dotted"; color?: string;
  }
  | { tool: "merge_cells"; range: string; action: "merge" | "merge_across" | "unmerge"; center?: boolean }
  | { tool: "rows_columns"; range: string; column_width?: number; row_height?: number; autofit?: "columns" | "rows" | "both"; hidden?: boolean }
  | {
    tool: "conditional_format"; range: string;
    type: "color_scale" | "data_bar" | "icon_set" | "cell_value" | "text_contains" | "top_bottom" | "above_average" | "below_average"
      | "duplicates" | "unique" | "blanks" | "formula" | "clear";
    colors?: string[]; color?: string; icons?: string; operator?: Op; value?: string | number; value2?: string | number;
    text?: string; rank?: number; percent?: boolean; bottom?: boolean; formula?: string; style?: CfStyle;
  }
  | {
    tool: "data_validation"; range: string; type: "list" | "whole_number" | "decimal" | "date" | "text_length" | "custom" | "clear";
    list?: string[]; source?: string; operator?: Op; min?: number | string; max?: number | string; formula?: string;
    input_message?: string; error_message?: string; allow_blank?: boolean;
  }
  | { tool: "freeze_panes"; sheet?: string; rows: number; columns: number }
  | { tool: "create_table"; range: string; has_headers: boolean; name?: string; style?: string }
  | {
    tool: "edit_table"; table: string; rename?: string; style?: string; show_totals?: boolean;
    totals?: { column: string; function: string }[]; banded_rows?: boolean; banded_columns?: boolean;
    first_column?: boolean; last_column?: boolean; filter_buttons?: boolean; add_rows?: CellValue[][];
    add_column?: { name: string; formula?: string; values?: CellValue[] }; convert_to_range?: boolean;
  }
  | {
    tool: "create_chart"; source: string; type: string; sheet?: string; position?: string; title?: string; name?: string;
    series_by?: "auto" | "rows" | "columns"; legend?: "right" | "bottom" | "top" | "left" | "none"; data_labels?: boolean;
    x_title?: string; y_title?: string; width_cm?: number; height_cm?: number;
  }
  | {
    tool: "edit_chart"; chart: string; sheet?: string; type?: string; title?: string; source?: string;
    legend?: "right" | "bottom" | "top" | "left" | "none"; data_labels?: boolean; x_title?: string; y_title?: string;
    colors?: string[]; delete?: boolean;
  }
  | {
    tool: "create_pivot"; source: string; destination?: string; new_sheet?: string; name?: string;
    rows?: string[]; columns?: string[]; values: { field: string; summarize?: string; number_format?: string }[];
    filters?: string[]; style?: string;
  }
  | {
    tool: "manage_sheet"; action: "add" | "rename" | "delete" | "copy" | "hide" | "unhide" | "activate" | "tab_color" | "move";
    sheet: string; new_name?: string; position?: number; color?: string;
  }
  | { tool: "define_name"; name: string; refers_to?: string; comment?: string; delete?: boolean }
  | { tool: "add_comment"; cell: string; text: string }
  | { tool: "set_hyperlink"; cell: string; url?: string; place?: string; text?: string; tooltip?: string }
  | { tool: "group_rows_columns"; range: string; action: "group" | "ungroup"; collapse?: boolean }
  | {
    tool: "protect_sheet"; sheet?: string; protect: boolean; password?: string; allow_formatting?: boolean; allow_sorting?: boolean;
    allow_filtering?: boolean; allow_insert_rows?: boolean; allow_delete_rows?: boolean;
  }
  | {
    tool: "page_layout"; sheet?: string; orientation?: "portrait" | "landscape"; paper?: string;
    margins_cm?: { top: number; bottom: number; left: number; right: number }; fit_width?: number; fit_height?: number;
    print_area?: string; title_rows?: string; center_horizontally?: boolean; gridlines?: boolean; header?: string; footer?: string;
  }
  | { tool: "sheet_view"; sheet?: string; gridlines?: boolean; headings?: boolean }
  | { tool: "insert_image"; image: string; cell: string; width_cm?: number }
  | { tool: "select_range"; range: string };

export type ExcelTool = ExcelAction["tool"];

export const EXCEL_TOOL_NAMES: readonly ExcelTool[] = [
  "write_cells", "fill_formula", "clear_range", "insert_cells", "delete_cells", "copy_range", "move_range", "autofill",
  "sort_range", "filter_range", "remove_duplicates", "find_replace", "transliterate", "format_cells", "set_borders",
  "merge_cells", "rows_columns", "conditional_format", "data_validation", "freeze_panes", "create_table", "edit_table",
  "create_chart", "edit_chart", "create_pivot", "manage_sheet", "define_name", "add_comment", "set_hyperlink",
  "group_rows_columns", "protect_sheet", "page_layout", "sheet_view", "insert_image", "select_range",
];
// Arrays, not Sets built from a list: Office 2016/2019 (IE11) shares this module, and its Set ignores the list.
const TOOLS: readonly string[] = EXCEL_TOOL_NAMES;

/** Keep only well-formed actions of known kinds (the server checks them fully). */
export function readExcelActions(raw: unknown): ExcelAction[] {
  if (!Array.isArray(raw)) return [];
  return raw.filter((a): a is ExcelAction => !!a && typeof a === "object" && TOOLS.indexOf(String((a as { tool?: unknown }).tool)) >= 0);
}

export type ExcelActionError = "notFound" | "unsupported" | "failed";
export interface ExcelActionResult {
  ok: boolean;
  /** How many cells or rows changed, where that is countable. */
  count?: number;
  error?: ExcelActionError;
  /** Excel's own message, for the tooltip. */
  detail?: string;
}

/** What undoing an answer does, newest step first when run. Plain data, so it can live in the chat's state. */
export type UndoStep =
  | { kind: "cells"; sheet: string; address: string; formulas: unknown[][]; numberFormat: unknown[][]; props?: Excel.SettableCellProperties[][] }
  | { kind: "deleteSheet"; name: string }
  | { kind: "renameSheet"; from: string; to: string }
  | {
    kind: "sheetState"; name: string; visibility?: Excel.SheetVisibility | string; tabColor?: string; position?: number;
    gridlines?: boolean; headings?: boolean;
  }
  /** Frozen panes as they were: the frozen top-left range, or null when nothing was frozen. */
  | { kind: "freeze"; sheet: string; address: string | null }
  /** Unmerge the range, then merge again the areas that were merged before. */
  | { kind: "merge"; sheet: string; address: string; areas: string[] }
  /** Column widths and hidden state, row heights and hidden state, as they were. */
  | { kind: "rowsCols"; sheet: string; address: string; columns?: Excel.SettableColumnProperties[]; rows?: Excel.SettableRowProperties[] }
  | { kind: "deleteCf"; sheet: string; address: string; id: string }
  | {
    kind: "validation"; sheet: string; address: string; rule: Excel.DataValidationRule | null; ignoreBlanks?: boolean;
    prompt?: Excel.DataValidationPrompt; errorAlert?: Excel.DataValidationErrorAlert;
  }
  | { kind: "hyperlink"; sheet: string; address: string; link: Excel.RangeHyperlink | null }
  /** Take inserted cells out again. */
  | { kind: "deleteCells"; sheet: string; address: string; shift: "up" | "left" }
  /** Move cells back where they came from (full addresses, with the sheet). */
  | { kind: "moveBack"; from: string; to: string }
  | { kind: "deleteChart"; sheet: string; name: string }
  | { kind: "deletePivot"; name: string }
  | { kind: "unTable"; name: string }
  | { kind: "deleteName"; name: string }
  | { kind: "deleteComment"; address: string }
  | { kind: "deleteShape"; sheet: string; id: string }
  /** A chart's settings as they were, for those that edit_chart changed. */
  | {
    kind: "chart"; sheet: string; name: string; type?: string; title?: { text: string; visible: boolean };
    legend?: { visible: boolean; position: string }; dataLabels?: boolean;
    xTitle?: { text: string; visible: boolean }; yTitle?: { text: string; visible: boolean }; colors?: string[];
  }
  /** Page settings as they were, for those that page_layout changed. */
  | {
    kind: "pageLayout"; sheet: string; orientation?: string; paperSize?: string;
    margins?: { top: number; bottom: number; left: number; right: number }; zoom?: Excel.PageLayoutZoomOptions;
    printArea?: string | null; titleRows?: string | null; centerHorizontally?: boolean; printGridlines?: boolean;
    header?: string; footer?: string;
  }
  /** Protect the sheet again (with these options) or take the protection off, as it was. */
  | { kind: "protection"; sheet: string; protect: boolean; password?: string; options?: Excel.WorksheetProtectionOptions }
  /** Put deleted cells' place back (their contents come back from a "cells" step that runs after). */
  | { kind: "insertCells"; sheet: string; address: string; shift: "down" | "right" }
  /** The sheet's AutoFilter as it was: its range and each column's criteria, or no AutoFilter (address null). */
  | { kind: "autoFilter"; sheet: string; address: string | null; criteria: (Excel.FilterCriteria | null)[] }
  /** A table's column filters as they were. */
  | { kind: "tableFilter"; table: string; criteria: (Excel.FilterCriteria | null)[] }
  /** A table's look as it was, for the settings edit_table changed. */
  | {
    kind: "tableProps"; table: string; style?: string; bandedRows?: boolean; bandedColumns?: boolean;
    firstColumn?: boolean; lastColumn?: boolean; filterButton?: boolean; showTotals?: boolean;
  }
  /** Take out the rows added at the end of a table (index of the first one in the data body). */
  | { kind: "deleteTableRows"; table: string; index: number; count: number }
  | { kind: "deleteTableColumn"; table: string; column: string }
  | { kind: "renameTable"; from: string; to: string }
  /** Define again a name that was deleted. */
  | { kind: "addName"; name: string; formula: string; comment?: string; visible?: boolean }
  /** A name's formula and comment as they were before it was defined anew. */
  | { kind: "nameFormula"; name: string; formula: string; comment: string }
  /**
   * Conditional formats as they were: clear the areas, then add the rules again with their priorities.
   * Every rule that touched the areas is in the list, and lies inside them.
   */
  | { kind: "restoreCf"; sheet: string; areas: string; rules: CfSnapshot[] }
  /** Take the grouping back: ungroup what was grouped, or group again what was ungrouped. */
  | { kind: "group"; sheet: string; address: string; by: "ByRows" | "ByColumns"; group: boolean };

/** The look of a conditional format, as plain data. */
interface CfFormat {
  fill?: string;
  font?: { bold?: boolean; italic?: boolean; color?: string; strikethrough?: boolean; underline?: string };
  numberFormat?: unknown;
  borders?: { side: string; style: string; color?: string }[];
}

/** One conditional format rule, enough to add it again. */
export interface CfSnapshot {
  type: string;
  /** Where it applies, without the sheet. */
  areas: string;
  priority: number;
  stopIfTrue?: boolean;
  rule?: Record<string, unknown>;
  format?: CfFormat;
  colorScale?: Record<string, unknown>;
  dataBar?: Record<string, unknown>;
  iconSet?: Record<string, unknown>;
}

/** The sheets an answer would delete. Deleting a sheet can't be undone, so such answers wait for the user to confirm. */
export const sheetsDeleted = (actions: readonly ExcelAction[]): string[] =>
  actions.flatMap((a) => (a.tool === "manage_sheet" && a.action === "delete" ? [a.sheet] : []));

export interface ExcelApplyOutcome {
  results: ExcelActionResult[];
  /** Steps that undo every action that ran, or null when some of them cannot be undone. */
  undo: UndoStep[] | null;
}

export interface ExcelApplyOptions {
  /** The sheet that was active when the user asked: ranges without a sheet name are on it. */
  activeSheet?: string;
  /** Pictures attached in the conversation, by file name (base64), for insert_image. */
  images?: Readonly<Record<string, string>>;
}

/** Cells whose state is saved for undo, at most, over one answer. */
const UNDO_CELLS = 60_000;
/** Ranges bigger than this are clipped to the sheet's used part before cell-by-cell work. */
const BIG_RANGE = 200_000;
const PT_PER_CM = 28.3465;

class Failure extends Error {
  constructor(public readonly code: ExcelActionError, detail?: string) {
    super(detail ?? code);
  }
}

const need = (version: string) => {
  if (!excelSupports(version)) throw new Failure("unsupported");
};

// ── References ────────────────────────────────────────────────────────────────

const ADDRESS = /^\$?[A-Za-z]{1,3}\$?\d{1,7}(:\$?[A-Za-z]{1,3}\$?\d{1,7})?$|^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$|^\$?\d{1,7}:\$?\d{1,7}$/;

/** "'Oylik hisobot'!A1:B2" → ["Oylik hisobot", "A1:B2"]; "A1" → [null, "A1"]. */
export function splitRef(ref: string): [string | null, string] {
  const s = ref.trim();
  const bang = s.lastIndexOf("!");
  if (bang < 0) return [null, s];
  let sheet = s.slice(0, bang).trim();
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
  return [sheet, s.slice(bang + 1).trim()];
}

export const isAddress = (s: string) => ADDRESS.test(s.trim());
/** A single column letter ("C"), not a header text. */
const isColumnLetter = (s: string) => /^[A-Za-z]{1,3}$/.test(s.trim()) && columnIndex(s.trim()) < 16_384;

interface Resolved {
  range: Excel.Range;
  sheet: Excel.Worksheet;
  /** Set when the reference names a whole table. */
  table?: Excel.Table;
}

function sheetOf(context: Excel.RequestContext, name: string | null | undefined, opts: ExcelApplyOptions): Excel.Worksheet {
  const ws = context.workbook.worksheets;
  if (name) return ws.getItem(name);
  return opts.activeSheet ? ws.getItem(opts.activeSheet) : ws.getActiveWorksheet();
}

/** Find what a reference names: an address, a table, a table column or a defined name. */
async function resolve(context: Excel.RequestContext, ref: string, opts: ExcelApplyOptions): Promise<Resolved> {
  const [sheetName, addr] = splitRef(ref);
  if (sheetName !== null || isAddress(addr)) {
    const sheet = sheetOf(context, sheetName, opts);
    const range = sheet.getRange(addr.replace(/\$/g, ""));
    range.load("address");
    try {
      await context.sync();
    } catch (err) {
      throw new Failure("notFound", (err as Error).message);
    }
    return { range, sheet };
  }
  const col = /^([^[\]]+)\[([^[\]]+)\]$/.exec(addr);
  if (col) {
    const table = context.workbook.tables.getItemOrNullObject((col[1] as string).trim());
    await context.sync();
    if (table.isNullObject) throw new Failure("notFound");
    const column = table.columns.getItemOrNullObject((col[2] as string).trim());
    await context.sync();
    if (column.isNullObject) throw new Failure("notFound");
    const range = column.getDataBodyRange();
    return { range, sheet: table.worksheet };
  }
  const table = context.workbook.tables.getItemOrNullObject(addr);
  const name = context.workbook.names.getItemOrNullObject(addr);
  await context.sync();
  if (!table.isNullObject) return { range: table.getRange(), sheet: table.worksheet, table };
  if (!name.isNullObject) {
    const range = name.getRangeOrNullObject();
    range.load("address");
    await context.sync();
    if (range.isNullObject) throw new Failure("notFound");
    return { range, sheet: range.worksheet };
  }
  throw new Failure("notFound");
}

/** Whole rows or columns are cut to the part of the sheet in use, so cell-by-cell work stays small. */
async function clip(context: Excel.RequestContext, r: Resolved): Promise<Excel.Range> {
  const { range, sheet } = r;
  range.load("rowIndex,columnIndex,rowCount,columnCount");
  const used = sheet.getUsedRangeOrNullObject();
  used.load("rowIndex,columnIndex,rowCount,columnCount");
  await context.sync();
  if (range.rowCount * range.columnCount <= BIG_RANGE || used.isNullObject) return range;
  const lastRow = Math.min(range.rowIndex + range.rowCount, used.rowIndex + used.rowCount);
  const lastCol = Math.min(range.columnIndex + range.columnCount, used.columnIndex + used.columnCount);
  const rows = Math.max(1, lastRow - range.rowIndex);
  const cols = Math.max(1, lastCol - range.columnIndex);
  return sheet.getRangeByIndexes(range.rowIndex, range.columnIndex, rows, cols);
}

/** A column of a range or table, given as a letter or a header text → its offset from the range's first column. */
async function columnOffset(context: Excel.RequestContext, range: Excel.Range, column: string, table?: Excel.Table): Promise<number> {
  const header = table ? table.getHeaderRowRange() : range.getRow(0);
  header.load("values");
  range.load("columnIndex,columnCount");
  await context.sync();
  const names = (header.values[0] ?? []).map((v) => String(v).trim().toLowerCase());
  const want = column.trim().toLowerCase();
  const byName = names.indexOf(want);
  if (table && byName >= 0) return byName;
  if (isColumnLetter(column)) {
    const off = columnIndex(column) - range.columnIndex;
    if (off >= 0 && off < range.columnCount) return off;
  }
  if (byName >= 0) return byName;
  throw new Failure("notFound", `column ${column}`);
}

// ── Undo ──────────────────────────────────────────────────────────────────────

const CELL_PROPS: Excel.CellPropertiesLoadOptions = {
  format: {
    fill: { color: true },
    font: { bold: true, italic: true, color: true, name: true, size: true, underline: true, strikethrough: true },
    horizontalAlignment: true, verticalAlignment: true, wrapText: true, indentLevel: true, textOrientation: true,
    borders: { color: true, style: true, weight: true },
  },
};

/**
 * Text that Excel would turn into something else when written back through `formulas` ("00123" → 123,
 * "+998 90…" → a formula, "TRUE" → a boolean, "1.2" → a date or number) gets a leading apostrophe, the
 * way Excel itself keeps it text.
 */
export function needsApostrophe(text: string): boolean {
  if (!text) return false;
  return /^[+\-@]/.test(text) || /^[\d\s.,:/%$-]+$/.test(text) || /^(true|false)$/i.test(text.trim());
}

/** The formulas of a range, with text constants protected (needsApostrophe), so writing them back restores them. */
export function textSafe(formulas: unknown[][], valueTypes: readonly (readonly string[])[]): unknown[][] {
  return formulas.map((row, i) => row.map((f, j) =>
    typeof f === "string" && !f.startsWith("=") && valueTypes[i]?.[j] === "String" && needsApostrophe(f) ? `'${f}` : f));
}

class UndoLog {
  steps: UndoStep[] = [];
  cells = 0;
  /** Some action that ran cannot be undone, or there was too much to save. */
  broken = false;

  /** Save the state of these cells before they change. */
  async saveCells(context: Excel.RequestContext, range: Excel.Range): Promise<void> {
    if (this.broken) return;
    range.load("address,rowCount,columnCount");
    await context.sync();
    const n = range.rowCount * range.columnCount;
    if (this.cells + n > UNDO_CELLS) {
      this.broken = true;
      return;
    }
    this.cells += n;
    range.load("formulas,numberFormat,valueTypes");
    const props = excelSupports("1.9") ? range.getCellProperties(CELL_PROPS) : null;
    await context.sync();
    const [sheet, address] = splitRef(range.address);
    this.steps.push({
      kind: "cells", sheet: sheet ?? "", address, formulas: textSafe(range.formulas, range.valueTypes), numberFormat: range.numberFormat,
      ...(props ? { props: props.value as Excel.SettableCellProperties[][] } : {}),
    });
  }

  add(step: UndoStep) {
    this.steps.push(step);
  }
}

/** Undo an answer: its steps, newest first. */
export async function undoExcelActions(steps: readonly UndoStep[]): Promise<void> {
  await Excel.run(async (context) => {
    const wb = context.workbook;
    for (const s of [...steps].reverse()) {
      switch (s.kind) {
        case "cells": {
          const range = wb.worksheets.getItem(s.sheet).getRange(s.address);
          range.formulas = s.formulas as unknown[][];
          range.numberFormat = s.numberFormat as unknown[][];
          if (s.props) range.setCellProperties(s.props);
          break;
        }
        case "deleteSheet": wb.worksheets.getItem(s.name).delete(); break;
        case "renameSheet": wb.worksheets.getItem(s.from).name = s.to; break;
        case "sheetState": {
          const ws = wb.worksheets.getItem(s.name);
          if (s.visibility !== undefined) ws.visibility = s.visibility as Excel.SheetVisibility;
          if (s.tabColor !== undefined) ws.tabColor = s.tabColor;
          if (s.position !== undefined) ws.position = s.position;
          if (s.gridlines !== undefined) ws.showGridlines = s.gridlines;
          if (s.headings !== undefined) ws.showHeadings = s.headings;
          break;
        }
        case "freeze": {
          const ws = wb.worksheets.getItem(s.sheet);
          ws.freezePanes.unfreeze();
          if (s.address) ws.freezePanes.freezeAt(ws.getRange(s.address));
          break;
        }
        case "merge": {
          const ws = wb.worksheets.getItem(s.sheet);
          ws.getRange(s.address).unmerge();
          for (const area of s.areas) ws.getRange(area).merge(false);
          break;
        }
        case "rowsCols": {
          const range = wb.worksheets.getItem(s.sheet).getRange(s.address);
          if (s.columns) range.setColumnProperties(s.columns);
          if (s.rows) range.setRowProperties(s.rows);
          break;
        }
        case "deleteCf": wb.worksheets.getItem(s.sheet).getRange(s.address).conditionalFormats.getItem(s.id).delete(); break;
        case "validation": {
          const dv = wb.worksheets.getItem(s.sheet).getRange(s.address).dataValidation;
          dv.clear();
          if (s.rule) {
            dv.rule = s.rule;
            if (s.ignoreBlanks !== undefined) dv.ignoreBlanks = s.ignoreBlanks;
            if (s.prompt) dv.prompt = s.prompt;
            if (s.errorAlert) dv.errorAlert = s.errorAlert;
          }
          break;
        }
        case "hyperlink": {
          const cell = wb.worksheets.getItem(s.sheet).getRange(s.address);
          if (s.link) cell.hyperlink = s.link;
          else cell.clear("Hyperlinks");
          break;
        }
        case "deleteCells":
          wb.worksheets.getItem(s.sheet).getRange(s.address).delete(s.shift === "up" ? "Up" : "Left");
          break;
        case "moveBack": {
          const [fs, fa] = splitRef(s.from);
          const [ts, ta] = splitRef(s.to);
          wb.worksheets.getItem(fs ?? "").getRange(fa).moveTo(wb.worksheets.getItem(ts ?? "").getRange(ta));
          break;
        }
        case "deleteChart": wb.worksheets.getItem(s.sheet).charts.getItem(s.name).delete(); break;
        case "deletePivot": wb.pivotTables.getItem(s.name).delete(); break;
        case "unTable": wb.tables.getItem(s.name).convertToRange(); break;
        case "deleteName": wb.names.getItem(s.name).delete(); break;
        case "deleteComment": wb.comments.getItemByCell(s.address).delete(); break;
        case "deleteShape": wb.worksheets.getItem(s.sheet).shapes.getItem(s.id).delete(); break;
        case "chart": {
          const chart = wb.worksheets.getItem(s.sheet).charts.getItem(s.name);
          if (s.type) chart.chartType = s.type as Excel.ChartType;
          if (s.title) {
            chart.title.text = s.title.text;
            chart.title.visible = s.title.visible;
          }
          if (s.legend) {
            chart.legend.visible = s.legend.visible;
            if (s.legend.visible) chart.legend.position = s.legend.position as Excel.ChartLegendPosition;
          }
          if (s.dataLabels !== undefined) chart.dataLabels.showValue = s.dataLabels;
          if (s.xTitle) {
            chart.axes.categoryAxis.title.text = s.xTitle.text;
            chart.axes.categoryAxis.title.visible = s.xTitle.visible;
          }
          if (s.yTitle) {
            chart.axes.valueAxis.title.text = s.yTitle.text;
            chart.axes.valueAxis.title.visible = s.yTitle.visible;
          }
          s.colors?.forEach((c, i) => {
            if (c) chart.series.getItemAt(i).format.fill.setSolidColor(c);
          });
          break;
        }
        case "pageLayout": {
          const ws = wb.worksheets.getItem(s.sheet);
          const pl = ws.pageLayout;
          if (s.orientation) pl.orientation = s.orientation as Excel.PageOrientation;
          if (s.paperSize) pl.paperSize = s.paperSize as Excel.PaperType;
          if (s.margins) {
            pl.topMargin = s.margins.top;
            pl.bottomMargin = s.margins.bottom;
            pl.leftMargin = s.margins.left;
            pl.rightMargin = s.margins.right;
          }
          if (s.zoom) pl.zoom = s.zoom;
          // With no print area or title rows before, the sheet's built-in name for them is removed.
          if (s.printArea !== undefined) {
            if (s.printArea) pl.setPrintArea(s.printArea);
            else ws.names.getItem("Print_Area").delete();
          }
          if (s.titleRows !== undefined) {
            if (s.titleRows) pl.setPrintTitleRows(s.titleRows);
            else ws.names.getItem("Print_Titles").delete();
          }
          if (s.centerHorizontally !== undefined) pl.centerHorizontally = s.centerHorizontally;
          if (s.printGridlines !== undefined) pl.printGridlines = s.printGridlines;
          if (s.header !== undefined) pl.headersFooters.defaultForAllPages.centerHeader = s.header;
          if (s.footer !== undefined) pl.headersFooters.defaultForAllPages.centerFooter = s.footer;
          break;
        }
        case "protection": {
          const p = wb.worksheets.getItem(s.sheet).protection;
          if (s.protect) p.protect(s.options, s.password || undefined);
          else p.unprotect(s.password || undefined);
          break;
        }
        case "insertCells":
          wb.worksheets.getItem(s.sheet).getRange(s.address).insert(s.shift === "down" ? "Down" : "Right");
          break;
        case "autoFilter": {
          const ws = wb.worksheets.getItem(s.sheet);
          ws.autoFilter.load("enabled");
          await context.sync();
          if (ws.autoFilter.enabled) ws.autoFilter.remove();
          await context.sync();
          if (s.address) {
            const range = ws.getRange(s.address);
            ws.autoFilter.apply(range);
            s.criteria.forEach((c, i) => {
              if (c) ws.autoFilter.apply(range, i, c);
            });
          }
          break;
        }
        case "tableFilter": {
          const table = wb.tables.getItem(s.table);
          table.clearFilters();
          s.criteria.forEach((c, i) => {
            if (c) table.columns.getItemAt(i).filter.apply(c);
          });
          break;
        }
        case "tableProps": {
          const t = wb.tables.getItem(s.table);
          if (s.style !== undefined) t.style = s.style;
          if (s.bandedRows !== undefined) t.showBandedRows = s.bandedRows;
          if (s.bandedColumns !== undefined) t.showBandedColumns = s.bandedColumns;
          if (s.firstColumn !== undefined) t.highlightFirstColumn = s.firstColumn;
          if (s.lastColumn !== undefined) t.highlightLastColumn = s.lastColumn;
          if (s.filterButton !== undefined) t.showFilterButton = s.filterButton;
          if (s.showTotals !== undefined) t.showTotals = s.showTotals;
          break;
        }
        case "deleteTableRows": {
          const rows = wb.tables.getItem(s.table).rows;
          for (let i = s.index + s.count - 1; i >= s.index; i--) rows.getItemAt(i).delete();
          break;
        }
        case "deleteTableColumn": wb.tables.getItem(s.table).columns.getItem(s.column).delete(); break;
        case "renameTable": wb.tables.getItem(s.from).name = s.to; break;
        case "addName": {
          const n = wb.names.add(s.name, s.formula, s.comment);
          if (s.visible === false) n.visible = false;
          break;
        }
        case "nameFormula": {
          const n = wb.names.getItem(s.name);
          n.formula = s.formula;
          n.comment = s.comment;
          break;
        }
        case "restoreCf": {
          const ws = wb.worksheets.getItem(s.sheet);
          ws.getRanges(s.areas).conditionalFormats.clearAll();
          await context.sync();
          for (const rule of [...s.rules].sort((x, y) => x.priority - y.priority)) addCf(ws, rule);
          break;
        }
        case "group": {
          const range = wb.worksheets.getItem(s.sheet).getRange(s.address);
          if (s.group) range.group(s.by);
          else {
            range.showGroupDetails(s.by);
            range.ungroup(s.by);
          }
          break;
        }
      }
      await context.sync();
    }
  });
}

// ── Helpers for the actions ───────────────────────────────────────────────────

/** Rows padded to one width (null keeps a cell as it is). */
function rectangle(values: readonly (readonly CellValue[])[]): CellValue[][] {
  const width = Math.max(...values.map((r) => r.length));
  return values.map((r) => [...r, ...Array<CellValue>(width - r.length).fill(null)]);
}

const fillArray = <T>(rows: number, cols: number, v: T): T[][] => Array.from({ length: rows }, () => Array<T>(cols).fill(v));

/** A rule's value as Excel wants it: numbers as they are, formulas kept, text quoted, ISO dates as DATE(). */
function ruleFormula(v: string | number | undefined): string | undefined {
  if (v === undefined) return undefined;
  if (typeof v === "number") return String(v);
  const s = v.trim();
  if (s.startsWith("=")) return s;
  if (/^-?\d+([.,]\d+)?$/.test(s)) return s.replace(",", ".");
  const d = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (d) return `=DATE(${Number(d[1])},${Number(d[2])},${Number(d[3])})`;
  return `="${s.replace(/"/g, '""')}"`;
}

const OPERATOR: Record<Op, string> = {
  between: "Between", not_between: "NotBetween", equal: "EqualTo", not_equal: "NotEqualTo",
  greater: "GreaterThan", less: "LessThan", greater_or_equal: "GreaterThanOrEqual", less_or_equal: "LessThanOrEqual",
};

const CHART_TYPE: Record<string, string> = {
  column: "ColumnClustered", stacked_column: "ColumnStacked", stacked_column_100: "ColumnStacked100", bar: "BarClustered",
  stacked_bar: "BarStacked", line: "Line", line_markers: "LineMarkers", stacked_line: "LineStacked", pie: "Pie",
  doughnut: "Doughnut", area: "Area", stacked_area: "AreaStacked", scatter: "XYScatter", scatter_lines: "XYScatterLines",
  radar: "Radar", bubble: "Bubble", waterfall: "Waterfall", histogram: "Histogram", funnel: "Funnel", treemap: "Treemap",
};
const NO_AXES = ["pie", "doughnut", "treemap", "funnel"];

const ICONS: Record<string, string> = {
  three_arrows: "ThreeArrows", three_arrows_gray: "ThreeArrowsGray", three_flags: "ThreeFlags",
  three_traffic_lights: "ThreeTrafficLights1", three_signs: "ThreeSigns", three_symbols: "ThreeSymbols", three_stars: "ThreeStars",
  four_arrows: "FourArrows", four_rating: "FourRating", four_traffic_lights: "FourTrafficLights",
  five_arrows: "FiveArrows", five_rating: "FiveRating", five_quarters: "FiveQuarters",
};

const SUMMARIZE: Record<string, string> = {
  sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min", product: "Product",
  count_numbers: "CountNumbers", std_dev: "StandardDeviation", var: "Variance",
};
const SUBTOTAL: Record<string, number> = { sum: 109, average: 101, count: 103, count_numbers: 102, max: 104, min: 105, std_dev: 107, var: 110 };

const SCRIPT: Record<"latin" | "new_latin" | "cyrillic", Script> = { latin: "old", new_latin: "new", cyrillic: "cyr" };

const legendSettings = (chart: Excel.Chart, legend: "right" | "bottom" | "top" | "left" | "none") => {
  if (legend === "none") chart.legend.visible = false;
  else {
    chart.legend.visible = true;
    chart.legend.position = (legend[0]?.toUpperCase() + legend.slice(1)) as Excel.ChartLegendPosition;
  }
};

function setCfStyle(format: Excel.ConditionalRangeFormat, style: CfStyle | undefined) {
  if (!style) return;
  if (style.fill) format.fill.color = style.fill;
  if (style.font_color) format.font.color = style.font_color;
  if (style.bold !== undefined) format.font.bold = style.bold;
}

/** Rows or columns whose size and hidden state are saved for undo, at most, in one action. */
const UNDO_LINES = 20_000;

/** Save column widths / hidden columns and row heights / hidden rows of a range before they change. */
async function saveRowsCols(context: Excel.RequestContext, undo: UndoLog, range: Excel.Range, cols: boolean, rows: boolean) {
  if (undo.broken || (!cols && !rows)) return;
  range.load("address,rowCount,columnCount");
  await context.sync();
  if (!excelSupports("1.9") || (cols ? range.columnCount : 0) + (rows ? range.rowCount : 0) > UNDO_LINES) {
    undo.broken = true;
    return;
  }
  const c = cols ? range.getColumnProperties({ columnHidden: true, format: { columnWidth: true } }) : null;
  const r = rows ? range.getRowProperties({ rowHidden: true, format: { rowHeight: true } }) : null;
  await context.sync();
  const [sheet, address] = splitRef(range.address);
  undo.add({
    kind: "rowsCols", sheet: sheet ?? "", address,
    ...(c ? { columns: c.value.map((p) => ({ columnHidden: p.columnHidden, format: { columnWidth: p.format?.columnWidth } })) } : {}),
    ...(r ? { rows: r.value.map((p) => ({ rowHidden: p.rowHidden, format: { rowHeight: p.format?.rowHeight } })) } : {}),
  });
}

// ── Conditional formats, saved and added again ──────────────────────────────────

/** An object's fields without the empty ones, as plain data. */
function compact<T>(v: T): T {
  if (Array.isArray(v)) return v.map(compact) as T;
  if (v && typeof v === "object") {
    return Object.fromEntries(Object.entries(v as Record<string, unknown>)
      .filter(([, x]) => x !== null && x !== undefined).map(([k, x]) => [k, compact(x)])) as T;
  }
  return v;
}

/** The part of a conditional format that holds its rule and look, for the types that have one. */
function cfPart(cf: Excel.ConditionalFormat, type: string) {
  switch (type) {
    case "CellValue": return cf.cellValue;
    case "ContainsText": return cf.textComparison;
    case "TopBottom": return cf.topBottom;
    case "PresetCriteria": return cf.preset;
    default: return null;
  }
}

const CF_TYPES: string[] = ["CellValue", "ContainsText", "TopBottom", "PresetCriteria", "Custom", "ColorScale", "DataBar", "IconSet"];

function loadCfFormat(f: Excel.ConditionalRangeFormat) {
  f.load("numberFormat");
  f.fill.load("color");
  f.font.load("bold,italic,color,strikethrough,underline");
  f.borders.load("items/sideIndex,items/style,items/color");
}

function readCfFormat(f: Excel.ConditionalRangeFormat): CfFormat {
  return compact({
    fill: f.fill.color || undefined,
    font: { bold: f.font.bold, italic: f.font.italic, color: f.font.color || undefined, strikethrough: f.font.strikethrough, underline: f.font.underline },
    numberFormat: f.numberFormat ?? undefined,
    borders: f.borders.items.filter((b) => b.style && b.style !== "None")
      .map((b) => ({ side: b.sideIndex, style: b.style, color: b.color || undefined })),
  }) as CfFormat;
}

function writeCfFormat(f: Excel.ConditionalRangeFormat, s: CfFormat | undefined) {
  if (!s) return;
  if (s.fill) f.fill.color = s.fill;
  if (s.font) {
    if (s.font.bold !== undefined) f.font.bold = s.font.bold;
    if (s.font.italic !== undefined) f.font.italic = s.font.italic;
    if (s.font.color) f.font.color = s.font.color;
    if (s.font.strikethrough !== undefined) f.font.strikethrough = s.font.strikethrough;
    if (s.font.underline) f.font.underline = s.font.underline as Excel.ConditionalRangeFontUnderlineStyle;
  }
  if (s.numberFormat !== undefined) f.numberFormat = s.numberFormat;
  for (const b of s.borders ?? []) {
    const side = f.borders.getItem(b.side as Excel.ConditionalRangeBorderIndex);
    side.style = b.style as Excel.ConditionalRangeBorderLineStyle;
    if (b.color) side.color = b.color;
  }
}

/** Add a saved conditional format again, at its old priority. */
function addCf(ws: Excel.Worksheet, s: CfSnapshot) {
  const cf = ws.getRanges(s.areas).conditionalFormats.add(s.type as Excel.ConditionalFormatType);
  const part = cfPart(cf, s.type);
  if (part) {
    writeCfFormat(part.format, s.format);
    if (s.rule) part.rule = s.rule as never;
  } else if (s.type === "Custom") {
    writeCfFormat(cf.custom.format, s.format);
    if (s.rule?.formula) cf.custom.rule.formula = s.rule.formula as string;
  } else if (s.type === "ColorScale" && s.colorScale) {
    cf.colorScale.criteria = s.colorScale as unknown as Excel.ConditionalColorScaleCriteria;
  } else if (s.type === "DataBar" && s.dataBar) {
    const { positive, negative, ...bar } = s.dataBar as { positive?: object; negative?: object };
    cf.dataBar.set(bar as Excel.Interfaces.DataBarConditionalFormatUpdateData);
    if (positive) cf.dataBar.positiveFormat.set(positive);
    if (negative) cf.dataBar.negativeFormat.set(negative);
  } else if (s.type === "IconSet" && s.iconSet) {
    const { criteria, ...icons } = s.iconSet as { criteria?: Excel.ConditionalIconCriterion[] };
    cf.iconSet.set(icons as Excel.Interfaces.IconSetConditionalFormatUpdateData);
    if (criteria) cf.iconSet.criteria = criteria;
  }
  if (s.stopIfTrue !== undefined && s.type !== "DataBar" && s.type !== "ColorScale" && s.type !== "IconSet") cf.stopIfTrue = s.stopIfTrue;
  cf.priority = s.priority;
}

const noSheet = (address: string) => address.split(",").map((x) => splitRef(x)[1]).join(",");

/**
 * Before clearing a range's conditional formats: save every rule there, so it can be added again. Rules that reach
 * outside the range are cut down by the clear, so the areas to put back are widened to them; and every other rule in
 * those areas is saved too. When a rule still reaches further, or is of a kind not known here, undo is given up.
 */
async function snapshotCf(context: Excel.RequestContext, undo: UndoLog, range: Excel.Range) {
  const giveUp = () => {
    undo.broken = true;
    return null;
  };
  if (undo.broken) return null;
  if (!excelSupports("1.9")) return giveUp();
  const ws = range.worksheet;
  ws.load("name");
  range.load("address");
  const first = range.conditionalFormats;
  first.load("items/id");
  await context.sync();
  if (!first.items.length) return null;
  const firstAreas = first.items.map((cf) => cf.getRanges());
  firstAreas.forEach((r) => r.load("address"));
  await context.sync();
  const areas = [noSheet(range.address), ...firstAreas.map((r) => noSheet(r.address))].join(",");
  const all = ws.getRanges(areas);
  const cfs = all.conditionalFormats;
  cfs.load("items/type,items/priority,items/stopIfTrue");
  await context.sync();
  const spans = cfs.items.map((cf) => cf.getRanges());
  spans.forEach((r) => r.load("address,cellCount"));
  await context.sync();
  const inside = spans.map((r) => {
    const i = all.getIntersectionOrNullObject(r);
    i.load("cellCount");
    return i;
  });
  await context.sync();
  // Overlapping areas can count a cell twice, so only a smaller count means the rule reaches outside.
  if (inside.some((i, k) => i.isNullObject || i.cellCount < (spans[k]?.cellCount ?? 0))) return giveUp();
  if (cfs.items.some((cf) => CF_TYPES.indexOf(cf.type) < 0)) return giveUp();
  for (const cf of cfs.items) {
    const part = cfPart(cf, cf.type);
    if (part) {
      part.load("rule");
      loadCfFormat(part.format);
    } else if (cf.type === "Custom") {
      cf.custom.rule.load("formula");
      loadCfFormat(cf.custom.format);
    } else if (cf.type === "ColorScale") cf.colorScale.load("criteria");
    else if (cf.type === "DataBar") {
      cf.dataBar.load("axisColor,axisFormat,barDirection,showDataBarOnly,lowerBoundRule,upperBoundRule");
      cf.dataBar.positiveFormat.load("fillColor,gradientFill,borderColor");
      cf.dataBar.negativeFormat.load("fillColor,matchPositiveFillColor,borderColor,matchPositiveBorderColor");
    } else if (cf.type === "IconSet") cf.iconSet.load("style,reverseIconOrder,showIconOnly,criteria");
  }
  await context.sync();
  const plain = <T>(v: T): T => compact(JSON.parse(JSON.stringify(v)) as T);
  const rules: CfSnapshot[] = cfs.items.map((cf, k) => {
    const part = cfPart(cf, cf.type);
    const base = { type: cf.type, areas: noSheet(spans[k]?.address ?? ""), priority: cf.priority, stopIfTrue: cf.stopIfTrue ?? undefined };
    if (part) return { ...base, rule: plain(part.rule) as unknown as Record<string, unknown>, format: readCfFormat(part.format) };
    if (cf.type === "Custom") return { ...base, rule: { formula: cf.custom.rule.formula }, format: readCfFormat(cf.custom.format) };
    if (cf.type === "ColorScale") return { ...base, colorScale: plain(cf.colorScale.criteria) as unknown as Record<string, unknown> };
    if (cf.type === "DataBar") {
      const d = cf.dataBar;
      return {
        ...base,
        dataBar: plain({
          axisColor: d.axisColor, axisFormat: d.axisFormat, barDirection: d.barDirection, showDataBarOnly: d.showDataBarOnly,
          lowerBoundRule: d.lowerBoundRule, upperBoundRule: d.upperBoundRule,
          positive: { fillColor: d.positiveFormat.fillColor, gradientFill: d.positiveFormat.gradientFill, borderColor: d.positiveFormat.borderColor },
          negative: {
            fillColor: d.negativeFormat.fillColor, matchPositiveFillColor: d.negativeFormat.matchPositiveFillColor,
            borderColor: d.negativeFormat.borderColor, matchPositiveBorderColor: d.negativeFormat.matchPositiveBorderColor,
          },
        }),
      };
    }
    const ic = cf.iconSet;
    return {
      ...base,
      iconSet: plain({ style: ic.style, reverseIconOrder: ic.reverseIconOrder, showIconOnly: ic.showIconOnly, criteria: ic.criteria }),
    };
  });
  const step: UndoStep = { kind: "restoreCf", sheet: ws.name, areas, rules };
  return step;
}

/** Formulas in the workbook that say #REF!, or null when the workbook is too big to look through. */
async function brokenRefs(context: Excel.RequestContext): Promise<number | null> {
  const sheets = context.workbook.worksheets;
  sheets.load("items/name");
  await context.sync();
  const used = sheets.items.map((ws) => ws.getUsedRangeOrNullObject());
  used.forEach((u) => u.load("cellCount"));
  await context.sync();
  const live = used.filter((u) => !u.isNullObject);
  if (live.reduce((n, u) => n + u.cellCount, 0) > BIG_RANGE) return null;
  live.forEach((u) => u.load("formulas"));
  await context.sync();
  let n = 0;
  for (const u of live) {
    for (const row of u.formulas) for (const f of row) if (typeof f === "string" && f.startsWith("=") && f.includes("#REF!")) n++;
  }
  return n;
}

/**
 * Before delete_cells: save the cells (and, for whole rows or columns, their sizes) so they can come back.
 * Gives up undo, returning null, when the cells hold what putting them back would lose: a table, merged cells,
 * conditional formats or validation rules; or when the workbook is too big to check formulas pointing at them.
 */
async function prepareDelete(context: Excel.RequestContext, undo: UndoLog, r: Resolved) {
  if (undo.broken) return null;
  const { range, sheet } = r;
  range.load("address,isEntireRow,isEntireColumn");
  sheet.load("name");
  await context.sync();
  const giveUp = () => {
    undo.broken = true;
    return null;
  };
  if (r.table || !excelSupports("1.9")) return giveUp();
  const tables = range.getTables(false).getCount();
  const merged = range.getMergedAreasOrNullObject();
  const cfs = range.conditionalFormats.getCount();
  const dv = range.dataValidation;
  dv.load("type");
  await context.sync();
  if (tables.value > 0 || !merged.isNullObject || cfs.value > 0 || dv.type !== "None") return giveUp();
  const refs = await brokenRefs(context);
  if (refs === null) return giveUp();
  const [, address] = splitRef(range.address);
  // Whole rows or columns: only their part in use is saved, with the sizes of the rows or columns.
  const used = sheet.getUsedRangeOrNullObject(true);
  await context.sync();
  const usedPart = used.isNullObject ? null : range.getIntersectionOrNullObject(used);
  usedPart?.load("address");
  await context.sync();
  if (range.isEntireRow || range.isEntireColumn) await saveRowsCols(context, undo, range, range.isEntireColumn, range.isEntireRow);
  if (usedPart && !usedPart.isNullObject) await undo.saveCells(context, usedPart);
  if (undo.broken) return null;
  return { sheet: sheet.name, address, refs };
}

/** A filter's criteria as plain data without empty fields, or null when the column isn't filtered. */
function plainCriteria(c: Excel.FilterCriteria | null | undefined): Excel.FilterCriteria | null {
  if (!c || !c.filterOn) return null;
  const out = Object.fromEntries(Object.entries(JSON.parse(JSON.stringify(c)) as Record<string, unknown>)
    .filter(([, v]) => v !== null && v !== undefined && v !== "")) as unknown as Excel.FilterCriteria;
  if (out.filterOn === "Custom" && !out.criterion1 && !out.criterion2) return null;
  return out;
}

/** Save the filters filter_range is about to change: the table's column filters, or the sheet's AutoFilter. */
async function saveFilters(context: Excel.RequestContext, undo: UndoLog, r: Resolved) {
  if (undo.broken) return;
  if (r.table) {
    const table = r.table;
    table.load("name");
    table.columns.load("count");
    await context.sync();
    const filters = Array.from({ length: table.columns.count }, (_, i) => table.columns.getItemAt(i).filter);
    filters.forEach((f) => f.load("criteria"));
    await context.sync();
    undo.add({ kind: "tableFilter", table: table.name, criteria: filters.map((f) => plainCriteria(f.criteria)) });
    return;
  }
  if (!excelSupports("1.9")) {
    undo.broken = true;
    return;
  }
  const af = r.sheet.autoFilter;
  af.load("enabled,criteria");
  r.sheet.load("name");
  const range = af.getRangeOrNullObject();
  range.load("address");
  await context.sync();
  const on = af.enabled && !range.isNullObject;
  undo.add({
    kind: "autoFilter", sheet: r.sheet.name, address: on ? splitRef(range.address)[1] : null,
    criteria: on ? (af.criteria ?? []).map(plainCriteria) : [],
  });
}

type ChartEdit = Extract<ExcelAction, { tool: "edit_chart" }>;
type PageEdit = Extract<ExcelAction, { tool: "page_layout" }>;

/** Save the chart settings that edit_chart is about to change. A new data source can't be put back. */
async function saveChart(context: Excel.RequestContext, undo: UndoLog, chart: Excel.Chart, a: ChartEdit) {
  if (undo.broken) return;
  if (a.source || (a.colors && !excelSupports("1.15"))) {
    undo.broken = true;
    return;
  }
  chart.load("name,chartType");
  chart.worksheet.load("name");
  if (a.title !== undefined) chart.title.load("text,visible");
  if (a.legend) chart.legend.load("visible,position");
  if (a.data_labels !== undefined) chart.dataLabels.load("showValue");
  if (a.x_title !== undefined) chart.axes.categoryAxis.title.load("text,visible");
  if (a.y_title !== undefined) chart.axes.valueAxis.title.load("text,visible");
  let colors: OfficeExtension.ClientResult<string>[] = [];
  if (a.colors) {
    chart.series.load("count");
    await context.sync();
    colors = Array.from({ length: Math.min(a.colors.length, chart.series.count) }, (_, i) =>
      chart.series.getItemAt(i).format.fill.getSolidColor());
  }
  await context.sync();
  const axisTitle = (t: Excel.ChartAxisTitle) => ({ text: t.text ?? "", visible: t.visible });
  undo.add({
    kind: "chart", sheet: chart.worksheet.name, name: chart.name,
    ...(a.type ? { type: chart.chartType } : {}),
    ...(a.title !== undefined ? { title: { text: chart.title.text ?? "", visible: chart.title.visible } } : {}),
    ...(a.legend ? { legend: { visible: chart.legend.visible, position: chart.legend.position } } : {}),
    ...(a.data_labels !== undefined ? { dataLabels: chart.dataLabels.showValue } : {}),
    ...(a.x_title !== undefined ? { xTitle: axisTitle(chart.axes.categoryAxis.title) } : {}),
    ...(a.y_title !== undefined ? { yTitle: axisTitle(chart.axes.valueAxis.title) } : {}),
    ...(a.colors ? { colors: colors.map((c) => c.value) } : {}),
  });
}

/** The page settings that page_layout is about to change, as an undo step. */
async function savePageLayout(context: Excel.RequestContext, ws: Excel.Worksheet, a: PageEdit) {
  const pl = ws.pageLayout;
  ws.load("name");
  pl.load("orientation,paperSize,topMargin,bottomMargin,leftMargin,rightMargin,zoom,centerHorizontally,printGridlines");
  const hf = pl.headersFooters.defaultForAllPages;
  hf.load("centerHeader,centerFooter");
  const area = a.print_area ? pl.getPrintAreaOrNullObject() : null;
  const titles = a.title_rows ? pl.getPrintTitleRowsOrNullObject() : null;
  area?.load("address");
  titles?.load("address");
  await context.sync();
  // A print area may have several areas ("Sheet!A1:B9,Sheet!D1:E9"): each is kept without its sheet.
  const addr = (r: Excel.Range | Excel.RangeAreas | null) =>
    (r ? (r.isNullObject ? null : r.address.split(",").map((x) => splitRef(x)[1]).join(",")) : undefined);
  const step: Extract<UndoStep, { kind: "pageLayout" }> = {
    kind: "pageLayout", sheet: ws.name,
    ...(a.orientation ? { orientation: pl.orientation } : {}),
    ...(a.paper ? { paperSize: pl.paperSize } : {}),
    ...(a.margins_cm ? { margins: { top: pl.topMargin, bottom: pl.bottomMargin, left: pl.leftMargin, right: pl.rightMargin } } : {}),
    ...(a.fit_width !== undefined || a.fit_height !== undefined
      ? { zoom: Object.fromEntries(Object.entries(pl.zoom).filter(([, v]) => v !== null && v !== undefined)) as Excel.PageLayoutZoomOptions }
      : {}),
    ...(area ? { printArea: addr(area) } : {}),
    ...(titles ? { titleRows: addr(titles) } : {}),
    ...(a.center_horizontally !== undefined ? { centerHorizontally: pl.centerHorizontally } : {}),
    ...(a.gridlines !== undefined ? { printGridlines: pl.printGridlines } : {}),
    ...(a.header !== undefined ? { header: hf.centerHeader } : {}),
    ...(a.footer !== undefined ? { footer: hf.centerFooter } : {}),
  };
  return step;
}

/** A structured-reference column name, with [ ] # ' escaped by an apostrophe. */
const structured = (name: string) => name.replace(/([[\]#'])/g, "'$1");

// ── The actions ───────────────────────────────────────────────────────────────

type Run = (context: Excel.RequestContext, undo: UndoLog, opts: ExcelApplyOptions) => Promise<number | void>;

/** Actions that can be undone (they save their state into the log); the others break undo. */
const UNDOABLE: ExcelTool[] = [
  "write_cells", "fill_formula", "clear_range", "copy_range", "autofill", "sort_range", "remove_duplicates", "find_replace",
  "transliterate", "format_cells", "set_borders", "create_table", "create_chart", "create_pivot", "define_name",
  "add_comment", "insert_image", "select_range",
  // These save what they need themselves and break undo in the cases they can't restore.
  "insert_cells", "move_range", "merge_cells", "rows_columns", "conditional_format", "data_validation", "freeze_panes",
  "set_hyperlink", "sheet_view", "edit_chart", "page_layout", "protect_sheet", "group_rows_columns",
  "delete_cells", "filter_range", "edit_table",
];
const UNDOABLE_SHEET: string[] = ["add", "rename", "copy", "hide", "unhide", "activate", "tab_color", "move"];

function run(a: ExcelAction): Run {
  switch (a.tool) {
    case "write_cells": return async (context, undo, opts) => {
      const r = await resolve(context, a.range, opts);
      const values = rectangle(a.values);
      const target = r.range.getCell(0, 0).getResizedRange(values.length - 1, (values[0]?.length ?? 1) - 1);
      await undo.saveCells(context, target);
      target.formulas = values as unknown[][];
      await context.sync();
      return values.reduce((n, row) => n + row.filter((v) => v !== null).length, 0);
    };

    case "fill_formula": return async (context, undo, opts) => {
      const range = await clip(context, await resolve(context, a.range, opts));
      await undo.saveCells(context, range);
      const first = range.getCell(0, 0);
      first.formulas = [[a.formula]];
      first.load("formulasR1C1");
      range.load("rowCount,columnCount");
      await context.sync();
      const r1c1 = first.formulasR1C1[0]?.[0];
      if (range.rowCount * range.columnCount > 1) range.formulasR1C1 = fillArray(range.rowCount, range.columnCount, r1c1);
      await context.sync();
      return range.rowCount * range.columnCount;
    };

    case "clear_range": return async (context, undo, opts) => {
      const range = await clip(context, await resolve(context, a.range, opts));
      await undo.saveCells(context, range);
      range.clear(a.what === "all" ? "All" : a.what === "contents" ? "Contents" : "Formats");
      await context.sync();
    };

    case "insert_cells": return async (context, undo, opts) => {
      const { range } = await resolve(context, a.range, opts);
      const [sheet, address] = splitRef(range.address);
      range.insert(a.shift === "down" ? "Down" : "Right");
      await context.sync();
      undo.add({ kind: "deleteCells", sheet: sheet ?? "", address, shift: a.shift === "down" ? "up" : "left" });
    };

    case "delete_cells": return async (context, undo, opts) => {
      const r = await resolve(context, a.range, opts);
      const { range } = r;
      const before = await prepareDelete(context, undo, r);
      range.delete(a.shift === "up" ? "Up" : "Left");
      await context.sync();
      if (!before) return;
      // Formulas elsewhere that pointed into the deleted cells now say #REF!: putting the cells back can't mend them.
      if ((await brokenRefs(context)) !== before.refs) {
        undo.broken = true;
        return;
      }
      undo.add({ kind: "insertCells", sheet: before.sheet, address: before.address, shift: a.shift === "up" ? "down" : "right" });
    };

    case "copy_range": return async (context, undo, opts) => {
      need("1.9");
      const src = await clip(context, await resolve(context, a.source, opts));
      const dst = (await resolve(context, a.destination, opts)).range.getCell(0, 0);
      src.load("rowCount,columnCount");
      await context.sync();
      const [rows, cols] = a.transpose ? [src.columnCount, src.rowCount] : [src.rowCount, src.columnCount];
      await undo.saveCells(context, dst.getResizedRange(rows - 1, cols - 1));
      const type = { all: "All", values: "Values", formulas: "Formulas", formats: "Formats" }[a.paste ?? "all"] as Excel.RangeCopyType;
      dst.copyFrom(src, type, false, !!a.transpose);
      await context.sync();
    };

    case "move_range": return async (context, undo, opts) => {
      need("1.11");
      const src = await resolve(context, a.source, opts);
      const dst = (await resolve(context, a.destination, opts)).range.getCell(0, 0);
      src.range.load("address,rowCount,columnCount");
      await context.sync();
      // Where the cells land: the destination's old contents are saved, and the move goes back on undo.
      // When source and destination overlap, moving back can't restore both, so undo is given up.
      const target = dst.getResizedRange(src.range.rowCount - 1, src.range.columnCount - 1);
      target.load("address");
      await context.sync();
      let apart = splitRef(target.address)[0] !== splitRef(src.range.address)[0];
      if (!apart) {
        const overlap = target.getIntersectionOrNullObject(src.range);
        await context.sync();
        apart = overlap.isNullObject;
      }
      if (apart) await undo.saveCells(context, target);
      else undo.broken = true;
      src.range.moveTo(dst);
      await context.sync();
      if (apart) undo.add({ kind: "moveBack", from: target.address, to: src.range.address });
    };

    case "autofill": return async (context, undo, opts) => {
      need("1.9");
      const src = await resolve(context, a.source, opts);
      const dst = await resolve(context, a.destination, opts);
      await undo.saveCells(context, dst.range);
      const kind = { default: "FillDefault", copy: "FillCopy", series: "FillSeries", formats: "FillFormats", values: "FillValues" }[a.kind ?? "default"];
      src.range.autoFill(dst.range, kind as Excel.AutoFillType);
      await context.sync();
    };

    case "sort_range": return async (context, undo, opts) => {
      const r = await resolve(context, a.range, opts);
      const range = r.table ? r.range : await clip(context, r);
      await undo.saveCells(context, range);
      const fields: Excel.SortField[] = [];
      for (const k of a.by) fields.push({ key: await columnOffset(context, range, k.column, r.table), ascending: k.ascending ?? true });
      if (r.table) r.table.sort.apply(fields, !!a.match_case);
      else range.sort.apply(fields, !!a.match_case, a.has_headers ?? true);
      await context.sync();
    };

    case "filter_range": return async (context, undo, opts) => {
      const r = await resolve(context, a.range, opts);
      await saveFilters(context, undo, r);
      if (a.clear) {
        if (r.table) r.table.clearFilters();
        else {
          need("1.9");
          r.sheet.autoFilter.remove();
        }
        await context.sync();
        return;
      }
      const criteria: Excel.FilterCriteria = a.values ? { filterOn: "Values", values: a.values }
        : a.top ? {
          filterOn: (a.top.bottom ? (a.top.percent ? "BottomPercent" : "BottomItems") : (a.top.percent ? "TopPercent" : "TopItems")) as Excel.FilterOn,
          criterion1: String(a.top.count),
        }
        : (() => {
          const c = a.condition as NonNullable<typeof a.condition>;
          const v = String(c.value);
          const criterion1 = c.operator === "contains" ? `*${v}*` : c.operator === "begins_with" ? `${v}*` : c.operator === "ends_with" ? `*${v}` : `${c.operator}${v}`;
          return { filterOn: "Custom" as Excel.FilterOn, criterion1 };
        })();
      const range = r.table ? r.range : await clip(context, r);
      const off = await columnOffset(context, range, a.column ?? "", r.table);
      if (r.table) r.table.columns.getItemAt(off).filter.apply(criteria);
      else {
        need("1.9");
        r.sheet.autoFilter.apply(range, off, criteria);
      }
      await context.sync();
    };

    case "remove_duplicates": return async (context, undo, opts) => {
      need("1.9");
      const r = await resolve(context, a.range, opts);
      const range = r.table ? r.range : await clip(context, r);
      await undo.saveCells(context, range);
      range.load("columnCount");
      await context.sync();
      const cols = a.columns?.length
        ? await Promise.all(a.columns.map((c) => columnOffset(context, range, c, r.table)))
        : Array.from({ length: range.columnCount }, (_, i) => i);
      const res = range.removeDuplicates(cols, r.table ? true : a.has_headers ?? true);
      res.load("removed");
      await context.sync();
      return res.removed;
    };

    case "find_replace": return async (context, undo) => {
      need("1.9");
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();
      const targets = a.sheet ? [sheets.getItem(a.sheet)] : sheets.items;
      let total = 0;
      for (const ws of targets) {
        const used = ws.getUsedRangeOrNullObject(true);
        await context.sync();
        if (used.isNullObject) continue;
        await undo.saveCells(context, used);
        // Excel's own method (ExcelApi 1.9), bracketed: the Office 2016/2019 build bans String#replaceAll by name.
        const n = ws["replaceAll"](a.find, a.replace, { completeMatch: !!a.whole_cell, matchCase: !!a.match_case });
        await context.sync();
        total += n.value;
      }
      return total;
    };

    case "transliterate": return async (context, undo, opts) => {
      const range = await clip(context, await resolve(context, a.range, opts));
      range.load("formulas");
      await context.sync();
      const to = SCRIPT[a.to];
      let changed = 0;
      const next = range.formulas.map((row) => row.map((v) => {
        if (typeof v !== "string" || !v || v.startsWith("=")) return null;
        const out = convert(v, detectScript(v), to);
        if (out === v) return null;
        changed++;
        return out;
      }));
      if (!changed) return 0;
      await undo.saveCells(context, range);
      range.formulas = next as unknown[][];
      await context.sync();
      return changed;
    };

    case "format_cells": return async (context, undo, opts) => {
      if (a.indent !== undefined) need("1.9");
      if (a.rotation !== undefined) need("1.7");
      const r = await resolve(context, a.range, opts);
      const range = await clip(context, r);
      await undo.saveCells(context, range);
      const f = range.format;
      if (a.number_format) {
        range.load("rowCount,columnCount");
        await context.sync();
        range.numberFormat = fillArray(range.rowCount, range.columnCount, a.number_format);
      }
      if (a.font) {
        const ft = f.font;
        if (a.font.name) ft.name = a.font.name;
        if (a.font.size) ft.size = a.font.size;
        if (a.font.bold !== undefined) ft.bold = a.font.bold;
        if (a.font.italic !== undefined) ft.italic = a.font.italic;
        if (a.font.underline !== undefined) ft.underline = a.font.underline ? "Single" : "None";
        if (a.font.strike !== undefined) ft.strikethrough = a.font.strike;
        if (a.font.color) ft.color = a.font.color;
      }
      if (a.fill === "none") f.fill.clear();
      else if (a.fill) f.fill.color = a.fill;
      if (a.align) {
        f.horizontalAlignment = ({ general: "General", left: "Left", center: "Center", right: "Right", justify: "Justify", center_across: "CenterAcrossSelection" } as const)[a.align];
      }
      if (a.valign) f.verticalAlignment = ({ top: "Top", middle: "Center", bottom: "Bottom" } as const)[a.valign];
      if (a.wrap !== undefined) f.wrapText = a.wrap;
      if (a.indent !== undefined) f.indentLevel = a.indent;
      if (a.rotation !== undefined) f.textOrientation = a.rotation;
      await context.sync();
    };

    case "set_borders": return async (context, undo, opts) => {
      const range = await clip(context, await resolve(context, a.range, opts));
      await undo.saveCells(context, range);
      range.load("rowCount,columnCount");
      await context.sync();
      const EDGES = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"] as const;
      const inside = [
        ...(range.columnCount > 1 ? ["InsideVertical"] : []),
        ...(range.rowCount > 1 ? ["InsideHorizontal"] : []),
      ];
      const which = ({
        all: [...EDGES, ...inside], none: [...EDGES, ...inside], outline: [...EDGES], inside,
        inside_horizontal: range.rowCount > 1 ? ["InsideHorizontal"] : [], inside_vertical: range.columnCount > 1 ? ["InsideVertical"] : [],
        top: ["EdgeTop"], bottom: ["EdgeBottom"], left: ["EdgeLeft"], right: ["EdgeRight"],
      } as Record<string, string[]>)[a.where] as ("EdgeTop" | "EdgeBottom" | "EdgeLeft" | "EdgeRight" | "InsideVertical" | "InsideHorizontal")[];
      const [style, weight] = ({
        thin: ["Continuous", "Thin"], medium: ["Continuous", "Medium"], thick: ["Continuous", "Thick"],
        double: ["Double", "Thick"], dashed: ["Dash", "Thin"], dotted: ["Dot", "Thin"],
      } as const)[a.style ?? "thin"];
      for (const side of which) {
        const b = range.format.borders.getItem(side);
        if (a.where === "none") b.style = "None";
        else {
          b.style = style;
          b.weight = weight;
          b.color = a.color ?? "#000000";
        }
      }
      await context.sync();
    };

    case "merge_cells": return async (context, undo, opts) => {
      const { range } = await resolve(context, a.range, opts);
      if (excelSupports("1.13")) {
        // Merging keeps only the top-left value, so the cells are saved too.
        await undo.saveCells(context, range);
        const merged = range.getMergedAreasOrNullObject();
        merged.load("areas/items/address");
        await context.sync();
        const [sheet, address] = splitRef(range.address);
        const areas = merged.isNullObject ? [] : merged.areas.items.map((r) => splitRef(r.address)[1]);
        undo.add({ kind: "merge", sheet: sheet ?? "", address, areas });
      } else undo.broken = true;
      if (a.action === "unmerge") range.unmerge();
      else range.merge(a.action === "merge_across");
      if (a.center && a.action !== "unmerge") {
        range.format.horizontalAlignment = "Center";
        range.format.verticalAlignment = "Center";
      }
      await context.sync();
    };

    case "rows_columns": return async (context, undo, opts) => {
      const r = await resolve(context, a.range, opts);
      const { range } = r;
      range.load("isEntireRow,isEntireColumn");
      await context.sync();
      const cols = a.column_width !== undefined || a.autofit === "columns" || a.autofit === "both" || (a.hidden !== undefined && range.isEntireColumn);
      const rows = a.row_height !== undefined || a.autofit === "rows" || a.autofit === "both" || (a.hidden !== undefined && !range.isEntireColumn);
      await saveRowsCols(context, undo, await clip(context, r), cols, rows);
      // Excel's column width unit is a character of the default font: about 5.25 pt each plus 3.75 pt padding.
      if (a.column_width !== undefined) range.format.columnWidth = a.column_width === 0 ? 0 : a.column_width * 5.25 + 3.75;
      if (a.row_height !== undefined) range.format.rowHeight = a.row_height;
      if (a.autofit === "columns" || a.autofit === "both") range.format.autofitColumns();
      if (a.autofit === "rows" || a.autofit === "both") range.format.autofitRows();
      if (a.hidden !== undefined) {
        if (range.isEntireColumn) range.columnHidden = a.hidden;
        else if (range.isEntireRow) range.rowHidden = a.hidden;
        else range.rowHidden = a.hidden;
      }
      await context.sync();
    };

    case "conditional_format": return async (context, undo, opts) => {
      need("1.6");
      const range = await clip(context, await resolve(context, a.range, opts));
      const cfs = range.conditionalFormats;
      // A new rule is undone by deleting it; cleared rules are added again.
      let added: Excel.ConditionalFormat | null = null;
      const add = (type: Excel.ConditionalFormatType) => (added = cfs.add(type));
      switch (a.type) {
        case "clear": {
          const saved = await snapshotCf(context, undo, range);
          cfs.clearAll();
          await context.sync();
          if (saved) undo.add(saved);
          break;
        }
        case "color_scale": {
          const c = a.colors ?? ["#F8696B", "#FFEB84", "#63BE7B"];
          const cf = add(Excel.ConditionalFormatType.colorScale);
          const ends: Excel.ConditionalColorScaleCriteria = {
            minimum: { type: "LowestValue", color: c[0] }, maximum: { type: "HighestValue", color: c[c.length - 1] },
          };
          cf.colorScale.criteria = c.length === 3 ? { ...ends, midpoint: { formula: "50", type: "Percentile", color: c[1] } } : ends;
          break;
        }
        case "data_bar": {
          const cf = add(Excel.ConditionalFormatType.dataBar);
          cf.dataBar.positiveFormat.fillColor = a.color ?? "#638EC6";
          break;
        }
        case "icon_set": {
          const cf = add(Excel.ConditionalFormatType.iconSet);
          cf.iconSet.style = (ICONS[a.icons ?? "three_traffic_lights"] ?? "ThreeTrafficLights1") as Excel.IconSet;
          break;
        }
        case "cell_value": {
          const cf = add(Excel.ConditionalFormatType.cellValue);
          setCfStyle(cf.cellValue.format, a.style);
          cf.cellValue.rule = {
            formula1: ruleFormula(a.value) as string, ...(a.value2 !== undefined ? { formula2: ruleFormula(a.value2) } : {}),
            operator: OPERATOR[a.operator as Op],
          } as Excel.ConditionalCellValueRule;
          break;
        }
        case "text_contains": {
          const cf = add(Excel.ConditionalFormatType.containsText);
          setCfStyle(cf.textComparison.format, a.style);
          cf.textComparison.rule = { operator: "Contains", text: a.text as string };
          break;
        }
        case "top_bottom": {
          const cf = add(Excel.ConditionalFormatType.topBottom);
          setCfStyle(cf.topBottom.format, a.style);
          cf.topBottom.rule = { rank: a.rank as number, type: a.bottom ? (a.percent ? "BottomPercent" : "BottomItems") : (a.percent ? "TopPercent" : "TopItems") };
          break;
        }
        case "formula": {
          const cf = add(Excel.ConditionalFormatType.custom);
          setCfStyle(cf.custom.format, a.style);
          cf.custom.rule.formula = a.formula as string;
          break;
        }
        default: {
          const cf = add(Excel.ConditionalFormatType.presetCriteria);
          setCfStyle(cf.preset.format, a.style);
          const criterion = ({ above_average: "AboveAverage", below_average: "BelowAverage", duplicates: "DuplicateValues", unique: "UniqueValues", blanks: "Blanks" } as const)[a.type];
          cf.preset.rule = { criterion };
        }
      }
      const rule = added as Excel.ConditionalFormat | null;
      if (rule) rule.load("id");
      range.load("address");
      await context.sync();
      if (rule) {
        const [sheet, address] = splitRef(range.address);
        undo.add({ kind: "deleteCf", sheet: sheet ?? "", address, id: rule.id });
      }
    };

    case "data_validation": return async (context, undo, opts) => {
      need("1.8");
      const range = await clip(context, await resolve(context, a.range, opts));
      const dv = range.dataValidation;
      // The rule the range had is saved, when the whole range had one rule (or none).
      dv.load("type,rule,ignoreBlanks,prompt,errorAlert");
      range.load("address");
      await context.sync();
      if (dv.type === "Inconsistent" || dv.type === "MixedCriteria") undo.broken = true;
      else {
        const [sheet, address] = splitRef(range.address);
        const plain = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T;
        undo.add(dv.type === "None"
          ? { kind: "validation", sheet: sheet ?? "", address, rule: null }
          : {
            kind: "validation", sheet: sheet ?? "", address, rule: plain(dv.rule), ignoreBlanks: dv.ignoreBlanks,
            prompt: plain(dv.prompt), errorAlert: plain(dv.errorAlert),
          });
      }
      dv.clear();
      if (a.type !== "clear") {
        const basic = () => ({
          formula1: ruleFormula(a.min) as string, ...(a.max !== undefined ? { formula2: ruleFormula(a.max) } : {}),
          operator: OPERATOR[a.operator as Op] as Excel.DataValidationOperator,
        });
        if (a.type === "list") {
          let source = (a.list ?? []).join(",");
          if (a.source) {
            const src = await resolve(context, a.source, opts);
            src.range.load("address");
            await context.sync();
            source = `=${src.range.address}`;
          }
          dv.rule = { list: { inCellDropDown: true, source } };
        } else if (a.type === "custom") dv.rule = { custom: { formula: a.formula as string } };
        else if (a.type === "whole_number") dv.rule = { wholeNumber: basic() };
        else if (a.type === "decimal") dv.rule = { decimal: basic() };
        else if (a.type === "date") dv.rule = { date: basic() };
        else dv.rule = { textLength: basic() };
        dv.ignoreBlanks = a.allow_blank ?? true;
        if (a.input_message) dv.prompt = { showPrompt: true, title: "", message: a.input_message };
        if (a.error_message) dv.errorAlert = { showAlert: true, style: "Stop", title: "", message: a.error_message };
      }
      await context.sync();
    };

    case "freeze_panes": return async (context, undo, opts) => {
      const ws = sheetOf(context, a.sheet, opts);
      const fp = ws.freezePanes;
      if (excelSupports("1.7")) {
        const was = fp.getLocationOrNullObject();
        was.load("address");
        ws.load("name");
        await context.sync();
        undo.add({ kind: "freeze", sheet: ws.name, address: was.isNullObject ? null : splitRef(was.address)[1] });
      } else undo.broken = true;
      fp.unfreeze();
      if (a.rows && a.columns) fp.freezeAt(ws.getRangeByIndexes(0, 0, a.rows, a.columns));
      else if (a.rows) fp.freezeRows(a.rows);
      else if (a.columns) fp.freezeColumns(a.columns);
      await context.sync();
    };

    case "create_table": return async (context, undo, opts) => {
      const r = await resolve(context, a.range, opts);
      const range = await clip(context, r);
      await undo.saveCells(context, range);
      const table = r.sheet.tables.add(range, a.has_headers);
      if (a.name) table.name = a.name;
      if (a.style) table.style = a.style;
      table.load("name");
      await context.sync();
      undo.add({ kind: "unTable", name: table.name });
    };

    case "edit_table": return async (context, undo) => {
      const table = context.workbook.tables.getItemOrNullObject(a.table);
      await context.sync();
      if (table.isNullObject) throw new Failure("notFound");
      // Turning a table into a range drops its structured references: that can't be taken back.
      if (a.convert_to_range) undo.broken = true;
      table.load("name,style,showBandedRows,showBandedColumns,highlightFirstColumn,highlightLastColumn,showFilterButton,showTotals");
      await context.sync();
      const tableName = table.name;
      const totalsWere = table.showTotals;
      undo.add({
        kind: "tableProps", table: tableName,
        ...(a.style ? { style: table.style } : {}),
        ...(a.banded_rows !== undefined ? { bandedRows: table.showBandedRows } : {}),
        ...(a.banded_columns !== undefined ? { bandedColumns: table.showBandedColumns } : {}),
        ...(a.first_column !== undefined ? { firstColumn: table.highlightFirstColumn } : {}),
        ...(a.last_column !== undefined ? { lastColumn: table.highlightLastColumn } : {}),
        ...(a.filter_buttons !== undefined ? { filterButton: table.showFilterButton } : {}),
      });
      if (a.style) table.style = a.style;
      if (a.banded_rows !== undefined) table.showBandedRows = a.banded_rows;
      if (a.banded_columns !== undefined) table.showBandedColumns = a.banded_columns;
      if (a.first_column !== undefined) table.highlightFirstColumn = a.first_column;
      if (a.last_column !== undefined) table.highlightLastColumn = a.last_column;
      if (a.filter_buttons !== undefined) table.showFilterButton = a.filter_buttons;
      if (a.add_rows) {
        const cols = table.columns;
        cols.load("count");
        await context.sync();
        const rows = rectangle(a.add_rows).map((r) => [...r, ...Array<CellValue>(Math.max(0, cols.count - r.length)).fill("")].slice(0, cols.count).map((v) => v ?? ""));
        const before = table.rows.getCount();
        await context.sync();
        table.rows.add(undefined, rows as (string | number | boolean)[][]);
        await context.sync();
        undo.add({ kind: "deleteTableRows", table: tableName, index: before.value, count: rows.length });
      }
      if (a.add_column) {
        const col = table.columns.add(undefined, undefined, a.add_column.name);
        const body = col.getDataBodyRange();
        body.load("rowCount");
        col.load("name");
        await context.sync();
        // Excel may give the new column another name when that one is taken.
        undo.add({ kind: "deleteTableColumn", table: tableName, column: col.name });
        if (a.add_column.formula) body.formulas = fillArray(body.rowCount, 1, a.add_column.formula);
        else if (a.add_column.values) {
          body.formulas = Array.from({ length: body.rowCount }, (_, i) => [a.add_column?.values?.[i] ?? null]) as unknown[][];
        }
      }
      if (a.show_totals !== undefined || a.totals) {
        // The totals row takes the row below the table (saved first) or has formulas of its own (saved too).
        if (totalsWere) await undo.saveCells(context, table.getTotalRowRange());
        else await undo.saveCells(context, table.getRange().getRowsBelow(1));
        undo.add({ kind: "tableProps", table: tableName, showTotals: totalsWere });
        table.showTotals = a.show_totals ?? true;
      }
      if (a.totals) {
        table.load("name");
        await context.sync();
        for (const t of a.totals) {
          const col = table.columns.getItemOrNullObject(t.column);
          col.load("name");
          await context.sync();
          if (col.isNullObject) throw new Failure("notFound", `column ${t.column}`);
          const code = SUBTOTAL[t.function];
          col.getTotalRowRange().formulas = [[code ? `=SUBTOTAL(${code},${table.name}[${structured(col.name)}])` : ""]];
        }
      }
      if (a.rename) table.name = a.rename;
      if (a.convert_to_range) table.convertToRange();
      await context.sync();
      if (a.rename) undo.add({ kind: "renameTable", from: a.rename, to: tableName });
    };

    case "create_chart": return async (context, undo, opts) => {
      const src = await resolve(context, a.source, opts);
      const range = src.table ? src.range : await clip(context, src);
      const ws = a.sheet ? context.workbook.worksheets.getItem(a.sheet) : src.sheet;
      const chart = ws.charts.add(CHART_TYPE[a.type] as Excel.ChartType, range,
        ({ auto: "Auto", rows: "Rows", columns: "Columns" } as const)[a.series_by ?? "auto"]);
      if (a.name) chart.name = a.name;
      if (a.title !== undefined) {
        chart.title.text = a.title;
        chart.title.visible = a.title !== "";
      }
      if (a.legend) legendSettings(chart, a.legend);
      if (a.data_labels !== undefined) chart.dataLabels.showValue = a.data_labels;
      if (NO_AXES.indexOf(a.type) < 0) {
        if (a.x_title) {
          chart.axes.categoryAxis.title.text = a.x_title;
          chart.axes.categoryAxis.title.visible = true;
        }
        if (a.y_title) {
          chart.axes.valueAxis.title.text = a.y_title;
          chart.axes.valueAxis.title.visible = true;
        }
      }
      chart.width = (a.width_cm ?? 15) * PT_PER_CM;
      chart.height = (a.height_cm ?? 7.5) * PT_PER_CM;
      if (a.position) chart.setPosition((await resolve(context, a.sheet && !splitRef(a.position)[0] ? `'${a.sheet}'!${a.position}` : a.position, opts)).range.getCell(0, 0));
      else {
        range.load("rowIndex,columnIndex,columnCount");
        ws.load("name");
        src.sheet.load("name");
        await context.sync();
        chart.setPosition(ws.name === src.sheet.name ? ws.getCell(range.rowIndex, range.columnIndex + range.columnCount + 1) : ws.getRange("B2"));
      }
      chart.load("name");
      ws.load("name");
      await context.sync();
      undo.add({ kind: "deleteChart", sheet: ws.name, name: chart.name });
    };

    case "edit_chart": return async (context, undo, opts) => {
      need("1.7");
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();
      const order = a.sheet ? [sheets.getItem(a.sheet)] : [sheetOf(context, null, opts), ...sheets.items];
      let chart: Excel.Chart | null = null;
      for (const ws of order) {
        const c = ws.charts.getItemOrNullObject(a.chart);
        await context.sync();
        if (!c.isNullObject) {
          chart = c;
          break;
        }
      }
      if (!chart) throw new Failure("notFound");
      if (a.delete) {
        undo.broken = true;
        chart.delete();
        await context.sync();
        return;
      }
      await saveChart(context, undo, chart, a);
      if (a.type) chart.chartType = CHART_TYPE[a.type] as Excel.ChartType;
      if (a.source) chart.setData((await resolve(context, a.source, opts)).range, "Auto");
      if (a.title !== undefined) {
        chart.title.text = a.title;
        chart.title.visible = a.title !== "";
      }
      if (a.legend) legendSettings(chart, a.legend);
      if (a.data_labels !== undefined) chart.dataLabels.showValue = a.data_labels;
      if (a.x_title !== undefined) {
        chart.axes.categoryAxis.title.text = a.x_title;
        chart.axes.categoryAxis.title.visible = a.x_title !== "";
      }
      if (a.y_title !== undefined) {
        chart.axes.valueAxis.title.text = a.y_title;
        chart.axes.valueAxis.title.visible = a.y_title !== "";
      }
      if (a.colors) {
        const series = chart.series;
        series.load("count");
        await context.sync();
        a.colors.slice(0, series.count).forEach((c, i) => series.getItemAt(i).format.fill.setSolidColor(c));
      }
      await context.sync();
    };

    case "create_pivot": return async (context, undo, opts) => {
      need("1.8");
      const src = await resolve(context, a.source, opts);
      let dest: Excel.Range;
      let ws: Excel.Worksheet;
      if (a.new_sheet) {
        ws = context.workbook.worksheets.add(a.new_sheet);
        dest = ws.getRange("A3");
      } else {
        const d = await resolve(context, a.destination as string, opts);
        ws = d.sheet;
        dest = d.range.getCell(0, 0);
      }
      const name = a.name ?? `Svodka${Date.now() % 100_000}`;
      const pivot = ws.pivotTables.add(name, src.table ?? (await clip(context, src)), dest);
      const field = (f: string) => pivot.hierarchies.getItem(f);
      for (const f of a.rows ?? []) pivot.rowHierarchies.add(field(f));
      for (const f of a.columns ?? []) pivot.columnHierarchies.add(field(f));
      for (const f of a.filters ?? []) pivot.filterHierarchies.add(field(f));
      for (const v of a.values) {
        const dh = pivot.dataHierarchies.add(field(v.field));
        dh.summarizeBy = (SUMMARIZE[v.summarize ?? "sum"] ?? "Sum") as Excel.AggregationFunction;
        if (v.number_format) dh.numberFormat = v.number_format;
      }
      await context.sync();
      if (a.new_sheet) {
        ws.activate();
        await context.sync();
        undo.add({ kind: "deleteSheet", name: a.new_sheet });
      } else undo.add({ kind: "deletePivot", name });
    };

    case "manage_sheet": return async (context, undo) => {
      const sheets = context.workbook.worksheets;
      if (a.action === "add") {
        const ws = sheets.add(a.sheet);
        if (a.position !== undefined) ws.position = a.position;
        if (a.color && a.color !== "none") ws.tabColor = a.color;
        await context.sync();
        undo.add({ kind: "deleteSheet", name: a.sheet });
        return;
      }
      const ws = sheets.getItemOrNullObject(a.sheet);
      ws.load("name,visibility,tabColor,position");
      await context.sync();
      if (ws.isNullObject) throw new Failure("notFound");
      const before = { kind: "sheetState" as const, name: a.sheet };
      switch (a.action) {
        case "rename":
          ws.name = a.new_name as string;
          undo.add({ kind: "renameSheet", from: a.new_name as string, to: a.sheet });
          break;
        case "delete": ws.delete(); break;
        case "copy": {
          need("1.7");
          const copy = ws.copy("End");
          if (a.new_name) copy.name = a.new_name;
          copy.load("name");
          await context.sync();
          undo.add({ kind: "deleteSheet", name: copy.name });
          break;
        }
        case "hide": undo.add({ ...before, visibility: ws.visibility }); ws.visibility = "Hidden"; break;
        case "unhide": undo.add({ ...before, visibility: ws.visibility }); ws.visibility = "Visible"; break;
        case "activate": ws.activate(); break;
        case "tab_color": undo.add({ ...before, tabColor: ws.tabColor }); ws.tabColor = a.color === "none" ? "" : (a.color as string); break;
        case "move": undo.add({ ...before, position: ws.position }); ws.position = a.position as number; break;
      }
      await context.sync();
    };

    case "define_name": return async (context, undo) => {
      need("1.4");
      const names = context.workbook.names;
      const n = names.getItemOrNullObject(a.name);
      await context.sync();
      // The name's formula, to put back, is there from 1.7 on.
      const was = !n.isNullObject && excelSupports("1.7") ? (n.load("name,formula,comment,visible"), n) : null;
      if (was) await context.sync();
      if (a.delete) {
        if (n.isNullObject) throw new Failure("notFound");
        n.delete();
        await context.sync();
        if (was) undo.add({ kind: "addName", name: was.name, formula: was.formula, comment: was.comment || undefined, visible: was.visible });
        else undo.broken = true;
        return;
      }
      const ref = (a.refers_to as string).trim();
      const formula = ref.startsWith("=") ? ref : `=${ref}`;
      if (n.isNullObject) {
        names.add(a.name, formula, a.comment);
        await context.sync();
        undo.add({ kind: "deleteName", name: a.name });
        return;
      }
      // A name that is there already is defined anew.
      if (!was) throw new Failure("unsupported");
      n.formula = formula;
      if (a.comment !== undefined) n.comment = a.comment;
      await context.sync();
      undo.add({ kind: "nameFormula", name: was.name, formula: was.formula, comment: was.comment ?? "" });
    };

    case "add_comment": return async (context, undo, opts) => {
      need("1.10");
      const cell = (await resolve(context, a.cell, opts)).range.getCell(0, 0);
      cell.load("address");
      await context.sync();
      context.workbook.comments.add(cell.address, a.text);
      await context.sync();
      undo.add({ kind: "deleteComment", address: cell.address });
    };

    case "set_hyperlink": return async (context, undo, opts) => {
      need("1.7");
      const cell = (await resolve(context, a.cell, opts)).range.getCell(0, 0);
      // The shown text may change too, so the cell is saved as well as its old link.
      await undo.saveCells(context, cell);
      cell.load("address,hyperlink");
      await context.sync();
      const [sheet, address] = splitRef(cell.address);
      const old = cell.hyperlink;
      undo.add({ kind: "hyperlink", sheet: sheet ?? "", address, link: old && (old.address || old.documentReference) ? JSON.parse(JSON.stringify(old)) : null });
      cell.hyperlink = {
        ...(a.url ? { address: a.url } : { documentReference: a.place }),
        ...(a.text ? { textToDisplay: a.text } : {}), ...(a.tooltip ? { screenTip: a.tooltip } : {}),
      };
      await context.sync();
    };

    case "group_rows_columns": return async (context, undo, opts) => {
      need("1.10");
      const r = await resolve(context, a.range, opts);
      const { range } = r;
      range.load("isEntireColumn,address");
      await context.sync();
      const by = range.isEntireColumn ? "ByColumns" : "ByRows";
      // Hidden rows or columns are restored after the grouping is taken back (steps run newest first).
      await saveRowsCols(context, undo, await clip(context, r), by === "ByColumns", by === "ByRows");
      const [gs, ga] = splitRef(range.address);
      if (a.action === "group") {
        range.group(by);
        if (a.collapse) range.hideGroupDetails(by);
      } else range.ungroup(by);
      await context.sync();
      undo.add({ kind: "group", sheet: gs ?? "", address: ga, by, group: a.action !== "group" });
    };

    case "protect_sheet": return async (context, undo, opts) => {
      const ws = sheetOf(context, a.sheet, opts);
      const p = ws.protection;
      ws.load("name");
      p.load("protected,options");
      await context.sync();
      // The password that takes the protection off is the one that puts it back, and the other way round.
      const back: UndoStep | null = p.protected === a.protect ? null : {
        kind: "protection", sheet: ws.name, protect: p.protected, password: a.password,
        ...(p.protected ? { options: JSON.parse(JSON.stringify(p.options)) as Excel.WorksheetProtectionOptions } : {}),
      };
      if (a.protect) {
        p.protect({
          allowFormatCells: a.allow_formatting, allowFormatColumns: a.allow_formatting, allowFormatRows: a.allow_formatting,
          allowSort: a.allow_sorting, allowAutoFilter: a.allow_filtering,
          allowInsertRows: a.allow_insert_rows, allowDeleteRows: a.allow_delete_rows,
        }, a.password || undefined);
      } else p.unprotect(a.password || undefined);
      await context.sync();
      if (back) undo.add(back);
    };

    case "page_layout": return async (context, undo, opts) => {
      need("1.9");
      const ws = sheetOf(context, a.sheet, opts);
      const pl = ws.pageLayout;
      const saved = await savePageLayout(context, ws, a);
      if (a.orientation) pl.orientation = a.orientation === "landscape" ? "Landscape" : "Portrait";
      if (a.paper) pl.paperSize = a.paper as Excel.PaperType;
      if (a.margins_cm) {
        pl.topMargin = a.margins_cm.top * PT_PER_CM;
        pl.bottomMargin = a.margins_cm.bottom * PT_PER_CM;
        pl.leftMargin = a.margins_cm.left * PT_PER_CM;
        pl.rightMargin = a.margins_cm.right * PT_PER_CM;
      }
      if (a.fit_width !== undefined || a.fit_height !== undefined) {
        pl.zoom = { horizontalFitToPages: a.fit_width ?? 1, verticalFitToPages: a.fit_height ?? 0 };
      }
      if (a.print_area) pl.setPrintArea((await resolve(context, a.print_area, opts)).range);
      if (a.title_rows) pl.setPrintTitleRows(a.title_rows.replace(/^(\d+):(\d+)$/, "$$$1:$$$2"));
      if (a.center_horizontally !== undefined) pl.centerHorizontally = a.center_horizontally;
      if (a.gridlines !== undefined) pl.printGridlines = a.gridlines;
      if (a.header !== undefined) pl.headersFooters.defaultForAllPages.centerHeader = a.header;
      if (a.footer !== undefined) pl.headersFooters.defaultForAllPages.centerFooter = a.footer;
      await context.sync();
      // A print area or title rows set where there were none are undone by removing the sheet's built-in name:
      // when Excel does not show that name here, the change can't be taken back.
      const names = ["Print_Area", "Print_Titles"].filter((_, i) => (i === 0 ? saved.printArea : saved.titleRows) === null);
      if (names.length) {
        const items = names.map((n) => ws.names.getItemOrNullObject(n));
        await context.sync();
        if (items.some((n) => n.isNullObject)) undo.broken = true;
      }
      undo.add(saved);
    };

    case "sheet_view": return async (context, undo, opts) => {
      need("1.8");
      const ws = sheetOf(context, a.sheet, opts);
      ws.load("name,showGridlines,showHeadings");
      await context.sync();
      undo.add({ kind: "sheetState", name: ws.name, gridlines: ws.showGridlines, headings: ws.showHeadings });
      if (a.gridlines !== undefined) ws.showGridlines = a.gridlines;
      if (a.headings !== undefined) ws.showHeadings = a.headings;
      await context.sync();
    };

    case "insert_image": return async (context, undo, opts) => {
      need("1.9");
      const data = opts.images?.[a.image];
      if (!data) throw new Failure("notFound");
      const r = await resolve(context, a.cell, opts);
      const cell = r.range.getCell(0, 0);
      cell.load("left,top");
      r.sheet.load("name");
      await context.sync();
      const shape = r.sheet.shapes.addImage(data);
      shape.left = cell.left;
      shape.top = cell.top;
      shape.lockAspectRatio = true;
      if (a.width_cm) shape.width = a.width_cm * PT_PER_CM;
      shape.load("id");
      await context.sync();
      undo.add({ kind: "deleteShape", sheet: r.sheet.name, id: shape.id });
    };

    case "select_range": return async (context, _undo, opts) => {
      const r = await resolve(context, a.range, opts);
      r.sheet.activate();
      r.range.select();
      await context.sync();
    };
  }
}

function failureOf(err: unknown): ExcelActionResult {
  if (err instanceof Failure) return { ok: false, error: err.code, detail: err.message };
  const e = err as { code?: string; message?: string };
  const code = e?.code ?? "";
  const error: ExcelActionError = code === "ItemNotFound" || code === "InvalidReference" ? "notFound"
    : code === "ApiNotFound" || code === "UnsupportedOperation" || code === "NotImplemented" ? "unsupported" : "failed";
  return { ok: false, error, detail: e?.message?.slice(0, 300) };
}

/** Run the actions of an answer in the workbook, one after another. */
export async function applyExcelActions(actions: readonly ExcelAction[], opts: ExcelApplyOptions = {}): Promise<ExcelApplyOutcome> {
  if (typeof Excel === "undefined" || typeof Excel.run !== "function") throw new Error("Excel is not available");
  const undo = new UndoLog();
  const results: ExcelActionResult[] = [];
  for (const a of actions) {
    try {
      const count = await Excel.run((context) => run(a)(context, undo, opts));
      results.push(typeof count === "number" ? { ok: true, count } : { ok: true });
      const undoable = UNDOABLE.indexOf(a.tool) >= 0 || (a.tool === "manage_sheet" && UNDOABLE_SHEET.indexOf(a.action) >= 0);
      if (!undoable) undo.broken = true;
    } catch (err) {
      results.push(failureOf(err));
    }
  }
  const changed = results.some((r) => r.ok);
  return { results, undo: changed && !undo.broken ? undo.steps : null };
}
