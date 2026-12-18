// Small Excel helpers for the Formulas, Format and Translate tabs: the selection, putting a formula into
// a cell and reading its result back, AutoSum-like quick totals, and the active sheet as text for the AI.
// Every change returns undo steps (excelActions.ts), so each tab can offer its own Undo: Excel's Ctrl+Z
// does not undo what an add-in did.

import { needsApostrophe, textSafe, type UndoStep } from "./excelActions";
import { propRegex } from "../../modules/transliteration/alifbo";
import { cellText, columnFormats, columnIndex, columnLetter, localAddress } from "./excelWorkbook";

export interface SelectionInfo {
  sheet: string;
  /** The selected range on its sheet, "B2:D9". */
  address: string;
  /** The active cell, "B2". */
  cell: string;
  rows: number;
  columns: number;
}

/** 'Savdo 2026' for a name that needs quotes, Savdo otherwise. */
// Built at run time: Office 2016/2019 (IE11) shares this module and has no \p{…} (there: Latin and Cyrillic letters).
const PLAIN_NAME = propRegex("^[\\p{L}_][\\p{L}\\p{N}_.]*$", "^[A-Za-z_À-ɏЀ-ӿ][A-Za-z0-9_.À-ɏЀ-ӿ]*$");

export function quoteSheet(name: string): string {
  return PLAIN_NAME.test(name) && !/^[A-Z]{1,3}\d+$/i.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** A range as it is written in a formula placed on `onSheet`: without the sheet when it is the same one. */
export function refFor(sheet: string, address: string, onSheet: string): string {
  return sheet === onSheet ? address : `${quoteSheet(sheet)}!${address}`;
}

/** "B2" → { row: 1, col: 1 } (from 0). */
export function cellPos(a1: string): { row: number; col: number } {
  const m = /^\$?([A-Z]+)\$?(\d+)/i.exec(a1);
  if (!m) return { row: 0, col: 0 };
  return { row: Number(m[2]) - 1, col: columnIndex(m[1] as string) };
}

export async function readSelection(): Promise<SelectionInfo> {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    const cell = context.workbook.getActiveCell();
    range.load("address,rowCount,columnCount");
    cell.load("address");
    range.worksheet.load("name");
    await context.sync();
    return {
      sheet: range.worksheet.name,
      address: localAddress(range.address),
      cell: localAddress(cell.address),
      rows: range.rowCount,
      columns: range.columnCount,
    };
  });
}

/** Call `handler` when the user selects other cells; returns the function that stops it. */
export function onSelectionChanged(handler: () => void): () => void {
  if (typeof Office === "undefined" || !Office.context?.document?.addHandlerAsync) return () => undefined;
  const h = () => handler();
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, h);
  return () => {
    try {
      Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler: h });
    } catch {
      /* the pane is closing */
    }
  };
}

/** What a cell held, so it can be put back. */
async function saveCells(context: Excel.RequestContext, sheet: string, range: Excel.Range): Promise<UndoStep> {
  range.load("address,formulas,numberFormat,valueTypes");
  await context.sync();
  return { kind: "cells", sheet, address: localAddress(range.address), formulas: textSafe(range.formulas, range.valueTypes), numberFormat: range.numberFormat };
}

export interface FormulaResult {
  /** What the cell shows now, e.g. "1 250 000" or "#N/A". */
  shown: string;
  /** The Excel error the formula gives, "#N/A", "#REF!"…, if any. */
  error: string | null;
  undo: UndoStep[];
}

/** Put a formula into a cell (Excel's own message when Excel refuses it) and read what it shows. */
export async function writeFormula(sheet: string, cell: string, formula: string): Promise<FormulaResult> {
  return Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem(sheet);
    const target = ws.getRange(cell).getCell(0, 0);
    const undo = [await saveCells(context, sheet, target)];
    target.formulas = [[formula]];
    await context.sync();
    target.load("text,valueTypes");
    await context.sync();
    const shown = String(target.text[0]?.[0] ?? "");
    const error = target.valueTypes[0]?.[0] === "Error" ? shown || "#VALUE!" : null;
    return { shown, error, undo };
  });
}

/** The formula of a cell ("" when it holds a constant), with its sheet and address. */
export async function readActiveFormula(): Promise<{ sheet: string; cell: string; formula: string; shown: string }> {
  return Excel.run(async (context) => {
    const cell = context.workbook.getActiveCell();
    cell.load("address,formulas,text");
    cell.worksheet.load("name");
    await context.sync();
    const f = cell.formulas[0]?.[0];
    return {
      sheet: cell.worksheet.name,
      cell: localAddress(cell.address),
      formula: typeof f === "string" && f.startsWith("=") ? f : "",
      shown: String(cell.text[0]?.[0] ?? ""),
    };
  });
}

export type Aggregate = "SUM" | "AVERAGE" | "COUNT" | "MAX" | "MIN";

/**
 * AutoSum: totals under each selected column (or right of a selected row). With one cell selected,
 * the total goes into that cell, over the numbers just above it (or, if none, just left of it).
 * Returns where the formulas went, and undo steps.
 */
export async function quickTotal(fn: Aggregate): Promise<{ address: string; count: number; undo: UndoStep[] }> {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("address,rowCount,columnCount,rowIndex,columnIndex,values");
    range.worksheet.load("name");
    await context.sync();
    const ws = range.worksheet;
    const sheet = ws.name;
    const { rowCount: rows, columnCount: cols, rowIndex: r0, columnIndex: c0 } = range;
    const isNum = (v: unknown) => typeof v === "number";

    if (rows === 1 && cols === 1) {
      // Look at up to 500 cells above, then to the left, for the block of numbers next to this cell.
      const up = Math.min(500, r0);
      const left = Math.min(200, c0);
      const above = up ? ws.getRangeByIndexes(r0 - up, c0, up, 1) : null;
      const before = left ? ws.getRangeByIndexes(r0, c0 - left, 1, left) : null;
      above?.load("values");
      before?.load("values");
      await context.sync();
      /** How many numbers there are in a row right next to the cell. */
      const run = (vals: unknown[]) => {
        let n = 0;
        for (let i = vals.length - 1; i >= 0 && isNum(vals[i]); i--) n++;
        return n;
      };
      const nUp = above ? run(above.values.map((r) => r[0])) : 0;
      const nLeft = before ? run(before.values[0] ?? []) : 0;
      let source: string;
      if (nUp > 0) source = `${columnLetter(c0)}${r0 - nUp + 1}:${columnLetter(c0)}${r0}`;
      else if (nLeft > 0) source = `${columnLetter(c0 - nLeft)}${r0 + 1}:${columnLetter(c0 - 1)}${r0 + 1}`;
      else throw new Error("no numbers");
      const target = ws.getRangeByIndexes(r0, c0, 1, 1);
      const undo = [await saveCells(context, sheet, target)];
      target.formulas = [[`=${fn}(${source})`]];
      await context.sync();
      return { address: `${columnLetter(c0)}${r0 + 1}`, count: 1, undo };
    }

    // A row of numbers: totals on its right. Otherwise one total under each column.
    const across = rows === 1;
    const target = across ? ws.getRangeByIndexes(r0, c0 + cols, 1, 1) : ws.getRangeByIndexes(r0 + rows, c0, 1, cols);
    const undo = [await saveCells(context, sheet, target)];
    if (across) {
      target.formulas = [[`=${fn}(${columnLetter(c0)}${r0 + 1}:${columnLetter(c0 + cols - 1)}${r0 + 1})`]];
    } else {
      // Columns without any number (a name column) get no total.
      target.formulas = [Array.from({ length: cols }, (_, j) => {
        const hasNum = range.values.some((r) => isNum(r[j]));
        const col = columnLetter(c0 + j);
        return hasNum ? `=${fn}(${col}${r0 + 1}:${col}${r0 + rows})` : "";
      })];
    }
    target.load("address");
    await context.sync();
    return { address: localAddress(target.address), count: across ? 1 : cols, undo };
  });
}

/** Put back what undo steps saved (cells only; other kinds go through undoExcelActions). */
export { undoExcelActions as undoSteps } from "./excelActions";

/**
 * The active sheet as text for the AI, like the chat's workbook view: "Sheet: name (used A1:F500)",
 * then "row: A=… | B=…" lines, at most `maxRows` rows and `maxChars` characters.
 */
export async function sheetContext(maxRows = 60, maxChars = 20_000): Promise<{ sheet: string; text: string }> {
  return Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getActiveWorksheet();
    ws.load("name");
    const used = ws.getUsedRangeOrNullObject(true);
    used.load("address,rowCount,columnCount,rowIndex,columnIndex");
    await context.sync();
    if (used.isNullObject) return { sheet: ws.name, text: `Sheet: ${ws.name} (empty)` };
    const cols = Math.min(used.columnCount, 40);
    const rows = Math.min(used.rowCount, maxRows);
    const top = ws.getRangeByIndexes(used.rowIndex, used.columnIndex, rows, cols);
    top.load("formulas,values,numberFormat");
    await context.sync();
    const lines = [`Sheet: ${ws.name} (used range ${localAddress(used.address)}, ${used.rowCount} rows)`];
    const formats = columnFormats(top.numberFormat as string[][], top.values, used.columnIndex);
    if (Object.keys(formats).length) lines.push(`Number formats: ${Object.entries(formats).map(([c, f]) => `${c}=${f}`).join(", ")}`);
    let chars = lines.join("\n").length;
    for (let i = 0; i < rows; i++) {
      const cells: string[] = [];
      for (let j = 0; j < cols; j++) {
        const t = cellText(top.formulas[i]?.[j], top.values[i]?.[j], String(top.numberFormat[i]?.[j] ?? "General"));
        if (t) cells.push(`${columnLetter(used.columnIndex + j)}=${t}`);
      }
      if (!cells.length) continue;
      const line = `${used.rowIndex + i + 1}: ${cells.join(" | ")}`;
      if (chars + line.length > maxChars) break;
      lines.push(line);
      chars += line.length + 1;
    }
    if (used.rowCount > rows) lines.push(`… ${used.rowCount - rows} more rows down to row ${used.rowIndex + used.rowCount}`);
    return { sheet: ws.name, text: lines.join("\n") };
  });
}

/** The range a tool works on: the selection, or with one cell selected, the block of data around it. */
export async function workRange(): Promise<SelectionInfo & { ref: string }> {
  return Excel.run(async (context) => {
    let range = context.workbook.getSelectedRange();
    range.load("rowCount,columnCount");
    await context.sync();
    if (range.rowCount * range.columnCount === 1) {
      const around = excelSupportsRegion() ? range.getSurroundingRegion() : range.worksheet.getUsedRange(true);
      around.load("rowCount,columnCount");
      await context.sync();
      if (around.rowCount * around.columnCount > 1) range = around;
    }
    const cell = context.workbook.getActiveCell();
    range.load("address,rowCount,columnCount");
    range.worksheet.load("name");
    cell.load("address");
    await context.sync();
    const sheet = range.worksheet.name;
    const address = localAddress(range.address);
    return { sheet, address, cell: localAddress(cell.address), rows: range.rowCount, columns: range.columnCount, ref: `${quoteSheet(sheet)}!${address}` };
  });
}

const excelSupportsRegion = () =>
  typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("ExcelApi", "1.13") === true;

/**
 * Change the constants of the selection (formulas stay): `change` gets the values and formulas of the
 * selection (cut to the used part of the sheet) and returns the new value per cell, undefined to keep it.
 * Only changed cells are written; text that Excel would turn into a number keeps a leading apostrophe.
 */
export async function transformSelection(
  change: (values: unknown[][], formulas: unknown[][]) => (unknown | undefined)[][],
  maxCells = 200_000,
): Promise<{ count: number; undo: UndoStep[] }> {
  return Excel.run(async (context) => {
    const selected = context.workbook.getSelectedRange();
    const used = selected.worksheet.getUsedRangeOrNullObject(true);
    await context.sync();
    if (used.isNullObject) return { count: 0, undo: [] };
    const range = selected.getIntersectionOrNullObject(used);
    range.load("rowCount,columnCount");
    await context.sync();
    if (range.isNullObject) return { count: 0, undo: [] };
    if (range.rowCount * range.columnCount > maxCells) throw new Error("too many cells");
    range.load("values,formulas,rowIndex,columnIndex");
    range.worksheet.load("name");
    await context.sync();
    const next = change(range.values, range.formulas);
    const changed: { r: number; c: number; v: unknown }[] = [];
    next.forEach((row, r) => row.forEach((v, c) => {
      const f = range.formulas[r]?.[c];
      if (v !== undefined && !(typeof f === "string" && f.startsWith("="))) changed.push({ r, c, v });
    }));
    if (!changed.length) return { count: 0, undo: [] };
    // Save only the block that changes.
    const r0 = Math.min(...changed.map((x) => x.r));
    const r1 = Math.max(...changed.map((x) => x.r));
    const c0 = Math.min(...changed.map((x) => x.c));
    const c1 = Math.max(...changed.map((x) => x.c));
    const ws = range.worksheet;
    const block = ws.getRangeByIndexes(range.rowIndex + r0, range.columnIndex + c0, r1 - r0 + 1, c1 - c0 + 1);
    const undo = [await saveCells(context, ws.name, block)];
    for (let i = 0; i < changed.length; i += 2000) {
      for (const { r, c, v } of changed.slice(i, i + 2000)) {
        const value = typeof v === "string" && needsApostrophe(v) ? `'${v}` : v;
        ws.getRangeByIndexes(range.rowIndex + r, range.columnIndex + c, 1, 1).formulas = [[value]];
      }
      await context.sync();
    }
    return { count: changed.length, undo };
  });
}
