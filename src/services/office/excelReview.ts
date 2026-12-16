// Reading and writing the text cells of an Excel workbook, for the Review tools (spelling,
// comparing sheets, Cyrillic ↔ Latin). Only cells that hold text constants are read for
// rewriting: formulas, numbers, dates and booleans are never changed.

export interface TextCell {
  sheet: string;
  /** A1 address on the sheet, e.g. "C7". */
  address: string;
  text: string;
}

/** Which cells a tool works on. */
export type CellScope = "selection" | "sheet" | "workbook";

/** "C" for column index 2 (from 0). */
export function columnName(i: number): string {
  let s = "";
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** "Sheet1!B3:D9" or "B3" → the first row and column (from 0). */
export function startOf(address: string): { row: number; col: number } {
  const a1 = (address.split("!").pop() ?? "").replace(/\$/g, "").split(":")[0] ?? "A1";
  const m = /^([A-Z]+)(\d+)$/.exec(a1);
  if (!m) return { row: 0, col: 0 };
  let col = 0;
  for (const ch of m[1] as string) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(m[2]) - 1, col: col - 1 };
}

const isText = (value: unknown, formula: unknown) =>
  typeof value === "string" && value.trim() !== "" && !(typeof formula === "string" && formula.startsWith("="));

/** The text cells of the selection, the active sheet or every sheet, with what each one holds. */
export async function readTextCells(scope: CellScope, maxCells = 200_000): Promise<TextCell[]> {
  return Excel.run(async (context) => {
    const ranges: { ws: Excel.Worksheet; range: Excel.Range }[] = [];
    if (scope === "selection") {
      const range = context.workbook.getSelectedRange();
      ranges.push({ ws: range.worksheet, range });
    } else {
      let list: Excel.Worksheet[] = [context.workbook.worksheets.getActiveWorksheet()];
      if (scope === "workbook") {
        const all = context.workbook.worksheets;
        all.load("items");
        await context.sync();
        list = all.items;
      }
      for (const ws of list) ranges.push({ ws, range: ws.getUsedRangeOrNullObject(true) });
    }
    for (const r of ranges) r.ws.load("name");
    await context.sync();
    const live = ranges.filter((r) => !r.range.isNullObject);
    for (const r of live) r.range.load("address,values,formulas,rowCount,columnCount");
    await context.sync();
    const out: TextCell[] = [];
    let seen = 0;
    for (const { ws, range } of live) {
      const sheet = ws.name;
      seen += range.rowCount * range.columnCount;
      if (seen > maxCells) throw new Error("too many cells");
      const { row, col } = startOf(range.address);
      range.values.forEach((rowValues, i) => rowValues.forEach((v, j) => {
        if (isText(v, range.formulas[i]?.[j])) out.push({ sheet, address: `${columnName(col + j)}${row + i + 1}`, text: v as string });
      }));
    }
    return out;
  });
}

/**
 * Write new texts into cells, each only if the cell still holds the text it was read with.
 * Returns, per cell, whether it was written.
 */
export async function writeTextCells(cells: readonly (TextCell & { next: string })[]): Promise<boolean[]> {
  return Excel.run(async (context) => {
    const ranges = cells.map((c) => {
      const r = context.workbook.worksheets.getItem(c.sheet).getRange(c.address);
      r.load("values,formulas");
      return r;
    });
    await context.sync();
    const ok = cells.map((c, i) => {
      const r = ranges[i] as Excel.Range;
      const v = r.values[0]?.[0];
      if (!isText(v, r.formulas[0]?.[0]) || v !== c.text) return false;
      r.values = [[c.next]];
      return true;
    });
    await context.sync();
    return ok;
  });
}

/** Go to a cell: activate its sheet and select it. */
export async function selectCell(sheet: string, address: string): Promise<void> {
  await Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem(sheet);
    ws.activate();
    ws.getRange(address).select();
    await context.sync();
  });
}

/** The sheets of the workbook, in order, and which one is active. */
export async function listSheets(): Promise<{ names: string[]; active: string }> {
  return Excel.run(async (context) => {
    const all = context.workbook.worksheets;
    all.load("items/name");
    const act = context.workbook.worksheets.getActiveWorksheet();
    act.load("name");
    await context.sync();
    return { names: all.items.map((w) => w.name), active: act.name };
  });
}

/** A sheet's used range as text, row by row, from A1 (so positions match between sheets). Numbers and dates as Excel shows them. */
export async function readSheetGrid(sheet: string, maxCells = 200_000): Promise<string[][]> {
  return Excel.run(async (context) => {
    const used = context.workbook.worksheets.getItem(sheet).getUsedRangeOrNullObject(true);
    used.load("address,text,rowCount,columnCount");
    await context.sync();
    if (used.isNullObject) return [];
    if (used.rowCount * used.columnCount > maxCells) throw new Error("too many cells");
    const { row, col } = startOf(used.address);
    const grid: string[][] = Array.from({ length: row }, () => []);
    for (const r of used.text) grid.push([...Array.from({ length: col }, () => ""), ...r.map((x) => String(x ?? ""))]);
    return grid;
  });
}

/** Fill these cells of a sheet with a colour (to mark differences). */
export async function markCells(sheet: string, addresses: readonly string[], color = "#FFF2CC"): Promise<void> {
  await Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem(sheet);
    for (let i = 0; i < addresses.length; i += 500) {
      for (const a of addresses.slice(i, i + 500)) ws.getRange(a).format.fill.color = color;
      await context.sync();
    }
  });
}
