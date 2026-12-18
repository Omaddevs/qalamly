import { afterEach, describe, expect, it, vi } from "vitest";
import * as main from "../services/office/excelWorkbook";
import { needsApostrophe as mainApostrophe, splitRef as mainSplit } from "../services/office/excelActions";
import { applyXlActions, cellText, colIndex, colName, columnFormats, isDateFormat, needsApostrophe, serialToIso, splitRef, undoXlActions } from "./xlchat";

describe("the IE11 pane's workbook snapshot", () => {
  it("reads cells like the main app", () => {
    for (const [f, v, nf] of [["=A1+1", 5, "General"], ["", 45000, "dd.mm.yyyy"], ["", 45000.5, "yyyy-mm-dd hh:mm"], ["", 0.25, "h:mm"],
      ["", true, "General"], ["", "matn", "@"], ["", 12.5, "0.00"], ["", "", "General"]] as const) {
      expect(cellText(f, v, nf)).toBe(main.cellText(f, v, nf));
    }
    for (const nf of ["General", "0.00", "dd/mm/yy", "mmm", "[$-409]h:mm AM/PM", "#,##0 \"so'm\"", "m"]) expect(isDateFormat(nf)).toBe(main.isDateFormat(nf));
    for (const s of [1, 45000, 45000.75, 0.5, 60]) expect(serialToIso(s)).toBe(main.serialToIso(s));
    for (const i of [0, 25, 26, 701, 702, 16383]) {
      expect(colName(i)).toBe(main.columnLetter(i));
      expect(colIndex(colName(i))).toBe(main.columnIndex(main.columnLetter(i)));
    }
    const formats = [["General", "0.00", "dd.mm.yyyy"], ["General", "0.00", "dd.mm.yyyy"], ["General", "General", "General"]];
    const values = [["a", 1, 45000], ["b", 2, ""], ["c", 3, ""]];
    expect(columnFormats(formats, values, 2)).toEqual(main.columnFormats(formats, values, 2));
  });

  it("splits references and protects text like the main app", () => {
    for (const r of ["A1", "Sheet1!A1:B2", "'Oylik hisobot'!C3", "'It''s'!A:A"]) expect(splitRef(r)).toEqual(mainSplit(r));
    for (const s of ["00123", "+998 90", "TRUE", "matn", "12.5", "", "@x"]) expect(needsApostrophe(s)).toBe(mainApostrophe(s));
  });
});

// A small stand-in for Excel: one sheet of cells, enough to see actions run, report and undo.
function fakeExcel(cells: unknown[][], version = "1.7") {
  const log: string[] = [];
  const sheet = { name: "Sotuv", cells: cells.map((r) => r.slice()) };
  const parse = (addr: string) => {
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(addr.replace(/\$/g, "")) as RegExpExecArray;
    const col = (s: string) => s.charCodeAt(0) - 65;
    return { r: Number(m[2]) - 1, c: col(m[1] as string), r2: Number(m[4] ?? m[2]) - 1, c2: col((m[3] ?? m[1]) as string) };
  };
  const rangeAt = (r: number, c: number, rows: number, cols: number): Record<string, unknown> => {
    const read = () => Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => sheet.cells[r + i]?.[c + j] ?? ""));
    const write = (v: unknown[][]) => v.forEach((row, i) => row.forEach((x, j) => {
      sheet.cells[r + i] ??= [];
      (sheet.cells[r + i] as unknown[])[c + j] = x;
    }));
    const range: Record<string, unknown> = {
      address: `Sotuv!${String.fromCharCode(65 + c)}${r + 1}:${String.fromCharCode(65 + c + cols - 1)}${r + rows}`,
      rowCount: rows, columnCount: cols, rowIndex: r, columnIndex: c, load: () => undefined,
      get formulas() { return read(); }, set formulas(v: unknown[][]) { log.push(`write ${JSON.stringify(v)}`); write(v); },
      get values() { return read(); },
      get valueTypes() { return read().map((row) => row.map((x) => (typeof x === "string" ? "String" : "Double"))); },
      numberFormat: Array.from({ length: rows }, () => Array(cols).fill("General")),
      getCell: (i: number, j: number) => rangeAt(r + i, c + j, 1, 1),
      getRow: (i: number) => rangeAt(r + i, c, 1, cols),
      getResizedRange: (dr: number, dc: number) => rangeAt(r, c, rows + dr, cols + dc),
      worksheet: ws, format: { font: {}, fill: {} },
    };
    return range;
  };
  const ws: Record<string, unknown> = {
    name: "Sotuv",
    getRange: (addr: string) => {
      const p = parse(addr);
      return rangeAt(p.r, p.c, p.r2 - p.r + 1, p.c2 - p.c + 1);
    },
    getUsedRange: () => rangeAt(0, 0, sheet.cells.length, Math.max(...sheet.cells.map((x) => x.length))),
  };
  const wb = {
    worksheets: { getItem: () => ws, getActiveWorksheet: () => ws, items: [ws], load: () => undefined },
    tables: { items: [], load: () => undefined }, names: { items: [], load: () => undefined },
  };
  const ctx = { workbook: wb, sync: () => Promise.resolve() };
  vi.stubGlobal("Excel", { run: (fn: (c: unknown) => Promise<unknown>) => fn(ctx) });
  const n = (v: string) => Number(v.split(".")[1]);
  vi.stubGlobal("Office", { context: { requirements: { isSetSupported: (_s: string, v: string) => n(v) <= n(version) } } });
  return { sheet, log };
}

describe("applyXlActions in Excel 2016/2019", () => {
  afterEach(() => vi.unstubAllGlobals());
  const apply = (actions: unknown[]) => new Promise<{ results: unknown; undo: unknown }>((done) =>
    applyXlActions(actions as never, { activeSheet: "Sotuv", images: {} }, (results, undo) => done({ results, undo })));

  it("writes cells, reports each result and undoes them", async () => {
    const { sheet } = fakeExcel([["Ism", "Summa"], ["Ali", 5], ["Vali", 7]]);
    const out = await apply([
      { tool: "write_cells", range: "C1", values: [["Jami"], [null]] },
      { tool: "add_comment", cell: "A1", text: "?" },
    ]);
    expect(out.results).toEqual([{ ok: true, count: 1 }, { ok: false, error: "unsupported" }]);
    expect(sheet.cells[0]).toEqual(["Ism", "Summa", "Jami"]);
    expect(out.undo).not.toBeNull();
    await new Promise((done) => undoXlActions(out.undo as never, done));
    expect(sheet.cells[0]?.[2]).toBe("");
  });

  it("finds and replaces without ExcelApi 1.9", async () => {
    const { sheet } = fakeExcel([["olma", "nok"], ["Olma pishgan", "=A1"]]);
    const out = await apply([{ tool: "find_replace", find: "olma", replace: "anor" }]);
    expect(out.results).toEqual([{ ok: true, count: 2 }]);
    expect(sheet.cells).toEqual([["anor", "nok"], ["anor pishgan", "=A1"]]);
  });

  it("removes duplicate rows without ExcelApi 1.9", async () => {
    const { sheet } = fakeExcel([["Ism", "Shahar"], ["Ali", "Toshkent"], ["ali", "toshkent"], ["Vali", "Samarqand"]]);
    const out = await apply([{ tool: "remove_duplicates", range: "A1:B4" }]);
    expect(out.results).toEqual([{ ok: true, count: 1 }]);
    expect(sheet.cells).toEqual([["Ism", "Shahar"], ["Ali", "Toshkent"], ["Vali", "Samarqand"], ["", ""]]);
  });

  it("turns undo off when formatting can't be saved (before ExcelApi 1.9)", async () => {
    fakeExcel([["a"]]);
    const out = await apply([{ tool: "format_cells", range: "A1", font: { bold: true } }]);
    expect(out.results).toEqual([{ ok: true }]);
    expect(out.undo).toBeNull();
  });
});
