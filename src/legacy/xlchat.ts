// The chat's workbook actions in Excel 2016/2019 (Internet Explorer 11): the same as the main app's
// (src/services/office/excelActions.ts, the snapshot of src/services/office/excelWorkbook.ts), written
// in ES5 with Office's own promises (no Promise, no async). The server reads the workbook snapshot
// and proposes the actions (backend/src/ai/excelTools.ts); they run here as soon as the answer ends,
// each in its own Excel.run, and the card can undo them when every one that ran can be undone.
//
// Excel 2016 from an MSI has ExcelApi 1.1-1.2, Click-to-Run 2016 and 2019 up to 1.8. Where the main
// app uses a newer API (copy, autofill, remove duplicates, find and replace) the same result is made
// here from cell values; what has no such way (comments, pictures, grouping, page setup) reports
// "not in this version of Excel". Without getCellProperties (1.9) cell formatting can't be saved,
// so actions that change formatting turn the Undo button off rather than undo half.

import type { CellValue, ExcelAction, ExcelActionError, ExcelActionResult } from "../services/office/excelActions";
import { convert, detectScript, type Script } from "../modules/transliteration/alifbo";

type T = (key: string, vars?: Record<string, string | number>) => string;
type P = OfficeExtension.IPromise<unknown>;

function has(v: string): boolean {
  try {
    return !!(Office.context && Office.context.requirements && Office.context.requirements.isSetSupported("ExcelApi", v));
  } catch (e) {
    return false;
  }
}

// ── addresses ─────────────────────────────────────────────────────────────
/** 0 → A, 26 → AA. */
export function colName(i: number): string {
  let n = i + 1;
  let s = "";
  while (n > 0) {
    s = String.fromCharCode(65 + (n - 1) % 26) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
/** "AB" → 27. */
export function colIndex(letters: string): number {
  let n = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) n = n * 26 + up.charCodeAt(i) - 64;
  return n - 1;
}
/** "'My sheet'!A1:B2" → ["My sheet", "A1:B2"]; "A1" → [null, "A1"]. */
export function splitRef(ref: string): [string | null, string] {
  const s = ref.replace(/^\s+|\s+$/g, "");
  const bang = s.lastIndexOf("!");
  if (bang < 0) return [null, s];
  let sheet = s.slice(0, bang).replace(/^\s+|\s+$/g, "");
  if (sheet.charAt(0) === "'" && sheet.charAt(sheet.length - 1) === "'") sheet = sheet.slice(1, -1).replace(/''/g, "'");
  return [sheet, s.slice(bang + 1).replace(/^\s+|\s+$/g, "")];
}
const ADDRESS = /^\$?[A-Za-z]{1,3}\$?\d{1,7}(:\$?[A-Za-z]{1,3}\$?\d{1,7})?$|^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$|^\$?\d{1,7}:\$?\d{1,7}$/;
const isAddress = (s: string) => ADDRESS.test(s.replace(/^\s+|\s+$/g, ""));
const isColumnLetter = (s: string) => /^[A-Za-z]{1,3}$/.test(s) && colIndex(s) < 16384;
/** A block of cells by position, as an address (getRangeByIndexes is ExcelApi 1.4). */
const block = (row: number, col: number, rows: number, cols: number) =>
  colName(col) + (row + 1) + ":" + colName(col + Math.max(1, cols) - 1) + (row + Math.max(1, rows));

// ── the snapshot (excelWorkbook.ts readWorkbook) ──────────────────────────
const MAX_CELLS = 150000;
const CHUNK_CELLS = 20000;
const CELL_CHARS = 2000;

interface Sheet {
  name: string; visible: boolean; used?: string; top: number; left: number; rows: number; columns: number; cells: string[][];
  formats?: Record<string, string>; frozen?: { rows: number; columns: number };
  tables?: Array<{ name: string; range: string; headers: string[]; style?: string; totals?: boolean }>;
  charts?: Array<{ name: string; type: string; title?: string }>; protected?: boolean;
}
export interface Workbook { activeSheet: string; selection?: string; sheets: Sheet[]; names?: Array<{ name: string; value: string }> }

export function isDateFormat(format: string): boolean {
  if (!format || format === "General") return false;
  const bare = format.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "").replace(/\\./g, "");
  return /[dy]/i.test(bare) || /h/i.test(bare) || (/m/i.test(bare) && /[s:]/i.test(bare)) || /^m+$/i.test(bare.replace(/^\s+|\s+$/g, ""));
}
const pad = (n: number) => (n < 10 ? "0" : "") + n;
export function serialToIso(serial: number): string {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86400000));
  const time = pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes()) + (d.getUTCSeconds() ? ":" + pad(d.getUTCSeconds()) : "");
  if (serial < 1 && serial >= 0) return time;
  const date = d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
  return Math.abs(serial % 1) > 1e-9 ? date + " " + time : date;
}
function valueText(v: unknown, format: string): string {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") return isDateFormat(format) ? serialToIso(v) : String(v);
  return String(v);
}
export function cellText(formula: unknown, value: unknown, format: string): string {
  const text = typeof formula === "string" && formula.charAt(0) === "=" ? formula + " ⇒ " + valueText(value, format) : valueText(value, format);
  return text.length > CELL_CHARS ? text.slice(0, CELL_CHARS - 1) + "…" : text;
}
/** The number format most cells of each column share (at least half the filled ones), General left out. */
export function columnFormats(formats: string[][], values: unknown[][], left: number): Record<string, string> {
  const out: Record<string, string> = {};
  const columns = formats[0] ? formats[0].length : 0;
  for (let c = 0; c < columns; c++) {
    const counts: Record<string, number> = {};
    const order: string[] = [];
    let filled = 0;
    for (let r = 0; r < formats.length; r++) {
      const v = (values[r] || [])[c];
      if (v === "" || v === null || v === undefined) continue;
      filled++;
      const f = String((formats[r] as string[])[c] || "General");
      if (f === "General") continue;
      if (!counts[f]) {
        counts[f] = 0;
        order.push(f);
      }
      counts[f] = (counts[f] as number) + 1;
    }
    let best = "";
    for (let i = 0; i < order.length; i++) if (!best || (counts[order[i] as string] as number) > (counts[best] as number)) best = order[i] as string;
    if (best && (counts[best] as number) * 2 >= filled) out[colName(left + c)] = best;
  }
  return out;
}
const local = (address: string) => address.slice(address.lastIndexOf("!") + 1);

/** Read the workbook for the chat; null when Excel can't be read. Extras this Excel lacks are left out. */
export function readWorkbook(done: (w: Workbook | null) => void) {
  let result: Workbook | null = null;
  Excel.run((ctx) => {
    const wb = ctx.workbook;
    const sheets = wb.worksheets;
    sheets.load("items/name,items/visibility");
    const active = sheets.getActiveWorksheet();
    active.load("name");
    const out: Workbook = { activeSheet: "", sheets: [] };
    const used: Array<Excel.Range | null> = [];
    result = out;
    // Only the sheets are a must. The selection (a chart or a picture selected) and the names each
    // load on their own: when one fails the chat still gets the workbook, and with it its tools.
    return ctx.sync().then(() => {
      out.activeSheet = active.name;
      for (let i = 0; i < sheets.items.length; i++) {
        const ws = sheets.items[i] as Excel.Worksheet;
        out.sheets.push({ name: ws.name, visible: ws.visibility === "Visible", top: 0, left: 0, rows: 0, columns: 0, cells: [] });
      }
      const sel = wb.getSelectedRange();
      sel.load("address");
      return ctx.sync().then(() => {
        out.selection = sel.address;
      }, () => undefined);
    }).then(() => {
      const names = wb.names;
      names.load("items/name,items/value,items/visible");
      return ctx.sync().then(() => {
        const vis: Array<{ name: string; value: string }> = [];
        for (let i = 0; i < names.items.length && vis.length < 1000; i++) {
          const n = names.items[i] as Excel.NamedItem;
          if (n.visible) vis.push({ name: n.name, value: String(n.value).slice(0, 1000) });
        }
        if (vis.length) out.names = vis;
      }, () => undefined);
    }).then(() => {
      // Each sheet's used range on its own: an empty sheet fails getUsedRange before ExcelApi 1.4.
      const one = (i: number): P => {
        if (i >= sheets.items.length) return ctx.sync();
        const ws = sheets.items[i] as Excel.Worksheet;
        const u = has("1.4") ? ws.getUsedRangeOrNullObject(true) : ws.getUsedRange();
        u.load("address,rowIndex,columnIndex,rowCount,columnCount");
        return ctx.sync().then(() => {
          used.push(u.isNullObject ? null : u);
        }, () => {
          used.push(null);
        }).then(() => one(i + 1));
      };
      return one(0);
    }).then(() => {
      // Tables and charts (ExcelApi 1.1), protection (1.2), frozen panes (1.7): each guarded.
      const tables: Excel.TableCollection[] = [];
      const charts: Excel.ChartCollection[] = [];
      for (let i = 0; i < sheets.items.length; i++) {
        const ws = sheets.items[i] as Excel.Worksheet;
        const tc = ws.tables;
        tc.load("items/name,items/style,items/showTotals");
        tables.push(tc);
        const cc = ws.charts;
        cc.load(has("1.7") ? "items/name,items/chartType" : "items/name");
        charts.push(cc);
        if (has("1.2")) ws.protection.load("protected");
      }
      return ctx.sync().then(() => {
        const parts: Array<Array<{ name: string; style: string; totals: boolean; range: Excel.Range; header: Excel.Range }>> = [];
        const titles: Array<Array<{ name: string; type: string; title: Excel.ChartTitle }>> = [];
        for (let i = 0; i < sheets.items.length; i++) {
          const s = out.sheets[i] as Sheet;
          if (has("1.2") && (sheets.items[i] as Excel.Worksheet).protection.protected) s.protected = true;
          const tp: Array<{ name: string; style: string; totals: boolean; range: Excel.Range; header: Excel.Range }> = [];
          const tcs = tables[i] as Excel.TableCollection;
          for (let k = 0; k < tcs.items.length; k++) {
            const t = tcs.items[k] as Excel.Table;
            const range = t.getRange();
            range.load("address");
            const header = t.getHeaderRowRange();
            header.load("values");
            tp.push({ name: t.name, style: t.style, totals: t.showTotals, range, header });
          }
          parts.push(tp);
          const cp: Array<{ name: string; type: string; title: Excel.ChartTitle }> = [];
          const ccs = charts[i] as Excel.ChartCollection;
          for (let k = 0; k < ccs.items.length; k++) {
            const c = ccs.items[k] as Excel.Chart;
            const title = c.title;
            title.load("text");
            cp.push({ name: c.name, type: has("1.7") ? String(c.chartType) : "Chart", title });
          }
          titles.push(cp);
        }
        return ctx.sync().then(() => {
          for (let i = 0; i < parts.length; i++) {
            const tp = parts[i] as Array<{ name: string; style: string; totals: boolean; range: Excel.Range; header: Excel.Range }>;
            if (tp.length) {
              (out.sheets[i] as Sheet).tables = tp.map((x) => {
                const t: { name: string; range: string; headers: string[]; style?: string; totals?: boolean } = {
                  name: x.name, range: local(x.range.address), headers: ((x.header.values[0] || []) as unknown[]).map((v) => String(v)),
                };
                if (x.style) t.style = x.style;
                if (x.totals) t.totals = true;
                return t;
              });
            }
            const cp = titles[i] as Array<{ name: string; type: string; title: Excel.ChartTitle }>;
            if (cp.length) {
              (out.sheets[i] as Sheet).charts = cp.map((x) => {
                const c: { name: string; type: string; title?: string } = { name: x.name, type: x.type };
                if (x.title.text) c.title = x.title.text;
                return c;
              });
            }
          }
        }, () => undefined);
      }, () => undefined);
    }).then(() => {
      if (!has("1.7")) return ctx.sync();
      const locs: Excel.Range[] = [];
      for (let i = 0; i < sheets.items.length; i++) {
        const loc = (sheets.items[i] as Excel.Worksheet).freezePanes.getLocationOrNullObject();
        loc.load("rowCount,columnCount");
        locs.push(loc);
      }
      return ctx.sync().then(() => {
        for (let i = 0; i < locs.length; i++) {
          const loc = locs[i] as Excel.Range;
          if (!loc.isNullObject) {
            (out.sheets[i] as Sheet).frozen = { rows: loc.rowCount >= 1048576 ? 0 : loc.rowCount, columns: loc.columnCount >= 16384 ? 0 : loc.columnCount };
          }
        }
      }, () => undefined);
    }).then(() => {
      // Cells: the active sheet first, so the budget goes to it.
      let budget = MAX_CELLS;
      const order: number[] = [];
      for (let i = 0; i < out.sheets.length; i++) if ((out.sheets[i] as Sheet).name === out.activeSheet) order.push(i);
      for (let i = 0; i < out.sheets.length; i++) if ((out.sheets[i] as Sheet).name !== out.activeSheet) order.push(i);
      const sheetCells = (k: number): P => {
        if (k >= order.length) return ctx.sync();
        const i = order[k] as number;
        const u = used[i];
        const s = out.sheets[i] as Sheet;
        if (!u || budget <= 0) return sheetCells(k + 1);
        s.used = local(u.address);
        s.top = u.rowIndex;
        s.left = u.columnIndex;
        s.rows = u.rowCount;
        s.columns = u.columnCount;
        const cols = u.columnCount;
        const rows = Math.min(u.rowCount, Math.floor(budget / Math.max(1, cols)));
        budget -= rows * cols;
        const step = Math.max(1, Math.floor(CHUNK_CELLS / Math.max(1, cols)));
        const allF: string[][] = [];
        const allV: unknown[][] = [];
        const ws = sheets.items[i] as Excel.Worksheet;
        const chunk = (r: number): P => {
          if (r >= rows) {
            const f = columnFormats(allF, allV, u.columnIndex);
            if (Object.keys(f).length) s.formats = f;
            return sheetCells(k + 1);
          }
          const n = Math.min(step, rows - r);
          const part = ws.getRange(block(u.rowIndex + r, u.columnIndex, n, cols));
          part.load("formulas,values,numberFormat");
          return ctx.sync().then(() => {
            for (let x = 0; x < part.values.length; x++) {
              const row = part.values[x] as unknown[];
              const fr = (part.formulas[x] || []) as unknown[];
              const nf = (part.numberFormat[x] || []) as unknown[];
              const line: string[] = [];
              for (let c = 0; c < row.length; c++) line.push(cellText(fr[c], row[c], String(nf[c] === undefined ? "General" : nf[c])));
              let end = line.length;
              while (end > 0 && line[end - 1] === "") end--;
              s.cells.push(line.slice(0, end));
              allF.push(nf.map((v) => String(v)));
              allV.push(row);
            }
            return chunk(r + n);
          });
        };
        // A sheet whose cells fail to read keeps the rows read so far (its used range still shows
        // the data is there); the other sheets go on.
        return chunk(0).then(undefined, () => sheetCells(k + 1));
      };
      return sheetCells(0);
    });
  }).then(() => done(result), () => done(null));
}

// ── running the actions (excelActions.ts applyExcelActions) ───────────────

/** What undoing an answer does, as plain data (a subset of excelActions.ts UndoStep). */
export type UndoStep =
  | { kind: "cells"; sheet: string; address: string; formulas: unknown[][]; numberFormat: unknown[][] }
  | { kind: "deleteSheet"; name: string }
  | { kind: "renameSheet"; from: string; to: string }
  | { kind: "sheetState"; name: string; visibility?: string; tabColor?: string; position?: number; gridlines?: boolean }
  | { kind: "freeze"; sheet: string; address: string | null }
  | { kind: "deleteCells"; sheet: string; address: string; shift: "up" | "left" }
  | { kind: "deleteCf"; sheet: string; address: string; id: string }
  | { kind: "deleteChart"; sheet: string; name: string }
  | { kind: "unTable"; name: string }
  | { kind: "deleteName"; name: string };

interface Failure { xlCode: ExcelActionError; detail?: string }
const fail = (code: ExcelActionError, detail?: string): Failure => ({ xlCode: code, detail });
const need = (v: string) => {
  if (!has(v)) throw fail("unsupported");
};

const UNDO_CELLS = 60000;
const BIG_RANGE = 200000;
const PT_PER_CM = 28.3465;

class UndoLog {
  steps: UndoStep[] = [];
  cells = 0;
  broken = false;
}

/** Text Excel would turn into something else when written back ("00123", "+998…", "TRUE") keeps an apostrophe. */
export function needsApostrophe(text: string): boolean {
  if (!text) return false;
  return /^[+\-@]/.test(text) || /^[\d\s.,:/%$-]+$/.test(text) || /^(true|false)$/i.test(text.replace(/^\s+|\s+$/g, ""));
}

function trim(s: string): string {
  return s.replace(/^\s+|\s+$/g, "");
}
function fillArray<V>(rows: number, cols: number, v: V): V[][] {
  const out: V[][] = [];
  for (let r = 0; r < rows; r++) {
    const row: V[] = [];
    for (let c = 0; c < cols; c++) row.push(v);
    out.push(row);
  }
  return out;
}
function rectangle(values: CellValue[][]): CellValue[][] {
  let width = 0;
  for (let i = 0; i < values.length; i++) width = Math.max(width, (values[i] as CellValue[]).length);
  return values.map((r) => {
    const row = r.slice();
    while (row.length < width) row.push(null);
    return row;
  });
}
function ruleFormula(v: string | number | undefined): string | undefined {
  if (v === undefined) return undefined;
  if (typeof v === "number") return String(v);
  const s = trim(v);
  if (s.charAt(0) === "=") return s;
  if (/^-?\d+([.,]\d+)?$/.test(s)) return s.replace(",", ".");
  const d = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (d) return "=DATE(" + Number(d[1]) + "," + Number(d[2]) + "," + Number(d[3]) + ")";
  return '="' + s.replace(/"/g, '""') + '"';
}
const OPERATOR: Record<string, string> = {
  between: "Between", not_between: "NotBetween", equal: "EqualTo", not_equal: "NotEqualTo",
  greater: "GreaterThan", less: "LessThan", greater_or_equal: "GreaterThanOrEqual", less_or_equal: "LessThanOrEqual",
};
const CHART_TYPE: Record<string, string> = {
  column: "ColumnClustered", stacked_column: "ColumnStacked", stacked_column_100: "ColumnStacked100", bar: "BarClustered",
  stacked_bar: "BarStacked", line: "Line", line_markers: "LineMarkers", stacked_line: "LineStacked", pie: "Pie",
  doughnut: "Doughnut", area: "Area", stacked_area: "AreaStacked", scatter: "XYScatter", scatter_lines: "XYScatterLines",
  radar: "Radar", bubble: "Bubble", waterfall: "Waterfall", histogram: "Histogram", funnel: "Funnel", treemap: "Treemap",
};
const NO_AXES: Record<string, boolean> = { pie: true, doughnut: true, treemap: true, funnel: true };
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
const SCRIPT: Record<string, Script> = { latin: "old", new_latin: "new", cyrillic: "cyr" };
const structured = (name: string) => name.replace(/([[\]#'])/g, "'$1");

function legendSettings(chart: Excel.Chart, legend: string) {
  if (legend === "none") chart.legend.visible = false;
  else {
    chart.legend.visible = true;
    chart.legend.position = (legend.charAt(0).toUpperCase() + legend.slice(1)) as Excel.ChartLegendPosition;
  }
}
function setCfStyle(format: Excel.ConditionalRangeFormat, style?: { fill?: string; font_color?: string; bold?: boolean }) {
  if (!style) return;
  if (style.fill) format.fill.color = style.fill;
  if (style.font_color) format.font.color = style.font_color;
  if (style.bold !== undefined) format.font.bold = style.bold;
}

export interface XlApplyOpts {
  /** The sheet that was active when the user asked: ranges without a sheet name are on it. */
  activeSheet?: string;
  images: Record<string, string>;
}

interface Resolved { range: Excel.Range; sheet: Excel.Worksheet; table?: Excel.Table }

/** One action in its own Excel.run, as in the main app. */
function runOne(a: ExcelAction, undo: UndoLog, opts: XlApplyOpts, done: (err: unknown, count?: number) => void) {
  let count: number | undefined;
  Excel.run((ctx) => {
    const wb = ctx.workbook;
    const reject = (err: unknown): P => ctx.sync().then(() => { throw err; });

    const sheetOf = (name: string | null | undefined): Excel.Worksheet => {
      if (name) return wb.worksheets.getItem(name);
      return opts.activeSheet ? wb.worksheets.getItem(opts.activeSheet) : wb.worksheets.getActiveWorksheet();
    };

    /** An address, a table, a table column or a defined name. */
    const resolve = (ref: string, then: (r: Resolved) => P): P => {
      const sp = splitRef(ref);
      const addr = sp[1];
      if (sp[0] !== null || isAddress(addr)) {
        const sheet = sheetOf(sp[0]);
        const range = sheet.getRange(addr.replace(/\$/g, ""));
        range.load("address");
        return ctx.sync().then(() => then({ range, sheet }), (err) => { throw fail("notFound", (err as Error).message); });
      }
      const tables = wb.tables;
      tables.load("items/name");
      const names = wb.names;
      names.load("items/name");
      return ctx.sync().then(() => {
        const find = <X extends { name: string }>(items: X[], n: string): X | null => {
          for (let i = 0; i < items.length; i++) if ((items[i] as X).name.toLowerCase() === n.toLowerCase()) return items[i] as X;
          return null;
        };
        const col = /^([^[\]]+)\[([^[\]]+)\]$/.exec(addr);
        if (col) {
          const table = find(tables.items, trim(col[1] as string));
          if (!table) throw fail("notFound");
          const cols = table.columns;
          cols.load("items/name");
          const whole = table.getRange();
          return ctx.sync().then(() => {
            const c = find(cols.items, trim(col[2] as string));
            if (!c) throw fail("notFound");
            return then({ range: c.getDataBodyRange(), sheet: whole.worksheet });
          });
        }
        const table = find(tables.items, addr);
        if (table) {
          const range = table.getRange();
          return then({ range, sheet: range.worksheet, table });
        }
        const name = find(names.items, addr);
        if (name && has("1.3")) {
          const range = name.getRange();
          range.load("address");
          return ctx.sync().then(() => then({ range, sheet: range.worksheet }));
        }
        throw fail("notFound");
      });
    };

    /** Whole rows or columns cut to the part of the sheet in use. */
    const clip = (r: Resolved, then: (range: Excel.Range) => P): P => {
      r.range.load("rowCount,columnCount");
      return ctx.sync().then(() => {
        if (r.range.rowCount * r.range.columnCount <= BIG_RANGE) return then(r.range);
        const used = r.sheet.getUsedRange();
        const part = r.range.getIntersection(used);
        part.load("address");
        return ctx.sync().then(() => then(part), () => then(r.range));
      });
    };

    /** A column of a range or table, by letter or header text → its offset from the first column. */
    const columnOffset = (range: Excel.Range, column: string, table: Excel.Table | undefined, then: (off: number) => P): P => {
      const header = table ? table.getHeaderRowRange() : range.getRow(0);
      header.load("values");
      range.load("columnIndex,columnCount");
      return ctx.sync().then(() => {
        const names = ((header.values[0] || []) as unknown[]).map((v) => trim(String(v)).toLowerCase());
        const byName = names.indexOf(trim(column).toLowerCase());
        if (table && byName >= 0) return then(byName);
        if (isColumnLetter(trim(column))) {
          const off = colIndex(trim(column)) - range.columnIndex;
          if (off >= 0 && off < range.columnCount) return then(off);
        }
        if (byName >= 0) return then(byName);
        throw fail("notFound", "column " + column);
      });
    };

    /** Save cells (contents and number formats) before they change. */
    const saveCells = (range: Excel.Range): P => {
      if (undo.broken) return ctx.sync();
      range.load("address,rowCount,columnCount");
      return ctx.sync().then(() => {
        const n = range.rowCount * range.columnCount;
        if (undo.cells + n > UNDO_CELLS) {
          undo.broken = true;
          return ctx.sync();
        }
        undo.cells += n;
        range.load("formulas,numberFormat,valueTypes");
        return ctx.sync().then(() => {
          const sp = splitRef(range.address);
          const formulas = range.formulas.map((row, i) => (row as unknown[]).map((f, j) =>
            typeof f === "string" && f.charAt(0) !== "=" && ((range.valueTypes[i] || []) as string[])[j] === "String" && needsApostrophe(f) ? "'" + f : f));
          undo.steps.push({ kind: "cells", sheet: sp[0] || "", address: sp[1], formulas, numberFormat: range.numberFormat });
        });
      });
    };
    /** Cell formatting can only be saved with ExcelApi 1.9: without it, a formatting change can't be undone. */
    const formatsChange = () => {
      if (!has("1.9")) undo.broken = true;
    };

    /** Write rows of formulas/values into a range of the same size. */
    const writeBlock = (dst: Excel.Range, rows: unknown[][], r1c1: boolean): P => {
      if (r1c1) dst.formulasR1C1 = rows;
      else dst.formulas = rows;
      return ctx.sync();
    };

    const run = (): P => {
      switch (a.tool) {
        case "write_cells":
          return resolve(a.range, (r) => {
            const values = rectangle(a.values);
            const target = r.range.getCell(0, 0).getResizedRange(values.length - 1, ((values[0] || []) as CellValue[]).length - 1);
            return saveCells(target).then(() => {
              target.formulas = values as unknown[][];
              let n = 0;
              for (let i = 0; i < values.length; i++) for (let j = 0; j < (values[i] as CellValue[]).length; j++) if ((values[i] as CellValue[])[j] !== null) n++;
              count = n;
              return ctx.sync();
            });
          });
        case "fill_formula":
          need("1.2");
          return resolve(a.range, (r) => clip(r, (range) => saveCells(range).then(() => {
            const first = range.getCell(0, 0);
            first.formulas = [[a.formula]];
            first.load("formulasR1C1");
            range.load("rowCount,columnCount");
            return ctx.sync().then(() => {
              const r1c1 = (first.formulasR1C1[0] || [])[0];
              if (range.rowCount * range.columnCount > 1) range.formulasR1C1 = fillArray(range.rowCount, range.columnCount, r1c1);
              count = range.rowCount * range.columnCount;
              return ctx.sync();
            });
          })));
        case "clear_range":
          return resolve(a.range, (r) => clip(r, (range) => saveCells(range).then(() => {
            if (a.what !== "contents") formatsChange();
            range.clear((a.what === "all" ? "All" : a.what === "contents" ? "Contents" : "Formats") as Excel.ClearApplyTo);
            return ctx.sync();
          })));
        case "insert_cells":
          need("1.2");
          return resolve(a.range, (r) => {
            const sp = splitRef(r.range.address);
            r.range.insert((a.shift === "down" ? "Down" : "Right") as Excel.InsertShiftDirection);
            return ctx.sync().then(() => {
              undo.steps.push({ kind: "deleteCells", sheet: sp[0] || "", address: sp[1], shift: a.shift === "down" ? "up" : "left" });
            });
          });
        case "delete_cells":
          need("1.2");
          return resolve(a.range, (r) => {
            // Formulas that pointed into the deleted cells break: putting them back can't mend that.
            undo.broken = true;
            r.range.delete((a.shift === "up" ? "Up" : "Left") as Excel.DeleteShiftDirection);
            return ctx.sync();
          });
        case "copy_range":
          return resolve(a.source, (s) => clip(s, (src) => resolve(a.destination, (d) => {
            src.load("rowCount,columnCount,formulasR1C1,values,numberFormat");
            return ctx.sync().then(() => {
              const tr = !!a.transpose;
              const rows = tr ? src.columnCount : src.rowCount;
              const cols = tr ? src.rowCount : src.columnCount;
              const dst = d.range.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
              return saveCells(dst).then(() => {
                const paste = a.paste || "all";
                if (has("1.9")) {
                  if (paste !== "values") formatsChange();
                  dst.copyFrom(src, ({ all: "All", values: "Values", formulas: "Formulas", formats: "Formats" } as Record<string, string>)[paste] as Excel.RangeCopyType, false, tr);
                  return ctx.sync();
                }
                // Without copyFrom: contents and number formats from the cells' own data.
                if (paste === "formats") throw fail("unsupported");
                const t2 = (m: unknown[][]) => {
                  if (!tr) return m;
                  const out: unknown[][] = [];
                  for (let r = 0; r < rows; r++) {
                    const row: unknown[] = [];
                    for (let c = 0; c < cols; c++) row.push((m[c] as unknown[])[r]);
                    out.push(row);
                  }
                  return out;
                };
                if (paste === "values" || tr) dst.values = t2(src.values);
                else dst.formulasR1C1 = src.formulasR1C1;
                if (paste === "all") dst.numberFormat = t2(src.numberFormat);
                return ctx.sync();
              });
            });
          })));
        case "move_range":
          // Without Range.moveTo (ExcelApi 1.11): contents and number formats move; it can't be taken back.
          return resolve(a.source, (s) => resolve(a.destination, (d) => {
            undo.broken = true;
            if (has("1.11")) {
              s.range.moveTo(d.range.getCell(0, 0));
              return ctx.sync();
            }
            s.range.load("rowCount,columnCount,formulas,numberFormat");
            return ctx.sync().then(() => {
              const dst = d.range.getCell(0, 0).getResizedRange(s.range.rowCount - 1, s.range.columnCount - 1);
              const formulas = s.range.formulas;
              const nf = s.range.numberFormat;
              s.range.clear("Contents" as Excel.ClearApplyTo);
              dst.formulas = formulas;
              dst.numberFormat = nf;
              return ctx.sync();
            });
          }));
        case "autofill":
          return resolve(a.source, (s) => resolve(a.destination, (d) => saveCells(d.range).then(() => {
            const kind = a.kind || "default";
            if (has("1.9")) {
              s.range.autoFill(d.range, ({ default: "FillDefault", copy: "FillCopy", series: "FillSeries", formats: "FillFormats", values: "FillValues" } as Record<string, string>)[kind] as Excel.AutoFillType);
              return ctx.sync();
            }
            if (kind === "series" || kind === "formats") throw fail("unsupported");
            // The source's formulas repeated over the destination (relative references move along).
            s.range.load("rowCount,columnCount,formulasR1C1,values");
            d.range.load("rowCount,columnCount");
            return ctx.sync().then(() => {
              const src = kind === "values" ? s.range.values : s.range.formulasR1C1;
              const out: unknown[][] = [];
              for (let r = 0; r < d.range.rowCount; r++) {
                const row: unknown[] = [];
                for (let c = 0; c < d.range.columnCount; c++) row.push((src[r % s.range.rowCount] as unknown[])[c % s.range.columnCount]);
                out.push(row);
              }
              return writeBlock(d.range, out, kind !== "values");
            });
          })));
        case "sort_range":
          need("1.2");
          return resolve(a.range, (r) => {
            const go = (range: Excel.Range): P => saveCells(range).then(() => {
              const fields: Excel.SortField[] = [];
              const next = (i: number): P => {
                if (i >= a.by.length) {
                  if (r.table) r.table.sort.apply(fields, !!a.match_case);
                  else range.sort.apply(fields, !!a.match_case, a.has_headers === undefined ? true : a.has_headers);
                  return ctx.sync();
                }
                const k = a.by[i] as { column: string; ascending?: boolean };
                return columnOffset(range, k.column, r.table, (off) => {
                  fields.push({ key: off, ascending: k.ascending === undefined ? true : k.ascending });
                  return next(i + 1);
                });
              };
              return next(0);
            });
            return r.table ? go(r.range) : clip(r, go);
          });
        case "filter_range":
          return resolve(a.range, (r) => {
            undo.broken = true;
            if (!r.table) need("1.9");
            if (a.clear) {
              if (r.table) r.table.clearFilters();
              else r.sheet.autoFilter.remove();
              return ctx.sync();
            }
            let criteria: Excel.FilterCriteria;
            if (a.values) criteria = { filterOn: "Values" as Excel.FilterOn, values: a.values };
            else if (a.top) {
              criteria = {
                filterOn: (a.top.bottom ? (a.top.percent ? "BottomPercent" : "BottomItems") : (a.top.percent ? "TopPercent" : "TopItems")) as Excel.FilterOn,
                criterion1: String(a.top.count),
              };
            } else {
              const c = a.condition as { operator: string; value: string | number };
              const v = String(c.value);
              const criterion1 = c.operator === "contains" ? "*" + v + "*" : c.operator === "begins_with" ? v + "*" : c.operator === "ends_with" ? "*" + v : c.operator + v;
              criteria = { filterOn: "Custom" as Excel.FilterOn, criterion1 };
            }
            return columnOffset(r.range, a.column || "", r.table, (off) => {
              if (r.table) r.table.columns.getItemAt(off).filter.apply(criteria);
              else r.sheet.autoFilter.apply(r.range, off, criteria);
              return ctx.sync();
            });
          });
        case "remove_duplicates":
          return resolve(a.range, (r) => {
            const go = (range: Excel.Range): P => saveCells(range).then(() => {
              range.load("columnCount,rowCount,formulas,values");
              return ctx.sync().then(() => {
                const keys: number[] = [];
                const pick = (i: number): P => {
                  const cols = a.columns || [];
                  if (i < cols.length) return columnOffset(range, cols[i] as string, r.table, (off) => {
                    keys.push(off);
                    return pick(i + 1);
                  });
                  if (!cols.length) for (let c = 0; c < range.columnCount; c++) keys.push(c);
                  if (has("1.9")) {
                    const res = range.removeDuplicates(keys, r.table ? true : a.has_headers === undefined ? true : a.has_headers);
                    res.load("removed");
                    return ctx.sync().then(() => {
                      count = res.removed;
                    });
                  }
                  // Without removeDuplicates: the first of each row kept, the rest moved up, the end cleared.
                  const head = r.table || a.has_headers !== false ? 1 : 0;
                  const seen: Record<string, boolean> = {};
                  const kept: unknown[][] = [];
                  for (let x = 0; x < range.rowCount; x++) {
                    const row = range.formulas[x] as unknown[];
                    if (x < head) {
                      kept.push(row);
                      continue;
                    }
                    const vals = range.values[x] as unknown[];
                    const key = keys.map((k) => String(vals[k]).toLowerCase()).join("\u0001");
                    if (seen[key]) continue;
                    seen[key] = true;
                    kept.push(row);
                  }
                  count = range.rowCount - kept.length;
                  if (!count) return ctx.sync();
                  while (kept.length < range.rowCount) kept.push(fillArray(1, range.columnCount, "")[0] as unknown[]);
                  range.formulas = kept;
                  return ctx.sync();
                };
                return pick(0);
              });
            });
            return r.table ? go(r.range) : clip(r, go);
          });
        case "find_replace": {
          const sheets = wb.worksheets;
          sheets.load("items/name");
          return ctx.sync().then(() => {
            const targets = a.sheet ? [wb.worksheets.getItem(a.sheet)] : sheets.items;
            let total = 0;
            const flags = a.match_case ? "g" : "gi";
            const pattern = new RegExp(a.find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), flags);
            const one = (i: number): P => {
              if (i >= targets.length) {
                count = total;
                return ctx.sync();
              }
              const ws = targets[i] as Excel.Worksheet;
              const used = ws.getUsedRange(true);
              used.load("address");
              return ctx.sync().then(() => saveCells(used).then(() => {
                if (has("1.9")) {
                  // Worksheet.replaceAll (ExcelApi 1.9), not String's: written so the build's IE11 check tells them apart.
                  const n = ws["replaceAll"](a.find, a.replace, { completeMatch: !!a.whole_cell, matchCase: !!a.match_case });
                  return ctx.sync().then(() => {
                    total += n.value;
                  });
                }
                used.load("formulas");
                return ctx.sync().then(() => {
                  let changed = 0;
                  const next = used.formulas.map((row) => (row as unknown[]).map((v) => {
                    if (typeof v !== "string" || !v) return v;
                    let out: string;
                    if (a.whole_cell) out = (a.match_case ? v === a.find : v.toLowerCase() === a.find.toLowerCase()) ? a.replace : v;
                    else out = v.replace(pattern, () => a.replace);
                    if (out !== v) changed++;
                    return out;
                  }));
                  total += changed;
                  if (changed) used.formulas = next;
                  return ctx.sync();
                });
              }), () => undefined).then(() => one(i + 1));
            };
            return one(0);
          });
        }
        case "transliterate":
          return resolve(a.range, (r) => clip(r, (range) => {
            range.load("formulas");
            return ctx.sync().then(() => {
              const to = SCRIPT[a.to] as Script;
              let changed = 0;
              const next = range.formulas.map((row) => (row as unknown[]).map((v) => {
                if (typeof v !== "string" || !v || v.charAt(0) === "=") return null;
                const out = convert(v, detectScript(v), to);
                if (out === v) return null;
                changed++;
                return out;
              }));
              count = changed;
              if (!changed) return ctx.sync();
              return saveCells(range).then(() => {
                range.formulas = next as unknown[][];
                return ctx.sync();
              });
            });
          }));
        case "format_cells":
          if (a.indent !== undefined) need("1.9");
          if (a.rotation !== undefined) need("1.7");
          return resolve(a.range, (r) => clip(r, (range) => saveCells(range).then(() => {
            if (a.font || a.fill || a.align || a.valign || a.wrap !== undefined || a.indent !== undefined || a.rotation !== undefined) formatsChange();
            const f = range.format;
            const rest = (): P => {
              if (a.font) {
                const ft = f.font;
                if (a.font.name) ft.name = a.font.name;
                if (a.font.size) ft.size = a.font.size;
                if (a.font.bold !== undefined) ft.bold = a.font.bold;
                if (a.font.italic !== undefined) ft.italic = a.font.italic;
                if (a.font.underline !== undefined) ft.underline = (a.font.underline ? "Single" : "None") as Excel.RangeUnderlineStyle;
                if (a.font.strike !== undefined && has("1.9")) ft.strikethrough = a.font.strike;
                if (a.font.color) ft.color = a.font.color;
              }
              if (a.fill === "none") f.fill.clear();
              else if (a.fill) f.fill.color = a.fill;
              if (a.align) {
                f.horizontalAlignment = ({ general: "General", left: "Left", center: "Center", right: "Right", justify: "Justify", center_across: "CenterAcrossSelection" } as Record<string, string>)[a.align] as Excel.HorizontalAlignment;
              }
              if (a.valign) f.verticalAlignment = ({ top: "Top", middle: "Center", bottom: "Bottom" } as Record<string, string>)[a.valign] as Excel.VerticalAlignment;
              if (a.wrap !== undefined) f.wrapText = a.wrap;
              if (a.indent !== undefined) f.indentLevel = a.indent;
              if (a.rotation !== undefined) f.textOrientation = a.rotation;
              return ctx.sync();
            };
            if (!a.number_format) return rest();
            range.load("rowCount,columnCount");
            return ctx.sync().then(() => {
              range.numberFormat = fillArray(range.rowCount, range.columnCount, a.number_format as string);
              return rest();
            });
          })));
        case "set_borders":
          return resolve(a.range, (r) => clip(r, (range) => {
            formatsChange();
            range.load("rowCount,columnCount");
            return ctx.sync().then(() => {
              const edges = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
              const inside: string[] = [];
              if (range.columnCount > 1) inside.push("InsideVertical");
              if (range.rowCount > 1) inside.push("InsideHorizontal");
              const which = ({
                all: edges.concat(inside), none: edges.concat(inside), outline: edges, inside,
                inside_horizontal: range.rowCount > 1 ? ["InsideHorizontal"] : [], inside_vertical: range.columnCount > 1 ? ["InsideVertical"] : [],
                top: ["EdgeTop"], bottom: ["EdgeBottom"], left: ["EdgeLeft"], right: ["EdgeRight"],
              } as Record<string, string[]>)[a.where] || [];
              const sw = ({
                thin: ["Continuous", "Thin"], medium: ["Continuous", "Medium"], thick: ["Continuous", "Thick"],
                double: ["Double", "Thick"], dashed: ["Dash", "Thin"], dotted: ["Dot", "Thin"],
              } as Record<string, string[]>)[a.style || "thin"] as string[];
              for (let i = 0; i < which.length; i++) {
                const b = range.format.borders.getItem(which[i] as Excel.BorderIndex);
                if (a.where === "none") b.style = "None" as Excel.BorderLineStyle;
                else {
                  b.style = sw[0] as Excel.BorderLineStyle;
                  b.weight = sw[1] as Excel.BorderWeight;
                  b.color = a.color || "#000000";
                }
              }
              return ctx.sync();
            });
          }));
        case "merge_cells":
          need("1.2");
          return resolve(a.range, (r) => {
            undo.broken = true;
            if (a.action === "unmerge") r.range.unmerge();
            else r.range.merge(a.action === "merge_across");
            if (a.center && a.action !== "unmerge") {
              r.range.format.horizontalAlignment = "Center" as Excel.HorizontalAlignment;
              r.range.format.verticalAlignment = "Center" as Excel.VerticalAlignment;
            }
            return ctx.sync();
          });
        case "rows_columns":
          need("1.2");
          return resolve(a.range, (r) => {
            undo.broken = true;
            const range = r.range;
            range.load("address");
            return ctx.sync().then(() => {
              const entireCol = /^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$/.test(splitRef(range.address)[1]);
              const entireRow = /^\$?\d+:\$?\d+$/.test(splitRef(range.address)[1]);
              if (a.column_width !== undefined) range.format.columnWidth = a.column_width === 0 ? 0 : a.column_width * 5.25 + 3.75;
              if (a.row_height !== undefined) range.format.rowHeight = a.row_height;
              if (a.autofit === "columns" || a.autofit === "both") range.format.autofitColumns();
              if (a.autofit === "rows" || a.autofit === "both") range.format.autofitRows();
              if (a.hidden !== undefined) {
                if (entireCol) range.columnHidden = a.hidden;
                else if (entireRow) range.rowHidden = a.hidden;
                else range.rowHidden = a.hidden;
              }
              return ctx.sync();
            });
          });
        case "conditional_format":
          need("1.6");
          return resolve(a.range, (r) => clip(r, (range) => {
            const cfs = range.conditionalFormats;
            let added: Excel.ConditionalFormat | null = null;
            const add = (type: string) => (added = cfs.add(type as Excel.ConditionalFormatType));
            switch (a.type) {
              case "clear":
                undo.broken = true;
                cfs.clearAll();
                break;
              case "color_scale": {
                const c = a.colors || ["#F8696B", "#FFEB84", "#63BE7B"];
                const crit: Excel.ConditionalColorScaleCriteria = {
                  minimum: { type: "LowestValue", color: c[0] } as Excel.ConditionalColorScaleCriterion,
                  maximum: { type: "HighestValue", color: c[c.length - 1] } as Excel.ConditionalColorScaleCriterion,
                };
                if (c.length === 3) crit.midpoint = { formula: "50", type: "Percentile", color: c[1] } as Excel.ConditionalColorScaleCriterion;
                add("ColorScale").colorScale.criteria = crit;
                break;
              }
              case "data_bar":
                add("DataBar").dataBar.positiveFormat.fillColor = a.color || "#638EC6";
                break;
              case "icon_set":
                add("IconSet").iconSet.style = (ICONS[a.icons || "three_traffic_lights"] || "ThreeTrafficLights1") as Excel.IconSet;
                break;
              case "cell_value": {
                const cv = add("CellValue").cellValue;
                setCfStyle(cv.format, a.style);
                const rule: Excel.ConditionalCellValueRule = { formula1: ruleFormula(a.value) as string, operator: OPERATOR[a.operator as string] as Excel.ConditionalCellValueOperator };
                if (a.value2 !== undefined) rule.formula2 = ruleFormula(a.value2);
                cv.rule = rule;
                break;
              }
              case "text_contains": {
                const tc = add("ContainsText").textComparison;
                setCfStyle(tc.format, a.style);
                tc.rule = { operator: "Contains" as Excel.ConditionalTextOperator, text: a.text as string };
                break;
              }
              case "top_bottom": {
                const tb = add("TopBottom").topBottom;
                setCfStyle(tb.format, a.style);
                tb.rule = { rank: a.rank as number, type: (a.bottom ? (a.percent ? "BottomPercent" : "BottomItems") : (a.percent ? "TopPercent" : "TopItems")) as Excel.ConditionalTopBottomCriterionType };
                break;
              }
              case "formula": {
                const cu = add("Custom").custom;
                setCfStyle(cu.format, a.style);
                cu.rule.formula = a.formula as string;
                break;
              }
              default: {
                const p = add("PresetCriteria").preset;
                setCfStyle(p.format, a.style);
                p.rule = { criterion: ({ above_average: "AboveAverage", below_average: "BelowAverage", duplicates: "DuplicateValues", unique: "UniqueValues", blanks: "Blanks" } as Record<string, string>)[a.type] as Excel.ConditionalFormatPresetCriterion };
              }
            }
            const rule = added as Excel.ConditionalFormat | null;
            if (rule) rule.load("id");
            range.load("address");
            return ctx.sync().then(() => {
              if (rule) {
                const sp = splitRef(range.address);
                undo.steps.push({ kind: "deleteCf", sheet: sp[0] || "", address: sp[1], id: rule.id });
              }
            });
          }));
        case "data_validation":
          need("1.8");
          return resolve(a.range, (r) => clip(r, (range) => {
            undo.broken = true;
            const dv = range.dataValidation;
            dv.clear();
            const finish = (): P => {
              dv.ignoreBlanks = a.allow_blank === undefined ? true : a.allow_blank;
              if (a.input_message) dv.prompt = { showPrompt: true, title: "", message: a.input_message };
              if (a.error_message) dv.errorAlert = { showAlert: true, style: "Stop" as Excel.DataValidationAlertStyle, title: "", message: a.error_message };
              return ctx.sync();
            };
            if (a.type === "clear") return ctx.sync();
            const basic = (): Excel.BasicDataValidation => {
              const b: Excel.BasicDataValidation = { formula1: ruleFormula(a.min) as string, operator: OPERATOR[a.operator || "between"] as Excel.DataValidationOperator };
              if (a.max !== undefined) b.formula2 = ruleFormula(a.max);
              return b;
            };
            if (a.type === "list") {
              if (a.source) {
                return resolve(a.source, (s) => {
                  dv.rule = { list: { inCellDropDown: true, source: "=" + s.range.address } };
                  return finish();
                });
              }
              dv.rule = { list: { inCellDropDown: true, source: (a.list || []).join(",") } };
            } else if (a.type === "custom") dv.rule = { custom: { formula: a.formula as string } };
            else if (a.type === "whole_number") dv.rule = { wholeNumber: basic() };
            else if (a.type === "decimal") dv.rule = { decimal: basic() };
            else if (a.type === "date") dv.rule = { date: basic() as Excel.DateTimeDataValidation };
            else dv.rule = { textLength: basic() };
            return finish();
          }));
        case "freeze_panes": {
          need("1.7");
          const ws = sheetOf(a.sheet);
          const fp = ws.freezePanes;
          const was = fp.getLocationOrNullObject();
          was.load("address");
          ws.load("name");
          return ctx.sync().then(() => {
            undo.steps.push({ kind: "freeze", sheet: ws.name, address: was.isNullObject ? null : splitRef(was.address)[1] });
            fp.unfreeze();
            if (a.rows && a.columns) fp.freezeAt(ws.getRange(block(0, 0, a.rows, a.columns)));
            else if (a.rows) fp.freezeRows(a.rows);
            else if (a.columns) fp.freezeColumns(a.columns);
            return ctx.sync();
          });
        }
        case "create_table":
          return resolve(a.range, (r) => clip(r, (range) => saveCells(range).then(() => {
            range.load("address");
            return ctx.sync().then(() => {
              const table = r.sheet.tables.add(range.address, a.has_headers);
              if (a.name) table.name = a.name;
              if (a.style) table.style = a.style;
              table.load("name");
              return ctx.sync().then(() => {
                if (has("1.2")) undo.steps.push({ kind: "unTable", name: table.name });
                else undo.broken = true;
                if (!has("1.9")) undo.broken = true;
              });
            });
          })));
        case "edit_table": {
          undo.broken = true;
          const tables = wb.tables;
          tables.load("items/name");
          return ctx.sync().then(() => {
            let table: Excel.Table | null = null;
            for (let i = 0; i < tables.items.length; i++) if ((tables.items[i] as Excel.Table).name.toLowerCase() === a.table.toLowerCase()) table = tables.items[i] as Excel.Table;
            if (!table) throw fail("notFound");
            const tb = table;
            if (a.style) tb.style = a.style;
            if (a.banded_rows !== undefined) tb.showBandedRows = a.banded_rows;
            if (a.banded_columns !== undefined) tb.showBandedColumns = a.banded_columns;
            if (a.first_column !== undefined) tb.highlightFirstColumn = a.first_column;
            if (a.last_column !== undefined) tb.highlightLastColumn = a.last_column;
            if (a.filter_buttons !== undefined) {
              need("1.3");
              tb.showFilterButton = a.filter_buttons;
            }
            let chain: P = ctx.sync();
            if (a.add_rows) {
              chain = chain.then(() => {
                const cols = tb.columns;
                cols.load("count");
                return ctx.sync().then(() => {
                  const rows = rectangle(a.add_rows as CellValue[][]).map((row) => {
                    const out: unknown[] = [];
                    for (let c = 0; c < cols.count; c++) out.push(row[c] === undefined || row[c] === null ? "" : row[c]);
                    return out;
                  });
                  tb.rows.add(undefined, rows as Array<Array<string | number | boolean>>);
                  return ctx.sync();
                });
              });
            }
            if (a.add_column) {
              const ac = a.add_column;
              chain = chain.then(() => {
                const col = tb.columns.add(undefined, undefined, ac.name);
                const body = col.getDataBodyRange();
                body.load("rowCount");
                return ctx.sync().then(() => {
                  if (ac.formula) body.formulas = fillArray(body.rowCount, 1, ac.formula);
                  else if (ac.values) {
                    const vals: unknown[][] = [];
                    for (let i = 0; i < body.rowCount; i++) vals.push([ac.values[i] === undefined ? null : ac.values[i]]);
                    body.formulas = vals;
                  }
                  return ctx.sync();
                });
              });
            }
            if (a.show_totals !== undefined || a.totals) chain = chain.then(() => {
              tb.showTotals = a.show_totals === undefined ? true : a.show_totals;
              return ctx.sync();
            });
            if (a.totals) {
              const totals = a.totals;
              chain = chain.then(() => {
                const cols = tb.columns;
                cols.load("items/name");
                tb.load("name");
                return ctx.sync().then(() => {
                  for (let i = 0; i < totals.length; i++) {
                    const tt = totals[i] as { column: string; function: string };
                    let col: Excel.TableColumn | null = null;
                    for (let k = 0; k < cols.items.length; k++) if ((cols.items[k] as Excel.TableColumn).name.toLowerCase() === tt.column.toLowerCase()) col = cols.items[k] as Excel.TableColumn;
                    if (!col) throw fail("notFound", "column " + tt.column);
                    const code = SUBTOTAL[tt.function];
                    col.getTotalRowRange().formulas = [[code ? "=SUBTOTAL(" + code + "," + tb.name + "[" + structured(col.name) + "])" : ""]];
                  }
                  return ctx.sync();
                });
              });
            }
            return chain.then(() => {
              if (a.rename) tb.name = a.rename;
              if (a.convert_to_range) {
                need("1.2");
                tb.convertToRange();
              }
              return ctx.sync();
            });
          });
        }
        case "create_chart":
          return resolve(a.source, (src) => {
            const go = (range: Excel.Range): P => {
              const ws = a.sheet ? wb.worksheets.getItem(a.sheet) : src.sheet;
              const chart = ws.charts.add((CHART_TYPE[a.type] || "ColumnClustered") as Excel.ChartType, range,
                ({ auto: "Auto", rows: "Rows", columns: "Columns" } as Record<string, string>)[a.series_by || "auto"] as Excel.ChartSeriesBy);
              if (a.name) chart.name = a.name;
              if (a.title !== undefined) {
                chart.title.text = a.title;
                chart.title.visible = a.title !== "";
              }
              if (a.legend) legendSettings(chart, a.legend);
              if (a.data_labels !== undefined) chart.dataLabels.showValue = a.data_labels;
              if (!NO_AXES[a.type]) {
                if (a.x_title) {
                  chart.axes.categoryAxis.title.text = a.x_title;
                  chart.axes.categoryAxis.title.visible = true;
                }
                if (a.y_title) {
                  chart.axes.valueAxis.title.text = a.y_title;
                  chart.axes.valueAxis.title.visible = true;
                }
              }
              chart.width = (a.width_cm || 15) * PT_PER_CM;
              chart.height = (a.height_cm || 7.5) * PT_PER_CM;
              const finish = (): P => {
                chart.load("name");
                ws.load("name");
                return ctx.sync().then(() => {
                  undo.steps.push({ kind: "deleteChart", sheet: ws.name, name: chart.name });
                });
              };
              if (a.position) {
                const pos = a.sheet && splitRef(a.position)[0] === null ? "'" + a.sheet.replace(/'/g, "''") + "'!" + a.position : a.position;
                return resolve(pos, (p) => {
                  chart.setPosition(p.range.getCell(0, 0));
                  return finish();
                });
              }
              range.load("rowIndex,columnIndex,columnCount");
              ws.load("name");
              src.sheet.load("name");
              return ctx.sync().then(() => {
                chart.setPosition(ws.name === src.sheet.name ? ws.getCell(range.rowIndex, range.columnIndex + range.columnCount + 1) : ws.getRange("B2"));
                return finish();
              });
            };
            return src.table ? go(src.range) : clip(src, go);
          });
        case "edit_chart": {
          need("1.7");
          undo.broken = true;
          const sheets = wb.worksheets;
          sheets.load("items/name");
          return ctx.sync().then(() => {
            const order = a.sheet ? [wb.worksheets.getItem(a.sheet)] : [sheetOf(null)].concat(sheets.items);
            const lists: Excel.ChartCollection[] = [];
            for (let i = 0; i < order.length; i++) {
              const cc = (order[i] as Excel.Worksheet).charts;
              cc.load("items/name");
              lists.push(cc);
            }
            return ctx.sync().then(() => {
              let chart: Excel.Chart | null = null;
              for (let i = 0; i < lists.length && !chart; i++) {
                const items = (lists[i] as Excel.ChartCollection).items;
                for (let k = 0; k < items.length; k++) if ((items[k] as Excel.Chart).name === a.chart) chart = items[k] as Excel.Chart;
              }
              if (!chart) throw fail("notFound");
              const ch = chart;
              if (a.delete) {
                ch.delete();
                return ctx.sync();
              }
              if (a.type) ch.chartType = CHART_TYPE[a.type] as Excel.ChartType;
              if (a.title !== undefined) {
                ch.title.text = a.title;
                ch.title.visible = a.title !== "";
              }
              if (a.legend) legendSettings(ch, a.legend);
              if (a.data_labels !== undefined) ch.dataLabels.showValue = a.data_labels;
              if (a.x_title !== undefined) {
                ch.axes.categoryAxis.title.text = a.x_title;
                ch.axes.categoryAxis.title.visible = a.x_title !== "";
              }
              if (a.y_title !== undefined) {
                ch.axes.valueAxis.title.text = a.y_title;
                ch.axes.valueAxis.title.visible = a.y_title !== "";
              }
              let chain: P = ctx.sync();
              if (a.source) chain = chain.then(() => resolve(a.source as string, (s) => {
                ch.setData(s.range, "Auto" as Excel.ChartSeriesBy);
                return ctx.sync();
              }));
              if (a.colors) {
                const colors = a.colors;
                chain = chain.then(() => {
                  const series = ch.series;
                  series.load("count");
                  return ctx.sync().then(() => {
                    for (let i = 0; i < colors.length && i < series.count; i++) series.getItemAt(i).format.fill.setSolidColor(colors[i] as string);
                    return ctx.sync();
                  });
                });
              }
              return chain;
            });
          });
        }
        case "create_pivot":
          need("1.8");
          return resolve(a.source, (src) => {
            const build = (dest: Excel.Range, ws: Excel.Worksheet, source: Excel.Range | Excel.Table): P => {
              const name = a.name || "Svodka" + (new Date().getTime() % 100000);
              const pivot = ws.pivotTables.add(name, source, dest);
              const field = (f: string) => pivot.hierarchies.getItem(f);
              const list = (xs: string[] | undefined, to: Excel.RowColumnPivotHierarchyCollection | Excel.FilterPivotHierarchyCollection) => {
                for (let i = 0; i < (xs || []).length; i++) (to as Excel.RowColumnPivotHierarchyCollection).add(field((xs as string[])[i] as string));
              };
              list(a.rows, pivot.rowHierarchies);
              list(a.columns, pivot.columnHierarchies);
              list(a.filters, pivot.filterHierarchies);
              for (let i = 0; i < a.values.length; i++) {
                const v = a.values[i] as { field: string; summarize?: string; number_format?: string };
                const dh = pivot.dataHierarchies.add(field(v.field));
                dh.summarizeBy = (SUMMARIZE[v.summarize || "sum"] || "Sum") as Excel.AggregationFunction;
                if (v.number_format) dh.numberFormat = v.number_format;
              }
              return ctx.sync().then(() => {
                if (a.new_sheet) {
                  ws.activate();
                  undo.steps.push({ kind: "deleteSheet", name: a.new_sheet });
                } else undo.broken = true;
                return ctx.sync();
              });
            };
            const go = (source: Excel.Range | Excel.Table): P => {
              if (a.new_sheet) {
                const ws = wb.worksheets.add(a.new_sheet);
                return build(ws.getRange("A3"), ws, source);
              }
              return resolve(a.destination as string, (d) => build(d.range.getCell(0, 0), d.sheet, source));
            };
            return src.table ? go(src.table) : clip(src, (range) => go(range));
          });
        case "manage_sheet": {
          const sheets = wb.worksheets;
          if (a.action === "add") {
            const ws = sheets.add(a.sheet);
            if (a.position !== undefined) ws.position = a.position;
            if (a.color && a.color !== "none" && has("1.7")) ws.tabColor = a.color;
            return ctx.sync().then(() => {
              undo.steps.push({ kind: "deleteSheet", name: a.sheet });
            });
          }
          sheets.load("items/name");
          return ctx.sync().then(() => {
            let ws: Excel.Worksheet | null = null;
            for (let i = 0; i < sheets.items.length; i++) if ((sheets.items[i] as Excel.Worksheet).name.toLowerCase() === a.sheet.toLowerCase()) ws = sheets.items[i] as Excel.Worksheet;
            if (!ws) throw fail("notFound");
            const w = ws;
            w.load(has("1.7") ? "name,visibility,position,tabColor" : "name,visibility,position");
            return ctx.sync().then(() => {
              switch (a.action) {
                case "rename":
                  w.name = a.new_name as string;
                  undo.steps.push({ kind: "renameSheet", from: a.new_name as string, to: w.name });
                  break;
                case "delete":
                  undo.broken = true;
                  w.delete();
                  break;
                case "copy": {
                  need("1.7");
                  const copy = w.copy("End" as Excel.WorksheetPositionType);
                  if (a.new_name) copy.name = a.new_name;
                  copy.load("name");
                  return ctx.sync().then(() => {
                    undo.steps.push({ kind: "deleteSheet", name: copy.name });
                  });
                }
                case "hide":
                case "unhide":
                  undo.steps.push({ kind: "sheetState", name: w.name, visibility: w.visibility });
                  w.visibility = (a.action === "hide" ? "Hidden" : "Visible") as Excel.SheetVisibility;
                  break;
                case "activate":
                  w.activate();
                  break;
                case "tab_color":
                  need("1.7");
                  undo.steps.push({ kind: "sheetState", name: w.name, tabColor: w.tabColor });
                  w.tabColor = a.color === "none" ? "" : a.color as string;
                  break;
                case "move":
                  undo.steps.push({ kind: "sheetState", name: w.name, position: w.position });
                  w.position = a.position as number;
                  break;
              }
              return ctx.sync();
            });
          });
        }
        case "define_name": {
          need("1.4");
          const names = wb.names;
          const n = names.getItemOrNullObject(a.name);
          return ctx.sync().then(() => {
            if (a.delete) {
              if (n.isNullObject) throw fail("notFound");
              undo.broken = true;
              n.delete();
              return ctx.sync();
            }
            const ref = trim(a.refers_to as string);
            const formula = ref.charAt(0) === "=" ? ref : "=" + ref;
            if (n.isNullObject) {
              names.add(a.name, formula, a.comment);
              return ctx.sync().then(() => {
                undo.steps.push({ kind: "deleteName", name: a.name });
              });
            }
            need("1.7");
            undo.broken = true;
            n.formula = formula;
            if (a.comment !== undefined) n.comment = a.comment;
            return ctx.sync();
          });
        }
        case "set_hyperlink":
          need("1.7");
          return resolve(a.cell, (r) => {
            undo.broken = true;
            const cell = r.range.getCell(0, 0);
            const link: Excel.RangeHyperlink = a.url ? { address: a.url } : { documentReference: a.place };
            if (a.text) link.textToDisplay = a.text;
            if (a.tooltip) link.screenTip = a.tooltip;
            cell.hyperlink = link;
            return ctx.sync();
          });
        case "protect_sheet": {
          need("1.2");
          undo.broken = true;
          const p = sheetOf(a.sheet).protection;
          if (a.protect) {
            p.protect({
              allowFormatCells: a.allow_formatting, allowFormatColumns: a.allow_formatting, allowFormatRows: a.allow_formatting,
              allowSort: a.allow_sorting, allowAutoFilter: a.allow_filtering, allowInsertRows: a.allow_insert_rows, allowDeleteRows: a.allow_delete_rows,
            }, a.password || undefined);
          } else {
            need("1.7");
            p.unprotect(a.password || undefined);
          }
          return ctx.sync();
        }
        case "sheet_view": {
          need("1.8");
          const ws = sheetOf(a.sheet);
          ws.load("name,showGridlines");
          return ctx.sync().then(() => {
            undo.steps.push({ kind: "sheetState", name: ws.name, gridlines: ws.showGridlines });
            if (a.gridlines !== undefined) ws.showGridlines = a.gridlines;
            if (a.headings !== undefined) ws.showHeadings = a.headings;
            return ctx.sync();
          });
        }
        case "select_range":
          return resolve(a.range, (r) => {
            r.sheet.activate();
            r.range.select();
            return ctx.sync();
          });
        // Comments (1.10), pictures (1.9), grouping (1.10) and page setup (1.9): not in Excel 2016/2019.
        default:
          throw fail("unsupported");
      }
    };
    let p: P;
    try {
      p = run();
    } catch (e) {
      p = reject(e);
    }
    return p;
  }).then(() => done(null, count), (err) => done(err));
}

function failureOf(err: unknown): ExcelActionResult {
  const f = err as Failure | null;
  if (f && f.xlCode) return f.detail ? { ok: false, error: f.xlCode, detail: f.detail } : { ok: false, error: f.xlCode };
  const e = (err || {}) as { code?: string; message?: string };
  const code = e.code || "";
  const error: ExcelActionError = code === "ItemNotFound" || code === "InvalidReference" ? "notFound"
    : code === "ApiNotFound" || code === "UnsupportedOperation" || code === "NotImplemented" ? "unsupported" : "failed";
  return e.message ? { ok: false, error, detail: String(e.message).slice(0, 300) } : { ok: false, error };
}

/** The sheets an answer would delete: such answers wait for the user to confirm (no undo). */
export function sheetsDeleted(actions: ExcelAction[]): string[] {
  const out: string[] = [];
  for (let i = 0; i < actions.length; i++) {
    const a = actions[i] as ExcelAction;
    if (a.tool === "manage_sheet" && a.action === "delete") out.push(a.sheet);
  }
  return out;
}

/** Run an answer's actions one after another; undo is null when some change can't be taken back. */
export function applyXlActions(actions: ExcelAction[], opts: XlApplyOpts, done: (results: ExcelActionResult[], undo: UndoStep[] | null) => void) {
  const undo = new UndoLog();
  const results: ExcelActionResult[] = [];
  const next = (i: number) => {
    if (i >= actions.length) {
      let changed = false;
      for (let k = 0; k < results.length; k++) if ((results[k] as ExcelActionResult).ok) changed = true;
      return done(results, changed && !undo.broken ? undo.steps : null);
    }
    runOne(actions[i] as ExcelAction, undo, opts, (err, count) => {
      results.push(err ? failureOf(err) : typeof count === "number" ? { ok: true, count } : { ok: true });
      next(i + 1);
    });
  };
  next(0);
}

/** Undo an answer: its steps, newest first. */
export function undoXlActions(steps: UndoStep[], done: (ok: boolean) => void) {
  Excel.run((ctx) => {
    const wb = ctx.workbook;
    for (let i = steps.length - 1; i >= 0; i--) {
      const s = steps[i] as UndoStep;
      switch (s.kind) {
        case "cells": {
          const range = wb.worksheets.getItem(s.sheet).getRange(s.address);
          range.formulas = s.formulas;
          range.numberFormat = s.numberFormat;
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
          break;
        }
        case "freeze": {
          const ws = wb.worksheets.getItem(s.sheet);
          ws.freezePanes.unfreeze();
          if (s.address) ws.freezePanes.freezeAt(ws.getRange(s.address));
          break;
        }
        case "deleteCells": wb.worksheets.getItem(s.sheet).getRange(s.address).delete((s.shift === "up" ? "Up" : "Left") as Excel.DeleteShiftDirection); break;
        case "deleteCf": wb.worksheets.getItem(s.sheet).getRange(s.address).conditionalFormats.getItem(s.id).delete(); break;
        case "deleteChart": wb.worksheets.getItem(s.sheet).charts.getItem(s.name).delete(); break;
        case "unTable": wb.tables.getItem(s.name).convertToRange(); break;
        case "deleteName": wb.names.getItem(s.name).delete(); break;
      }
    }
    return ctx.sync();
  }).then(() => done(true), () => done(false));
}

// ── the card (ExcelActionsCard.tsx) ───────────────────────────────────────
const short = (s: string) => (s.length > 40 ? s.slice(0, 40) + "…" : s);
const quote = (s: string) => "«" + short(s) + "»";

export function describeXl(t: T, a: ExcelAction): string {
  const key = (k: string) => "chat.xa." + k;
  switch (a.tool) {
    case "copy_range":
    case "move_range": return t(key(a.tool), { source: short(a.source), destination: short(a.destination) });
    case "autofill": return t(key(a.tool), { range: short(a.destination) });
    case "filter_range": return t(key(a.clear ? "filter_clear" : "filter_range"), { range: short(a.range) });
    case "find_replace": return t(key(a.tool), { find: quote(a.find), replace: quote(a.replace) });
    case "merge_cells": return t(key(a.action === "unmerge" ? "unmerge" : "merge_cells"), { range: short(a.range) });
    case "edit_table": return t(key(a.tool), { name: a.table });
    case "edit_chart": return t(key(a.tool), { name: a.chart });
    case "create_chart":
    case "create_pivot": return t(key(a.tool), { range: short(a.source) });
    case "manage_sheet": return t(key("sheet." + a.action), { name: a.action === "rename" || a.action === "copy" ? a.sheet + " → " + (a.new_name || "") : a.sheet });
    case "define_name": return t(key(a.tool), { name: a.name });
    case "add_comment":
    case "set_hyperlink": return t(key(a.tool), { range: short(a.cell) });
    case "protect_sheet": return t(key(a.protect ? "protect_sheet" : "unprotect"));
    case "freeze_panes":
    case "page_layout":
    case "sheet_view": return t(key(a.tool));
    case "insert_image": return t(key(a.tool), { name: a.image });
    default: return t(key(a.tool), { range: short((a as { range: string }).range || "") });
  }
}

/** Keep only well-formed actions (the server checks them fully). */
export function readXlActions(raw: unknown): ExcelAction[] {
  const out: ExcelAction[] = [];
  if (!raw || Object.prototype.toString.call(raw) !== "[object Array]") return out;
  const list = raw as unknown[];
  for (let i = 0; i < list.length; i++) {
    const a = list[i] as { tool?: unknown } | null;
    if (a && typeof a === "object" && typeof a.tool === "string") out.push(a as ExcelAction);
  }
  return out;
}

/** The card under an answer: each change with its result, then Undo (or Apply, or the delete warning). */
export function xlCardHtml(
  t: T, esc: (s: string) => string, icon: (name: string, size: number, duo?: boolean) => string,
  m: { xActions: ExcelAction[]; xResults?: ExcelActionResult[]; undo?: UndoStep[] | null; undone?: boolean; applying?: boolean }, index: number,
): string {
  const actions = m.xActions;
  let h = '<div class="ql-xa"><div class="ql-xa-h">' + icon("MagicWand", 14) + esc(t("chat.xa.title", { count: actions.length })) + '</div><ol class="ql-xa-l">';
  let ok = 0;
  for (let i = 0; i < actions.length; i++) {
    const r = m.xResults ? m.xResults[i] : undefined;
    if (r && r.ok) ok++;
    const res = !r ? "" : r.ok
      ? (r.count !== undefined ? t("chat.act.doneCount", { count: r.count }) : t("chat.act.done"))
      : r.error === "unsupported" ? t("chat.xa.err.unsupported") : t("chat.act.err." + (r.error || "failed"));
    h += '<li class="' + (r ? (r.ok ? "ok" : "fail") : "") + '"' + (r && !r.ok && r.detail ? ' title="' + esc(r.detail) + '"' : "") + '><span class="ql-xa-ic">' +
      icon(r ? (r.ok ? "CheckCircle" : "WarningCircle") : "MagicWand", 14) + '</span><span class="ql-xa-t">' +
      esc(describeXl(t, actions[i] as ExcelAction)) + (res ? "<i>" + esc(res) + "</i>" : "") + "</span></li>";
  }
  h += "</ol>";
  if (m.xResults) {
    h += '<div class="ql-xa-f"><span>' + esc(t("chat.act.applied", { ok, total: actions.length })) + "</span>";
    if (m.undone) h += '<span class="ql-xa-hint">' + esc(t("chat.xa.undone")) + "</span>";
    else if (ok && m.undo) {
      h += '<span class="ql-xa-hint">' + esc(t("chat.xa.undoHint")) + "</span>" +
        '<button type="button" class="ql-btn sec" data-xundo="' + index + '"' + (m.applying ? " disabled" : "") + ">" + icon("ArrowCounterClockwise", 14) + esc(t("chat.xa.undo")) + "</button>";
    } else if (ok) h += '<span class="ql-xa-hint">' + esc(t("chat.xa.noUndo")) + "</span>";
    return h + "</div></div>";
  }
  if (m.applying) return h + '<div class="ql-xa-f"><span class="ql-xa-hint">' + esc(t("chat.act.applying")) + "</span></div></div>";
  const deleting = sheetsDeleted(actions);
  if (deleting.length) h += '<div class="ql-xa-warn">' + icon("WarningCircle", 14) + esc(t("chat.xa.confirmDelete", { names: deleting.map(quote).join(", ") })) + "</div>";
  return h + '<button type="button" class="ql-btn ql-xa-go' + (deleting.length ? " danger" : "") + '" data-xapply="' + index + '">' +
    icon(deleting.length ? "Trash" : "CheckCircle", 14) + esc(t(deleting.length ? "chat.xa.applyDelete" : "chat.xa.apply")) + "</button></div>";
}

export const XL_CARD_CSS = [
  ".ql-xa-warn{margin:0 0 8px;font-size:12px;line-height:1.4;color:#b91c1c}",
  ".ql-xa-warn .ql-ic{margin:-2px 6px 0 0}",
  ".ql-xa-go.danger{background:#dc2626;color:#fff}",
  ".ql-xa-f .ql-btn.sec{display:inline-block}",
].join("");
