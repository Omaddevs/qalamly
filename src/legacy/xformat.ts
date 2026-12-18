// Formatting and cleaning in Excel for the Office 2016/2019 pane, as the main app's Format tab
// (src/modules/excelKit/ExcelFormatView.tsx): the same tools, markup and workbook actions, each with
// Undo. An Excel older than ExcelApi 1.7 (Office 2016 bought once) can't run the shared actions, so
// for it the tools have simpler versions below; a tool it has no means for says so when pressed.

import { useXk } from "../modules/excelKit/texts";
import { cleanValue, fillDownGrid } from "../modules/excelKit/cleanup";
import { FORMAT_GROUPS, type FormatOp } from "../modules/excelKit/formatOps";
import { applyExcelActions, type UndoStep } from "../services/office/excelActions";
import { transformSelection, undoSteps, workRange } from "../services/office/excelCells";
import { setShimLocale } from "./i18n-shim";
import type { Ctx } from "./kit";
import { spin } from "./scan";
import { xHead, xNote } from "./xtemplates";

interface Target { range: Excel.Range; sheet: Excel.Worksheet; address: string; rows: number; columns: number; row0: number; col0: number; selCol: number; selCells: number }
type Undo = { address: string; formats?: unknown[][]; cells?: Array<{ r: number; c: number; v: unknown }> };

const SOM: Record<string, string> = { uz: '#,##0 "soʻm"', ru: '#,##0 "сум"', en: '#,##0 "UZS"' };
const FORMATS: Record<string, string> = { thousands: "#,##0", decimals: "#,##0.00", usd: "$#,##0.00", percent: "0.0%", date: "dd.mm.yyyy", text: "@" };
const MAX_CELLS = 100000;

// The newest set each simple version needs (none: ExcelApi 1.1).
const OLD_NEEDS: Record<string, string> = {
  autofit: "1.2", freeze: "1.7", bars: "1.6", scale: "1.6", top: "1.6", dups: "1.6", cfClear: "1.6", sortAsc: "1.2", sortDesc: "1.2",
};

// icons bold: Coins Hash ListNumbers CurrencyDollar Percent CalendarBlank TextT Table PaintBrush TextAa GridFour ArrowsOutLineHorizontal TextAlignCenter
// icons bold: ArrowsInLineHorizontal PushPin Eraser ChartBar Thermometer TrendUp Copy SortAscending SortDescending Stack Broom Rows
const ICONS: Record<string, string> = {
  som: "Coins", thousands: "Hash", decimals: "ListNumbers", usd: "CurrencyDollar", percent: "Percent", date: "CalendarBlank", text: "TextT", table: "Table", report: "PaintBrush", header: "TextAa", borders: "GridFour", autofit: "ArrowsOutLineHorizontal", center: "TextAlignCenter", wrap: "ArrowsInLineHorizontal", freeze: "PushPin", clearFormat: "Eraser", bars: "ChartBar", scale: "Thermometer", top: "TrendUp", dups: "Copy", cfClear: "Eraser", sortAsc: "SortAscending", sortDesc: "SortDescending", dedupe: "Stack", trim: "Broom", toNumber: "Hash", proper: "TextAa", upper: "TextAa", lower: "TextAa", lineBreaks: "Rows", fillDown: "Rows",
};

let busyId = "";
let note = "";
let noteOk = true;
let undo: Undo | null = null;
/** Undo of the shared actions. */
let steps: UndoStep[] | null = null;

function x(c: Ctx, key: string, vars?: Record<string, string | number>): string {
  setShimLocale(c.lang());
  return useXk()(key as Parameters<ReturnType<typeof useXk>>[0], vars);
}

function has(set?: string): boolean {
  if (!set) return true;
  try {
    return !!(Office.context.requirements && Office.context.requirements.isSetSupported("ExcelApi", set));
  } catch (e) {
    return false;
  }
}

export function resetXFormat() {
  busyId = "";
  note = "";
  undo = null;
  steps = null;
}

export function xformatView(c: Ctx): string {
  let h = xHead(c, c.icon("PaintBrush", 26, true), c.icon("Wrench", 15, true), x(c, "fm.title"), x(c, "fm.titleEm"), x(c, "fm.sub"));
  if (!c.hasExcelApi()) return h + '<section class="tr-card"><p class="tr-hint">' + c.esc(c.t("needApi")) + "</p></section></div>";
  if (note) {
    h += xNote(c, noteOk, note, undo || (steps && steps.length) ? '<button type="button" class="tr-chip" id="ql-xundo">' + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(x(c, "undo")) + "</button>" : "");
  }
  h += '<section class="tr-card"><p class="xk-muted small">' + c.esc(x(c, "fm.hint")) + "</p>";
  for (let g = 0; g < FORMAT_GROUPS.length; g++) {
    const group = FORMAT_GROUPS[g] as (typeof FORMAT_GROUPS)[number];
    h += '<div class="wr-group ' + group.tone + '"><div class="wr-group-title">' + c.esc(x(c, group.title)) + '</div><div class="wr-ops">';
    for (let i = 0; i < group.ops.length; i++) {
      const op = group.ops[i] as FormatOp;
      h += '<button type="button" class="wr-op" data-xop="' + op.id + '"' + (busyId ? " disabled" : "") + '><span class="wr-op-ic">' + (busyId === op.id ? spin(c, 16) : c.icon(ICONS[op.id] as string, 16, "bold")) + "</span>" +
        '<span class="wr-op-text"><span class="wr-op-name">' + c.esc(x(c, op.name)) + '</span><span class="wr-op-desc">' + c.esc(x(c, op.desc)) + "</span></span></button>";
    }
    h += "</div></div>";
  }
  return h + '<p class="sp-hint">' + c.esc(x(c, "undoNote")) + "</p></section></div>";
}

export function bindXFormat(c: Ctx) {
  c.onEach("data-xop", (id) => {
    if (busyId) return;
    for (let g = 0; g < FORMAT_GROUPS.length; g++) {
      const ops = (FORMAT_GROUPS[g] as (typeof FORMAT_GROUPS)[number]).ops;
      for (let i = 0; i < ops.length; i++) if ((ops[i] as FormatOp).id === id) run(c, ops[i] as FormatOp);
    }
  });
  c.on("ql-xundo", "click", () => restore(c));
}

/** The main app's way: workbook actions with undo. */
function runShared(c: Ctx, op: FormatOp): Promise<void> {
  if (op.clean) {
    const kind = op.clean;
    return transformSelection((values, formulas) =>
      kind === "fillDown" ? fillDownGrid(values, formulas) : values.map((r) => r.map((v) => cleanValue(kind, v)))).then((out) => {
      steps = out.count ? out.undo : null;
      finish(c, out.count > 0, out.count ? x(c, "done.cells", { count: out.count }) : x(c, "done.nothing"), null);
    });
  }
  return workRange().then((t) => applyExcelActions(op.actions ? op.actions(t, c.lang()) : []).then((res) => {
    steps = res.undo;
    for (let i = 0; i < res.results.length; i++) {
      const r = res.results[i] as (typeof res.results)[number];
      if (!r.ok) return finish(c, false, x(c, r.error === "unsupported" ? "err.unsupported" : "err.excel") + (r.detail ? " (" + r.detail + ")" : ""), null);
    }
    finish(c, true, x(c, "done.range", { address: t.address }) + (res.undo ? "" : " " + x(c, "done.noUndo")), null);
  }));
}

function finish(c: Ctx, ok: boolean, text: string, u?: Undo | null) {
  busyId = "";
  note = text;
  noteOk = ok;
  if (u !== undefined) undo = u;
  c.rerender();
}

function fail(c: Ctx, e: unknown) {
  const msg = e && typeof e === "object" && "message" in e ? String((e as { message: unknown }).message) : "";
  finish(c, false, msg === "too many cells" ? x(c, "err.tooMany") : x(c, "err.excel") + (msg && msg !== "nothing" ? " (" + msg + ")" : ""));
}

// ── the range ─────────────────────────────────────────────────────────────
function colIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = n * 26 + letters.charCodeAt(i) - 64;
  return n - 1;
}
function colName(i: number): string {
  let n = i + 1;
  let s = "";
  while (n > 0) {
    s = String.fromCharCode(65 + (n - 1) % 26) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
/** "Sheet1!B2:D9" → the first cell's row and column (0-based). */
function startOf(address: string): { row: number; col: number } {
  const local = address.slice(address.lastIndexOf("!") + 1);
  const m = /^\$?([A-Z]+)\$?(\d+)/.exec(local) || ["", "A", "1"];
  return { row: Number(m[2]) - 1, col: colIndex(m[1] as string) };
}
function localAddress(address: string): string {
  return address.slice(address.lastIndexOf("!") + 1).replace(/\$/g, "");
}

/** The selection, or the sheet's used range when one cell is selected. */
function target(ctx: Excel.RequestContext, then: (t: Target) => void | OfficeExtension.IPromise<unknown>): OfficeExtension.IPromise<unknown> {
  const sel = ctx.workbook.getSelectedRange();
  sel.load("address,rowCount,columnCount");
  const sheet = sel.worksheet;
  const used = sheet.getUsedRange();
  used.load("address,rowCount,columnCount");
  return ctx.sync().then(() => {
    const one = sel.rowCount * sel.columnCount === 1;
    const range = one && used.rowCount * used.columnCount > 1 ? used : sel;
    if (range.rowCount * range.columnCount > MAX_CELLS) throw new Error("too many cells");
    const s = startOf(range.address);
    return then({ range: range, sheet: sheet, address: range.address, rows: range.rowCount, columns: range.columnCount, row0: s.row, col0: s.col,
      selCol: startOf(sel.address).col, selCells: sel.rowCount * sel.columnCount });
  });
}

function run(c: Ctx, op: FormatOp) {
  busyId = op.id;
  note = "";
  undo = null;
  steps = null;
  c.rerender();
  if (has("1.7") && !(op.id === "dedupe" && !has("1.9"))) {
    runShared(c, op).then(null, (e) => fail(c, e));
    return;
  }
  if (!has(OLD_NEEDS[op.id])) return finish(c, false, x(c, "err.unsupported"), null);
  if (op.clean) return clean(c, op.id);
  const kind = FORMATS[op.id] || op.id === "som" ? "fmt" : op.id === "dedupe" || op.id === "sortAsc" || op.id === "sortDesc" ? "data" : OLD_NEEDS[op.id] === "1.6" ? "cf" : "style";
  let removed = -1;
  let addr = "";
  let u: Undo | null = null;
  Excel.run((ctx) => target(ctx, (t) => {
    const r = t.range;
    addr = localAddress(t.address);
    if (kind === "fmt") {
      r.load("numberFormat");
      return ctx.sync().then(() => {
        u = { address: t.address, formats: r.numberFormat as unknown[][] };
        const f = op.id === "som" ? SOM[c.lang()] || (SOM.uz as string) : FORMATS[op.id] as string;
        r.numberFormat = fill(t.rows, t.columns, f);
        if (op.id === "som") r.format.horizontalAlignment = "Right";
        return ctx.sync();
      });
    }
    if (op.id === "dedupe") {
      // Rows seen before go (the first row is the header), and as many empty ones come in below, so
      // what stands under the table stays in its place, as with Excel's own command.
      r.load("values");
      return ctx.sync().then(() => {
        const seen: Record<string, boolean> = Object.create(null);
        const gone: number[] = [];
        for (let i = 1; i < t.rows; i++) {
          const key = (r.values[i] as unknown[]).map((v) => typeof v + ":" + String(v).toLowerCase()).join("\u0001");
          if (seen[key]) gone.push(i);
          seen[key] = true;
        }
        for (let i = gone.length - 1; i >= 0; i--) r.getRow(gone[i] as number).delete("Up");
        removed = gone.length;
        if (removed) {
          const from = t.row0 + t.rows - removed + 1;
          t.sheet.getRange(colName(t.col0) + from + ":" + colName(t.col0 + t.columns - 1) + (t.row0 + t.rows)).insert("Down");
        }
        return ctx.sync();
      });
    }
    if (kind === "data") {
      // By the active cell's column when it is inside the table, else the first column.
      let key = t.selCells === 1 ? t.selCol - t.col0 : 0;
      if (key < 0 || key >= t.columns) key = 0;
      r.sort.apply([{ key: key, ascending: op.id === "sortAsc" }], false, true);
      return ctx.sync();
    }
    if (kind === "cf") conditional(r, op.id);
    else style(t, op.id);
    return ctx.sync();
  })).then(() => {
    let text = x(c, "done.range", { address: addr });
    if (op.id === "dedupe") text = removed > 0 ? c.t("xDedupe", { count: removed }) : x(c, "done.nothing");
    if (kind !== "fmt") text += " " + x(c, "done.noUndo");
    finish(c, true, text, kind === "fmt" ? u : null);
  }, (e) => fail(c, e));
}

function fill(rows: number, cols: number, v: unknown): unknown[][] {
  const out: unknown[][] = [];
  for (let i = 0; i < rows; i++) {
    const row: unknown[] = [];
    for (let j = 0; j < cols; j++) row.push(v);
    out.push(row);
  }
  return out;
}

function borders(r: Excel.Range, rows: number, cols: number, color: string) {
  const edges = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
  if (rows > 1) edges.push("InsideHorizontal");
  if (cols > 1) edges.push("InsideVertical");
  for (let i = 0; i < edges.length; i++) {
    const b = r.format.borders.getItem(edges[i] as Excel.BorderIndex);
    b.style = "Continuous";
    b.weight = "Thin";
    b.color = color;
  }
}

function style(t: Target, id: string) {
  const r = t.range;
  const head = r.getRow(0);
  if (id === "table") {
    const table = t.sheet.tables.add(t.address, true);
    table.style = "TableStyleMedium2";
    if (has("1.2")) r.format.autofitColumns();
  } else if (id === "report") {
    head.format.font.bold = true;
    head.format.font.color = "#FFFFFF";
    head.format.fill.color = "#1F4E78";
    head.format.horizontalAlignment = "Center";
    head.format.verticalAlignment = "Center";
    head.format.wrapText = true;
    borders(r, t.rows, t.columns, "#BFBFBF");
    if (has("1.2")) r.format.autofitColumns();
  } else if (id === "header") {
    head.format.font.bold = true;
    head.format.fill.color = "#E7EEF7";
    head.format.horizontalAlignment = "Center";
  } else if (id === "borders") {
    borders(r, t.rows, t.columns, "#000000");
  } else if (id === "autofit") {
    r.format.autofitColumns();
    r.format.autofitRows();
  } else if (id === "center") {
    r.format.horizontalAlignment = "Center";
    r.format.verticalAlignment = "Center";
  } else if (id === "wrap") {
    r.format.wrapText = true;
    r.format.verticalAlignment = "Top";
  } else if (id === "freeze") {
    t.sheet.freezePanes.freezeRows(t.row0 + 1);
  } else if (id === "clearFormat") {
    r.clear("Formats");
  }
}

function conditional(r: Excel.Range, id: string) {
  const cfs = r.conditionalFormats;
  if (id === "cfClear") {
    cfs.clearAll();
  } else if (id === "bars") {
    cfs.add("DataBar").dataBar.positiveFormat.fillColor = "#5B9BD5";
  } else if (id === "scale") {
    cfs.add("ColorScale").colorScale.criteria = {
      minimum: { formula: null as unknown as string, type: "LowestValue", color: "#F8696B" },
      midpoint: { formula: "50", type: "Percentile", color: "#FFEB84" },
      maximum: { formula: null as unknown as string, type: "HighestValue", color: "#63BE7B" },
    };
  } else if (id === "top") {
    const tb = cfs.add("TopBottom").topBottom;
    tb.rule = { rank: 10, type: "TopItems" };
    tb.format.fill.color = "#C6EFCE";
    tb.format.font.color = "#006100";
  } else if (id === "dups") {
    const p = cfs.add("PresetCriteria").preset;
    p.rule = { criterion: "DuplicateValues" };
    p.format.fill.color = "#FFC7CE";
    p.format.font.color = "#9C0006";
  }
}

// ── cleaning ──────────────────────────────────────────────────────────────
/** Text that Excel would read as a number or a date keeps a leading apostrophe. */
function asWritten(v: unknown): unknown {
  return typeof v === "string" && /^\s*([-+]?[\d\s.,]+%?|\d{1,4}[./-]\d{1,2}([./-]\d{1,4})?|=.*)\s*$/.test(v) && /\d|=/.test(v) ? "'" + v : v;
}

function clean(c: Ctx, op: string) {
  let u: Undo | null = null;
  let count = 0;
  Excel.run((ctx) => {
    const sel = ctx.workbook.getSelectedRange();
    const used = sel.worksheet.getUsedRange();
    const r = sel.getIntersection(used);
    r.load("address,values,formulas,rowCount,columnCount");
    return ctx.sync().then(() => {
      if (r.rowCount * r.columnCount > MAX_CELLS) throw new Error("too many cells");
      const values = r.values as unknown[][];
      const formulas = r.formulas as unknown[][];
      const cells: Array<{ r: number; c: number; v: unknown }> = [];
      const isFormula = (i: number, j: number) => String(((formulas[i] || []) as unknown[])[j]).charAt(0) === "=";
      for (let j = 0; j < r.columnCount; j++) {
        let last: unknown = undefined;
        for (let i = 0; i < r.rowCount; i++) {
          const v = (values[i] as unknown[])[j];
          if (op === "fillDown") {
            if (v === "" || v === null || v === undefined) {
              if (last !== undefined && !isFormula(i, j)) {
                cells.push({ r: i, c: j, v: v === undefined ? "" : v });
                r.getCell(i, j).values = [[asWritten(last)]];
              }
            } else last = v;
            continue;
          }
          if (isFormula(i, j)) continue;
          const next = cleanValue(op as Parameters<typeof cleanValue>[0], v);
          if (next === undefined) continue;
          cells.push({ r: i, c: j, v: v });
          r.getCell(i, j).values = [[asWritten(next)]];
        }
      }
      count = cells.length;
      u = cells.length ? { address: r.address, cells: cells } : null;
      return ctx.sync();
    });
  }).then(() => finish(c, count > 0, count ? x(c, "done.cells", { count: count }) : x(c, "done.nothing"), u), (e) => fail(c, e));
}

function restore(c: Ctx) {
  if (steps && !busyId) {
    const list = steps;
    busyId = "undo";
    undoSteps(list).then(() => {
      steps = null;
      finish(c, true, x(c, "undone"), null);
    }, (e) => fail(c, e));
    return;
  }
  const u = undo;
  if (!u || busyId) return;
  busyId = "undo";
  Excel.run((ctx) => {
    const bang = u.address.lastIndexOf("!");
    const sheetName = u.address.slice(0, bang).replace(/^'|'$/g, "").replace(/''/g, "'");
    const r = ctx.workbook.worksheets.getItem(sheetName).getRange(u.address.slice(bang + 1));
    if (u.formats) r.numberFormat = u.formats;
    if (u.cells) for (let i = 0; i < u.cells.length; i++) {
      const cell = u.cells[i] as { r: number; c: number; v: unknown };
      r.getCell(cell.r, cell.c).values = [[asWritten(cell.v)]];
    }
    return ctx.sync();
  }).then(() => finish(c, true, x(c, "undone"), null), (e) => fail(c, e));
}
