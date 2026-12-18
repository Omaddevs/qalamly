// Formatting and cleaning in Excel for the lite pane, like the main app's Format tab
// (src/modules/excelKit/ExcelFormatView.tsx): one click on the selection, or on the sheet's table when
// one cell is selected. Office 2016 has ExcelApi 1.1–1.2 at least; a tool that needs a newer set
// (conditional formats 1.6, freezing 1.7, removing duplicates 1.9) is left out where it is missing.
// Number formats and cleaning can be undone here; the rest is undone in Excel itself.

import { useXk } from "../modules/excelKit/texts";
import { setShimLocale } from "./i18n-shim";
import type { Ctx } from "./kit";

type Kind = "fmt" | "style" | "cf" | "data" | "clean";
interface Op { id: string; icon: string; name: string; desc: string; kind: Kind; set?: string }
interface Target { range: Excel.Range; sheet: Excel.Worksheet; address: string; rows: number; columns: number; row0: number; col0: number; selCol: number; selCells: number }
type Undo = { address: string; formats?: unknown[][]; cells?: Array<{ r: number; c: number; v: unknown }> };

const SOM: Record<string, string> = { uz: '#,##0 "soʻm"', ru: '#,##0 "сум"', en: '#,##0 "UZS"' };
const FORMATS: Record<string, string> = { thousands: "#,##0", decimals: "#,##0.00", usd: "$#,##0.00", percent: "0.0%", date: "dd.mm.yyyy", text: "@" };
const MAX_CELLS = 100000;

const GROUPS: Array<{ title: string; ops: Op[] }> = [
  { title: "g.numbers", ops: [
    { id: "som", icon: "Coins", name: "f.som", desc: "f.somD", kind: "fmt" },
    { id: "thousands", icon: "Hash", name: "f.thousands", desc: "f.thousandsD", kind: "fmt" },
    { id: "decimals", icon: "ListNumbers", name: "f.decimals", desc: "f.decimalsD", kind: "fmt" },
    { id: "usd", icon: "CurrencyDollar", name: "f.usd", desc: "f.usdD", kind: "fmt" },
    { id: "percent", icon: "Percent", name: "f.percent", desc: "f.percentD", kind: "fmt" },
    { id: "date", icon: "CalendarBlank", name: "f.date", desc: "f.dateD", kind: "fmt" },
    { id: "text", icon: "TextT", name: "f.text", desc: "f.textD", kind: "fmt" },
  ] },
  { title: "g.style", ops: [
    { id: "table", icon: "Table", name: "s.table", desc: "s.tableD", kind: "style" },
    { id: "report", icon: "PaintBrush", name: "s.report", desc: "s.reportD", kind: "style" },
    { id: "header", icon: "TextAa", name: "s.header", desc: "s.headerD", kind: "style" },
    { id: "borders", icon: "GridFour", name: "s.borders", desc: "s.bordersD", kind: "style" },
    { id: "autofit", icon: "ArrowsOutLineHorizontal", name: "s.autofit", desc: "s.autofitD", kind: "style", set: "1.2" },
    { id: "center", icon: "TextAlignCenter", name: "s.center", desc: "s.centerD", kind: "style" },
    { id: "wrap", icon: "ArrowsInLineHorizontal", name: "s.wrap", desc: "s.wrapD", kind: "style" },
    { id: "freeze", icon: "PushPin", name: "s.freeze", desc: "s.freezeD", kind: "style", set: "1.7" },
    { id: "clearFormat", icon: "Eraser", name: "s.clear", desc: "s.clearD", kind: "style" },
  ] },
  { title: "g.analyze", ops: [
    { id: "bars", icon: "ChartBar", name: "a.bars", desc: "a.barsD", kind: "cf", set: "1.6" },
    { id: "scale", icon: "Thermometer", name: "a.scale", desc: "a.scaleD", kind: "cf", set: "1.6" },
    { id: "top", icon: "TrendUp", name: "a.top", desc: "a.topD", kind: "cf", set: "1.6" },
    { id: "dups", icon: "Copy", name: "a.dups", desc: "a.dupsD", kind: "cf", set: "1.6" },
    { id: "cfClear", icon: "Eraser", name: "a.clear", desc: "a.clearD", kind: "cf", set: "1.6" },
  ] },
  { title: "g.data", ops: [
    { id: "sortAsc", icon: "SortAscending", name: "d.sortAsc", desc: "d.sortD", kind: "data", set: "1.2" },
    { id: "sortDesc", icon: "SortDescending", name: "d.sortDesc", desc: "d.sortD", kind: "data", set: "1.2" },
    { id: "dedupe", icon: "Stack", name: "d.dedupe", desc: "d.dedupeD", kind: "data", set: "1.9" },
  ] },
  { title: "g.clean", ops: [
    { id: "trim", icon: "Broom", name: "c.trim", desc: "c.trimD", kind: "clean" },
    { id: "toNumber", icon: "Hash", name: "c.toNumber", desc: "c.toNumberD", kind: "clean" },
    { id: "proper", icon: "TextAa", name: "c.proper", desc: "c.properD", kind: "clean" },
    { id: "upper", icon: "TextAa", name: "c.upper", desc: "c.upperD", kind: "clean" },
    { id: "lower", icon: "TextAa", name: "c.lower", desc: "c.lowerD", kind: "clean" },
    { id: "lineBreaks", icon: "Rows", name: "c.lineBreaks", desc: "c.lineBreaksD", kind: "clean" },
    { id: "fillDown", icon: "Rows", name: "c.fillDown", desc: "c.fillDownD", kind: "clean" },
  ] },
];

let busyId = "";
let note = "";
let noteOk = true;
let undo: Undo | null = null;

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
}

export function xformatView(c: Ctx): string {
  let h = '<div class="ql-hero"><span class="ql-greet">' + c.icon("PaintBrush", 14, true) + "Excel</span>" +
    '<h2 class="ql-title">' + c.esc(x(c, "fm.title")) + " <em>" + c.esc(x(c, "fm.titleEm")) + "</em></h2>" +
    '<p class="ql-sub">' + c.esc(x(c, "fm.sub")) + "</p></div>";
  if (!c.hasExcelApi()) return h + '<div class="ql-card"><p class="ql-status err">' + c.esc(c.t("needApi")) + "</p></div>";
  if (note) {
    h += '<div class="ql-card ql-xnote"><p class="ql-status ' + (noteOk ? "ok" : "err") + '">' + c.esc(note) + "</p>" +
      (undo ? '<button type="button" class="ql-chip" id="ql-xundo">' + c.icon("ArrowCounterClockwise", 14) + " " + c.esc(x(c, "undo")) + "</button>" : "") + "</div>";
  }
  h += '<div class="ql-card"><p class="ql-small" style="margin-top:0">' + c.esc(x(c, "fm.hint")) + "</p>";
  for (let g = 0; g < GROUPS.length; g++) {
    const group = GROUPS[g] as { title: string; ops: Op[] };
    let ops = "";
    for (let i = 0; i < group.ops.length; i++) {
      const op = group.ops[i] as Op;
      if (!has(op.set)) continue;
      ops += '<button type="button" class="ql-op' + (busyId === op.id ? " on" : "") + '" data-xop="' + op.id + '" title="' + c.esc(x(c, op.desc)) + '"' + (busyId ? " disabled" : "") + ">" +
        c.icon(op.icon, 14) + c.esc(x(c, op.name)) + "</button>";
    }
    if (ops) h += '<span class="ql-cap">' + c.esc(x(c, group.title)) + '</span><div class="ql-ops">' + ops + "</div>";
  }
  return h + '<p class="ql-small">' + c.esc(x(c, "undoNote")) + "</p></div>";
}

export function bindXFormat(c: Ctx) {
  c.onEach("data-xop", (id) => {
    if (busyId) return;
    for (let g = 0; g < GROUPS.length; g++) {
      const ops = (GROUPS[g] as { ops: Op[] }).ops;
      for (let i = 0; i < ops.length; i++) if ((ops[i] as Op).id === id) run(c, ops[i] as Op);
    }
  });
  c.on("ql-xundo", "click", () => restore(c));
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

function run(c: Ctx, op: Op) {
  busyId = op.id;
  note = "";
  c.rerender();
  if (op.kind === "clean") return clean(c, op.id);
  let removed = -1;
  let addr = "";
  let u: Undo | null = null;
  Excel.run((ctx) => target(ctx, (t) => {
    const r = t.range;
    addr = localAddress(t.address);
    if (op.kind === "fmt") {
      r.load("numberFormat");
      return ctx.sync().then(() => {
        u = { address: t.address, formats: r.numberFormat as unknown[][] };
        const f = op.id === "som" ? SOM[c.lang()] || (SOM.uz as string) : FORMATS[op.id] as string;
        r.numberFormat = fill(t.rows, t.columns, f);
        if (op.id === "som") r.format.horizontalAlignment = "Right";
        return ctx.sync();
      });
    }
    if (op.kind === "data" && op.id === "dedupe") {
      const all: number[] = [];
      for (let i = 0; i < t.columns; i++) all.push(i);
      const res = r.removeDuplicates(all, true);
      res.load("removed");
      return ctx.sync().then(() => { removed = res.removed; });
    }
    if (op.kind === "data") {
      // By the active cell's column when it is inside the table, else the first column.
      let key = t.selCells === 1 ? t.selCol - t.col0 : 0;
      if (key < 0 || key >= t.columns) key = 0;
      if (t.selCells > 1 && has("1.7")) {
        const cell = ctx.workbook.getActiveCell();
        cell.load("address");
        return ctx.sync().then(() => {
          const k = startOf(cell.address).col - t.col0;
          r.sort.apply([{ key: k >= 0 && k < t.columns ? k : 0, ascending: op.id === "sortAsc" }], false, true);
          return ctx.sync();
        });
      }
      r.sort.apply([{ key: key, ascending: op.id === "sortAsc" }], false, true);
      return ctx.sync();
    }
    if (op.kind === "cf") conditional(r, op.id);
    else style(t, op.id);
    return ctx.sync();
  })).then(() => {
    let text = x(c, "done.range", { address: addr });
    if (op.id === "dedupe") text = removed > 0 ? c.t("xDedupe", { count: removed }) : x(c, "done.nothing");
    if (op.kind !== "fmt") text += " " + x(c, "done.noUndo");
    finish(c, true, text, op.kind === "fmt" ? u : null);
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

// ── cleaning (ES5 versions of src/modules/excelKit/cleanup.ts) ────────────
const tidy = (s: string) => s.replace(/[\s   ]+/g, " ").replace(/^ | $/g, "");
const SEP = "\\s\\-–—(«\"“/";

function properCase(s: string): string {
  return s.toLocaleLowerCase().replace(new RegExp("(^|[" + SEP + "])([^" + SEP + "])", "g"), (_m, sep: string, ch: string) => sep + ch.toLocaleUpperCase());
}

export function parseNumber(raw: string): number | null {
  let s = raw.replace(/[\s   ]/g, "");
  s = s.replace(/^(uzs|usd|\$|€|₽)/i, "").replace(/(uzs|usd|so[ʻʼ'‘`]?m|сум|сўм|руб\.?|р\.|\$|€|₽)$/i, "");
  if (!s) return null;
  let percent = false;
  if (s.charAt(s.length - 1) === "%") {
    percent = true;
    s = s.slice(0, -1);
  }
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1);
  }
  if (!/^[-+]?[\d.,]+$/.test(s) || !/\d/.test(s)) return null;
  const lastDot = s.lastIndexOf(".");
  const lastComma = s.lastIndexOf(",");
  if (lastDot >= 0 && lastComma >= 0) {
    const dec = lastDot > lastComma ? "." : ",";
    s = s.split(dec === "." ? "," : ".").join("").replace(dec, ".");
  } else if (lastComma >= 0) {
    s = /^[-+]?\d{1,3}(,\d{3})+$/.test(s) ? s.split(",").join("") : s.split(",").length === 2 ? s.replace(",", ".") : "";
  } else if ((s.match(/\./g) || []).length > 1) {
    s = /^[-+]?\d{1,3}(\.\d{3})+$/.test(s) ? s.split(".").join("") : "";
  }
  if (!s) return null;
  const n = Number(s);
  if (!isFinite(n)) return null;
  return (neg ? -n : n) / (percent ? 100 : 1);
}

export function cleanValue(op: string, value: unknown): string | number | undefined {
  if (typeof value !== "string" || value === "") return undefined;
  let next: string | number = value;
  if (op === "trim") next = tidy(value);
  else if (op === "upper") next = value.toLocaleUpperCase();
  else if (op === "lower") next = value.toLocaleLowerCase();
  else if (op === "proper") next = properCase(value);
  else if (op === "lineBreaks") next = value.replace(/\s*[\r\n]+\s*/g, " ").replace(/^\s+|\s+$/g, "");
  else if (op === "toNumber") {
    const n = parseNumber(value);
    if (n === null) return undefined;
    next = n;
  }
  return next === value ? undefined : next;
}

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
          const next = cleanValue(op, v);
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
