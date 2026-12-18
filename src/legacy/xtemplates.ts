// Ready-made Excel workbooks in the lite pane: the main app's templates (src/modules/excelKit/excelTemplates.ts),
// which are lists of workbook actions, run here by a small ES5 executor of the tools they use. A tool
// that needs a newer Excel than the user's (validation lists 1.8, conditional formats 1.6, freezing 1.7,
// page setup 1.9) is skipped, and the pane says how many parts were left out, as the main app does.

import type { ExcelAction } from "../services/office/excelActions";
import { TEMPLATES, templateActions, templateDesc, templateName, templateSheet, type TemplateId, type TemplateInfo } from "../modules/excelKit/excelTemplates";
import { useXk } from "../modules/excelKit/texts";
import { setShimLocale } from "./i18n-shim";
import type { Ctx } from "./kit";
import { spin } from "./scan";

// icons duo: Wallet Receipt Users Package CalendarCheck Bank ListChecks ChartLineUp
const ICONS: Record<string, string> = {
  budget: "Wallet", invoice: "Receipt", payroll: "Users", inventory: "Package", attendance: "CalendarCheck", loan: "Bank", tasks: "ListChecks", sales: "ChartLineUp",
};
const CHART_TYPE: Record<string, string> = {
  column: "ColumnClustered", stacked_column: "ColumnStacked", bar: "BarClustered", stacked_bar: "BarStacked", line: "Line",
  line_markers: "LineMarkers", pie: "Pie", doughnut: "Doughnut", area: "Area",
};
const OPERATOR: Record<string, string> = {
  between: "Between", not_between: "NotBetween", equal: "EqualTo", not_equal: "NotEqualTo",
  greater: "GreaterThan", less: "LessThan", greater_or_equal: "GreaterThanOrEqual", less_or_equal: "LessThanOrEqual",
};
const ALIGN: Record<string, string> = { general: "General", left: "Left", center: "Center", right: "Right", justify: "Justify", center_across: "CenterAcrossSelection" };
const VALIGN: Record<string, string> = { top: "Top", middle: "Center", bottom: "Bottom" };
const PT_PER_CM = 72 / 2.54;

let busyId = "";
let note = "";
let noteOk = true;
let made = "";

function x(c: Ctx, key: string, vars?: Record<string, string | number>): string {
  setShimLocale(c.lang());
  return useXk()(key as Parameters<ReturnType<typeof useXk>>[0], vars);
}

function has(set: string): boolean {
  try {
    return !!(Office.context.requirements && Office.context.requirements.isSetSupported("ExcelApi", set));
  } catch (e) {
    return false;
  }
}

export function resetXTemplates() {
  busyId = "";
  note = "";
  made = "";
}

/** ExcelTemplatesView.tsx: same markup. */
export function xtemplatesView(c: Ctx): string {
  let h = xHead(c, c.icon("Layout", 26, true), c.icon("ClipboardText", 15, true), x(c, "tp.title"), x(c, "tp.titleEm"), x(c, "tp.sub"));
  if (!c.hasExcelApi()) return h + '<section class="tr-card"><p class="tr-hint">' + c.esc(c.t("needApi")) + "</p></section></div>";
  if (note) {
    h += xNote(c, noteOk, note, made && noteOk ? '<button type="button" class="tr-chip" id="ql-xtremove">' + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(x(c, "tp.remove")) + "</button>" : "");
  }
  h += '<section class="tr-card"><div class="xk-tpls">';
  for (let i = 0; i < TEMPLATES.length; i++) {
    const t = TEMPLATES[i] as TemplateInfo;
    h += '<button type="button" class="xk-tpl" data-xtpl="' + t.id + '"' + (busyId ? " disabled" : "") + '><span class="xk-tpl-ic">' + (busyId === t.id ? spin(c, 20) : c.icon(ICONS[t.id] || "Wallet", 20, true)) + "</span>" +
      '<span class="xk-tpl-text"><span class="xk-tpl-name">' + c.esc(templateName(t, c.lang())) + '</span><span class="xk-tpl-desc">' + c.esc(templateDesc(t, c.lang())) + "</span></span></button>";
  }
  return h + '</div><p class="sp-hint">' + c.esc(x(c, "tp.hint")) + "</p></section></div>";
}

/** The Excel tabs' head card; opens the page's .tr. */
export function xHead(c: Ctx, orb: string, small: string, title: string, em: string, sub: string): string {
  return '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div><span class="wr-orb" aria-hidden="true">' + orb + "</span>" +
    '<span class="tr-greet">' + small + 'Excel</span><h2 class="tr-title wr-title">' + c.esc(title) + " <em>" + c.esc(em) + '</em></h2><p class="tr-sub">' + c.esc(sub) + "</p></section>";
}

/** What happened, with its undo button. */
export function xNote(c: Ctx, ok: boolean, text: string, button: string): string {
  return '<div class="xk-float"><div class="tl-notice ' + (ok ? "ok" : "error") + '" role="status">' + (ok ? c.icon("CheckCircle", 16, "fill") : c.icon("WarningCircle", 16, "fill")) +
    "<span>" + c.esc(text) + "</span>" + button + "</div></div>";
}

export function bindXTemplates(c: Ctx) {
  c.onEach("data-xtpl", (id) => create(c, id as TemplateId));
  c.on("ql-xtremove", "click", () => remove(c));
}

function create(c: Ctx, id: TemplateId) {
  if (busyId) return;
  let info: TemplateInfo | null = null;
  for (let i = 0; i < TEMPLATES.length; i++) if ((TEMPLATES[i] as TemplateInfo).id === id) info = TEMPLATES[i] as TemplateInfo;
  if (!info) return;
  const base = templateSheet(info, c.lang());
  busyId = id;
  note = "";
  c.rerender();
  let sheet = base;
  let failed = 0;
  Excel.run((ctx) => {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name");
    return ctx.sync().then(() => {
      const taken: string[] = [];
      for (let i = 0; i < sheets.items.length; i++) taken.push((sheets.items[i] as Excel.Worksheet).name.toLowerCase());
      for (let n = 2; taken.indexOf(sheet.toLowerCase()) >= 0; n++) sheet = base + " (" + n + ")";
      const actions = templateActions(id, c.lang(), sheet);
      // The sheet first: without it there is nothing to build on.
      return step(ctx, actions[0] as ExcelAction).then(() => {
        let chain: OfficeExtension.IPromise<unknown> = ctx.sync();
        for (let i = 1; i < actions.length; i++) {
          const a = actions[i] as ExcelAction;
          chain = chain.then(() => step(ctx, a)).then(null, () => { failed++; });
        }
        return chain;
      });
    });
  }).then(() => {
    busyId = "";
    made = sheet;
    noteOk = true;
    note = failed ? x(c, "tp.partly", { sheet: sheet, count: failed }) : x(c, "tp.done", { sheet: sheet });
    c.rerender();
  }, () => {
    busyId = "";
    noteOk = false;
    note = x(c, "err.excel");
    c.rerender();
  });
}

function remove(c: Ctx) {
  const name = made;
  if (!name || busyId) return;
  Excel.run((ctx) => {
    ctx.workbook.worksheets.getItem(name).delete();
    return ctx.sync();
  }).then(() => {
    made = "";
    noteOk = true;
    note = x(c, "tp.removed", { sheet: name });
    c.rerender();
  }, () => {
    noteOk = false;
    note = x(c, "err.excel");
    c.rerender();
  });
}

// ── the executor ──────────────────────────────────────────────────────────
function ref(ctx: Excel.RequestContext, r: string): { ws: Excel.Worksheet; range: Excel.Range; address: string } {
  const bang = r.lastIndexOf("!");
  const name = r.slice(0, bang).replace(/^'|'$/g, "").replace(/''/g, "'");
  const ws = ctx.workbook.worksheets.getItem(name);
  const address = r.slice(bang + 1).replace(/\$/g, "");
  return { ws: ws, range: ws.getRange(address), address: address };
}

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

function matrix(rows: number, cols: number, v: unknown): unknown[][] {
  const out: unknown[][] = [];
  for (let i = 0; i < rows; i++) {
    const row: unknown[] = [];
    for (let j = 0; j < cols; j++) row.push(v);
    out.push(row);
  }
  return out;
}

/** A step this Excel can't do: it fails, and the template goes on without it. */
function unsupported(ctx: Excel.RequestContext): OfficeExtension.IPromise<unknown> {
  return ctx.sync().then(() => { throw new Error("unsupported"); });
}

function cfStyle(f: Excel.ConditionalRangeFormat, s?: { fill?: string; font_color?: string; bold?: boolean }) {
  if (!s) return;
  if (s.fill) f.fill.color = s.fill;
  if (s.font_color) f.font.color = s.font_color;
  if (s.bold !== undefined) f.font.bold = s.bold;
}

function ruleFormula(v: string | number | undefined): string {
  if (v === undefined) return "";
  if (typeof v === "number") return String(v);
  const s = v.replace(/^\s+|\s+$/g, "");
  if (s.charAt(0) === "=") return s;
  if (/^-?\d+([.,]\d+)?$/.test(s)) return s.replace(",", ".");
  return '="' + s.replace(/"/g, '""') + '"';
}

/** One action, synced. */
function step(ctx: Excel.RequestContext, a: ExcelAction): OfficeExtension.IPromise<unknown> {
  switch (a.tool) {
    case "manage_sheet": {
      if (a.action === "add") ctx.workbook.worksheets.add(a.sheet);
      else if (a.action === "activate") ctx.workbook.worksheets.getItem(a.sheet as string).activate();
      return ctx.sync();
    }
    case "write_cells": {
      const r = ref(ctx, a.range);
      let cols = 1;
      for (let i = 0; i < a.values.length; i++) cols = Math.max(cols, (a.values[i] as unknown[]).length);
      const rows: unknown[][] = [];
      for (let i = 0; i < a.values.length; i++) {
        const row = (a.values[i] as unknown[]).slice();
        while (row.length < cols) row.push(null);
        rows.push(row);
      }
      const m = /^([A-Z]+)(\d+)/.exec(r.address) || ["", "A", "1"];
      const c0 = colIndex(m[1] as string);
      const r0 = Number(m[2]);
      const target = r.ws.getRange(m[1] + r0 + ":" + colName(c0 + cols - 1) + (r0 + rows.length - 1));
      target.formulas = rows;
      return ctx.sync();
    }
    case "fill_formula": {
      const r = ref(ctx, a.range).range;
      const first = r.getCell(0, 0);
      first.formulas = [[a.formula]];
      first.load("formulasR1C1");
      r.load("rowCount,columnCount");
      return ctx.sync().then(() => {
        if (r.rowCount * r.columnCount > 1) r.formulasR1C1 = matrix(r.rowCount, r.columnCount, (first.formulasR1C1[0] as unknown[])[0]);
        return ctx.sync();
      });
    }
    case "format_cells": {
      const r = ref(ctx, a.range).range;
      const f = r.format;
      if (a.font) {
        if (a.font.name) f.font.name = a.font.name;
        if (a.font.size) f.font.size = a.font.size;
        if (a.font.bold !== undefined) f.font.bold = a.font.bold;
        if (a.font.italic !== undefined) f.font.italic = a.font.italic;
        if (a.font.underline !== undefined) f.font.underline = a.font.underline ? "Single" : "None";
        if (a.font.color) f.font.color = a.font.color;
      }
      if (a.fill) f.fill.color = a.fill;
      if (a.align) f.horizontalAlignment = ALIGN[a.align] as Excel.HorizontalAlignment;
      if (a.valign) f.verticalAlignment = VALIGN[a.valign] as Excel.VerticalAlignment;
      if (a.wrap !== undefined) f.wrapText = a.wrap;
      if (!a.number_format) return ctx.sync();
      const nf = a.number_format;
      r.load("rowCount,columnCount");
      return ctx.sync().then(() => {
        r.numberFormat = matrix(r.rowCount, r.columnCount, nf);
        return ctx.sync();
      });
    }
    case "set_borders": {
      const r = ref(ctx, a.range).range;
      r.load("rowCount,columnCount");
      return ctx.sync().then(() => {
        const sides = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
        if (a.where === "all" || a.where === "inside") {
          if (a.where === "inside") sides.length = 0;
          if (r.rowCount > 1) sides.push("InsideHorizontal");
          if (r.columnCount > 1) sides.push("InsideVertical");
        }
        for (let i = 0; i < sides.length; i++) {
          const b = r.format.borders.getItem(sides[i] as Excel.BorderIndex);
          if (a.where === "none") b.style = "None";
          else {
            b.style = a.style === "double" ? "Double" : a.style === "dashed" ? "Dash" : a.style === "dotted" ? "Dot" : "Continuous";
            b.weight = a.style === "medium" ? "Medium" : a.style === "thick" || a.style === "double" ? "Thick" : "Thin";
            b.color = a.color || "#000000";
          }
        }
        return ctx.sync();
      });
    }
    case "rows_columns": {
      const r = ref(ctx, a.range).range;
      if (a.column_width !== undefined) r.format.columnWidth = a.column_width === 0 ? 0 : a.column_width * 5.25 + 3.75;
      if (a.row_height !== undefined) r.format.rowHeight = a.row_height;
      if (a.autofit && has("1.2")) {
        if (a.autofit !== "rows") r.format.autofitColumns();
        if (a.autofit !== "columns") r.format.autofitRows();
      }
      return ctx.sync();
    }
    case "create_table": {
      const r = ref(ctx, a.range);
      const table = r.ws.tables.add(r.range, a.has_headers);
      if (a.style) table.style = a.style;
      return ctx.sync();
    }
    case "conditional_format": {
      if (!has("1.6")) return unsupported(ctx);
      const cfs = ref(ctx, a.range).range.conditionalFormats;
      if (a.type === "cell_value") {
        const cv = cfs.add("CellValue").cellValue;
        cfStyle(cv.format, a.style);
        const rule: Excel.ConditionalCellValueRule = { formula1: ruleFormula(a.value), operator: OPERATOR[a.operator as string] as Excel.ConditionalCellValueOperator };
        if (a.value2 !== undefined) rule.formula2 = ruleFormula(a.value2);
        cv.rule = rule;
      } else if (a.type === "text_contains") {
        const tc = cfs.add("ContainsText").textComparison;
        cfStyle(tc.format, a.style);
        tc.rule = { operator: "Contains", text: a.text as string };
      } else if (a.type === "formula") {
        const cu = cfs.add("Custom").custom;
        cfStyle(cu.format, a.style);
        cu.rule.formula = a.formula as string;
      } else if (a.type === "data_bar") {
        cfs.add("DataBar").dataBar.positiveFormat.fillColor = a.color || "#638EC6";
      } else if (a.type === "top_bottom") {
        const tb = cfs.add("TopBottom").topBottom;
        cfStyle(tb.format, a.style);
        tb.rule = { rank: a.rank as number, type: a.bottom ? "BottomItems" : "TopItems" };
      } else if (a.type === "duplicates") {
        const p = cfs.add("PresetCriteria").preset;
        cfStyle(p.format, a.style);
        p.rule = { criterion: "DuplicateValues" };
      } else return unsupported(ctx);
      return ctx.sync();
    }
    case "data_validation": {
      if (!has("1.8")) return unsupported(ctx);
      const dv = ref(ctx, a.range).range.dataValidation;
      dv.clear();
      if (a.type === "list") dv.rule = { list: { inCellDropDown: true, source: (a.list || []).join(",") } };
      else if (a.type === "whole_number" || a.type === "decimal") {
        const basic: Excel.BasicDataValidation = { formula1: ruleFormula(a.min), operator: OPERATOR[a.operator || "between"] as Excel.DataValidationOperator };
        if (a.max !== undefined) basic.formula2 = ruleFormula(a.max);
        if (a.type === "decimal") dv.rule = { decimal: basic };
        else dv.rule = { wholeNumber: basic };
      } else if (a.type === "custom") dv.rule = { custom: { formula: a.formula as string } };
      else return unsupported(ctx);
      dv.ignoreBlanks = a.allow_blank !== false;
      if (a.input_message) dv.prompt = { showPrompt: true, title: "", message: a.input_message };
      if (a.error_message) dv.errorAlert = { showAlert: true, style: "Stop", title: "", message: a.error_message };
      return ctx.sync();
    }
    case "freeze_panes": {
      if (!has("1.7")) return unsupported(ctx);
      const ws = ctx.workbook.worksheets.getItem(a.sheet as string);
      const fp = ws.freezePanes;
      fp.unfreeze();
      if (a.rows && a.columns) fp.freezeAt(ws.getRange("A1:" + colName(a.columns - 1) + a.rows));
      else if (a.rows) fp.freezeRows(a.rows);
      else if (a.columns) fp.freezeColumns(a.columns);
      return ctx.sync();
    }
    case "create_chart": {
      const src = ref(ctx, a.source);
      const chart = src.ws.charts.add((CHART_TYPE[a.type] || "ColumnClustered") as Excel.ChartType, src.range, "Auto");
      if (a.title !== undefined) {
        chart.title.text = a.title;
        chart.title.visible = a.title !== "";
      }
      if (a.legend === "none") chart.legend.visible = false;
      else if (a.legend) {
        chart.legend.visible = true;
        chart.legend.position = (a.legend.charAt(0).toUpperCase() + a.legend.slice(1)) as Excel.ChartLegendPosition;
      }
      if (a.data_labels !== undefined) chart.dataLabels.showValue = a.data_labels;
      chart.width = (a.width_cm || 15) * PT_PER_CM;
      chart.height = (a.height_cm || 7.5) * PT_PER_CM;
      if (a.position) chart.setPosition(ref(ctx, a.position).range.getCell(0, 0));
      return ctx.sync();
    }
    case "select_range": {
      ref(ctx, a.range).range.select();
      return ctx.sync();
    }
    case "page_layout": {
      if (!has("1.9")) return unsupported(ctx);
      const pl = ctx.workbook.worksheets.getItem(a.sheet as string).pageLayout;
      if (a.orientation) pl.orientation = a.orientation === "landscape" ? "Landscape" : "Portrait";
      if (a.paper) pl.paperSize = a.paper as Excel.PaperType;
      if (a.fit_width !== undefined || a.fit_height !== undefined) pl.zoom = { horizontalFitToPages: a.fit_width || 1, verticalFitToPages: a.fit_height || 0 };
      if (a.center_horizontally !== undefined) pl.centerHorizontally = a.center_horizontally;
      return ctx.sync();
    }
    default:
      return unsupported(ctx);
  }
}
