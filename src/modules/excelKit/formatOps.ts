// The Format tab's tools in Excel: what each one does, as workbook actions or a cleaning step. Shared by
// the main view (ExcelFormatView.tsx) and the Office 2016/2019 pane (src/legacy/xformat.ts, IE11).

import type { ExcelAction } from "../../services/office/excelActions";
import { cellPos, type workRange } from "../../services/office/excelCells";
import { columnLetter } from "../../services/office/excelWorkbook";
import type { CleanOp } from "./cleanup";
import type { XkKey } from "./texts";

export type FormatTarget = Awaited<ReturnType<typeof workRange>>;

export interface FormatOp {
  id: string;
  name: XkKey;
  desc: XkKey;
  /** The workbook actions for the range (format tools), or a cleaning step (clean tools). */
  actions?: (t: FormatTarget, lang: string) => ExcelAction[];
  clean?: CleanOp;
}

const SOM: Record<string, string> = { uz: '#,##0 "soʻm"', ru: '#,##0 "сум"', en: '#,##0 "UZS"' };

const fmt = (number_format: string) => (t: FormatTarget): ExcelAction[] => [{ tool: "format_cells", range: t.ref, number_format }];

/** The first row of the range, as a reference. */
const headerOf = (t: FormatTarget) => {
  const [a] = t.address.split(":");
  const { row, col } = cellPos(a ?? "A1");
  return `${t.ref.slice(0, t.ref.lastIndexOf("!") + 1)}${columnLetter(col)}${row + 1}:${columnLetter(col + t.columns - 1)}${row + 1}`;
};

const NUMBERS: FormatOp[] = [
  { id: "som", name: "f.som", desc: "f.somD", actions: (t, lang) => [{ tool: "format_cells", range: t.ref, number_format: SOM[lang] ?? (SOM.uz as string), align: "right" }] },
  { id: "thousands", name: "f.thousands", desc: "f.thousandsD", actions: fmt("#,##0") },
  { id: "decimals", name: "f.decimals", desc: "f.decimalsD", actions: fmt("#,##0.00") },
  { id: "usd", name: "f.usd", desc: "f.usdD", actions: fmt("$#,##0.00") },
  { id: "percent", name: "f.percent", desc: "f.percentD", actions: fmt("0.0%") },
  { id: "date", name: "f.date", desc: "f.dateD", actions: fmt("dd.mm.yyyy") },
  { id: "text", name: "f.text", desc: "f.textD", actions: fmt("@") },
];

const STYLE: FormatOp[] = [
  { id: "table", name: "s.table", desc: "s.tableD", actions: (t) => [
    { tool: "create_table", range: t.ref, has_headers: true, style: "TableStyleMedium2" },
    { tool: "rows_columns", range: t.ref, autofit: "columns" },
  ] },
  { id: "report", name: "s.report", desc: "s.reportD", actions: (t) => [
    { tool: "format_cells", range: headerOf(t), font: { bold: true, color: "#FFFFFF" }, fill: "#1F4E78", align: "center", valign: "middle", wrap: true },
    { tool: "set_borders", range: t.ref, where: "all", style: "thin", color: "#BFBFBF" },
    { tool: "rows_columns", range: t.ref, autofit: "columns" },
  ] },
  { id: "header", name: "s.header", desc: "s.headerD", actions: (t) => [
    { tool: "format_cells", range: headerOf(t), font: { bold: true }, fill: "#E7EEF7", align: "center" },
  ] },
  { id: "borders", name: "s.borders", desc: "s.bordersD", actions: (t) => [{ tool: "set_borders", range: t.ref, where: "all", style: "thin" }] },
  { id: "autofit", name: "s.autofit", desc: "s.autofitD", actions: (t) => [{ tool: "rows_columns", range: t.ref, autofit: "both" }] },
  { id: "center", name: "s.center", desc: "s.centerD", actions: (t) => [{ tool: "format_cells", range: t.ref, align: "center", valign: "middle" }] },
  { id: "wrap", name: "s.wrap", desc: "s.wrapD", actions: (t) => [{ tool: "format_cells", range: t.ref, wrap: true, valign: "top" }] },
  { id: "freeze", name: "s.freeze", desc: "s.freezeD", actions: (t) => {
    const { row } = cellPos(t.address.split(":")[0] ?? "A1");
    return [{ tool: "freeze_panes", sheet: t.sheet, rows: row + 1, columns: 0 }];
  } },
  { id: "clearFormat", name: "s.clear", desc: "s.clearD", actions: (t) => [{ tool: "clear_range", range: t.ref, what: "formats" }] },
];

const ANALYZE: FormatOp[] = [
  { id: "bars", name: "a.bars", desc: "a.barsD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "data_bar", color: "#5B9BD5" }] },
  { id: "scale", name: "a.scale", desc: "a.scaleD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "color_scale", colors: ["#F8696B", "#FFEB84", "#63BE7B"] }] },
  { id: "top", name: "a.top", desc: "a.topD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "top_bottom", rank: 10, style: { fill: "#C6EFCE", font_color: "#006100" } }] },
  { id: "dups", name: "a.dups", desc: "a.dupsD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "duplicates", style: { fill: "#FFC7CE", font_color: "#9C0006" } }] },
  { id: "cfClear", name: "a.clear", desc: "a.clearD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "clear" }] },
];

const DATA: FormatOp[] = [
  { id: "sortAsc", name: "d.sortAsc", desc: "d.sortD", actions: (t) => [{ tool: "sort_range", range: t.ref, by: [{ column: t.cell.replace(/\d+/g, ""), ascending: true }], has_headers: true }] },
  { id: "sortDesc", name: "d.sortDesc", desc: "d.sortD", actions: (t) => [{ tool: "sort_range", range: t.ref, by: [{ column: t.cell.replace(/\d+/g, ""), ascending: false }], has_headers: true }] },
  { id: "dedupe", name: "d.dedupe", desc: "d.dedupeD", actions: (t) => [{ tool: "remove_duplicates", range: t.ref, has_headers: true }] },
];

const CLEAN: FormatOp[] = [
  { id: "trim", name: "c.trim", desc: "c.trimD", clean: "trim" },
  { id: "toNumber", name: "c.toNumber", desc: "c.toNumberD", clean: "toNumber" },
  { id: "proper", name: "c.proper", desc: "c.properD", clean: "proper" },
  { id: "upper", name: "c.upper", desc: "c.upperD", clean: "upper" },
  { id: "lower", name: "c.lower", desc: "c.lowerD", clean: "lower" },
  { id: "lineBreaks", name: "c.lineBreaks", desc: "c.lineBreaksD", clean: "lineBreaks" },
  { id: "fillDown", name: "c.fillDown", desc: "c.fillDownD", clean: "fillDown" },
];

export const FORMAT_GROUPS: { title: XkKey; tone: string; ops: FormatOp[] }[] = [
  { title: "g.numbers", tone: "g-create", ops: NUMBERS },
  { title: "g.style", tone: "g-edit", ops: STYLE },
  { title: "g.analyze", tone: "g-create", ops: ANALYZE },
  { title: "g.data", tone: "g-edit", ops: DATA },
  { title: "g.clean", tone: "g-fix", ops: CLEAN },
];
