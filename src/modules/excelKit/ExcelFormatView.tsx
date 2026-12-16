import { useState, type ReactNode } from "react";
import type { Icon } from "@phosphor-icons/react";
import {
  ArrowCounterClockwise, ArrowsInLineHorizontal, ArrowsOutLineHorizontal, Broom, CalendarBlank, ChartBar, CheckCircle,
  CircleNotch, Coins, Copy, CurrencyDollar, Eraser, GridFour, Hash, ListNumbers, PaintBrush, Percent, PushPin,
  Rows, SortAscending, SortDescending, Stack, Table, TextAa, TextAlignCenter, TextT, Thermometer, TrendUp,
  WarningCircle, Wrench,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { applyExcelActions, type ExcelAction, type UndoStep } from "../../services/office/excelActions";
import { transformSelection, undoSteps, workRange } from "../../services/office/excelCells";
import { cellPos } from "../../services/office/excelCells";
import { columnLetter } from "../../services/office/excelWorkbook";
import { cleanValue, fillDownGrid, type CleanOp } from "./cleanup";
import { useXk, type XkKey } from "./texts";

type Target = Awaited<ReturnType<typeof workRange>>;

interface Op {
  id: string;
  icon: Icon;
  name: XkKey;
  desc: XkKey;
  /** The workbook actions for the range (format tools), or a cleaning step (clean tools). */
  actions?: (t: Target, lang: string) => ExcelAction[];
  clean?: CleanOp;
}

const SOM: Record<string, string> = { uz: '#,##0 "soʻm"', ru: '#,##0 "сум"', en: '#,##0 "UZS"' };

const fmt = (number_format: string) => (t: Target): ExcelAction[] => [{ tool: "format_cells", range: t.ref, number_format }];

/** The first row of the range, as a reference. */
const headerOf = (t: Target) => {
  const [a] = t.address.split(":");
  const { row, col } = cellPos(a ?? "A1");
  return `${t.ref.slice(0, t.ref.lastIndexOf("!") + 1)}${columnLetter(col)}${row + 1}:${columnLetter(col + t.columns - 1)}${row + 1}`;
};

const NUMBERS: Op[] = [
  { id: "som", icon: Coins, name: "f.som", desc: "f.somD", actions: (t, lang) => [{ tool: "format_cells", range: t.ref, number_format: SOM[lang] ?? (SOM.uz as string), align: "right" }] },
  { id: "thousands", icon: Hash, name: "f.thousands", desc: "f.thousandsD", actions: fmt("#,##0") },
  { id: "decimals", icon: ListNumbers, name: "f.decimals", desc: "f.decimalsD", actions: fmt("#,##0.00") },
  { id: "usd", icon: CurrencyDollar, name: "f.usd", desc: "f.usdD", actions: fmt("$#,##0.00") },
  { id: "percent", icon: Percent, name: "f.percent", desc: "f.percentD", actions: fmt("0.0%") },
  { id: "date", icon: CalendarBlank, name: "f.date", desc: "f.dateD", actions: fmt("dd.mm.yyyy") },
  { id: "text", icon: TextT, name: "f.text", desc: "f.textD", actions: fmt("@") },
];

const STYLE: Op[] = [
  { id: "table", icon: Table, name: "s.table", desc: "s.tableD", actions: (t) => [
    { tool: "create_table", range: t.ref, has_headers: true, style: "TableStyleMedium2" },
    { tool: "rows_columns", range: t.ref, autofit: "columns" },
  ] },
  { id: "report", icon: PaintBrush, name: "s.report", desc: "s.reportD", actions: (t) => [
    { tool: "format_cells", range: headerOf(t), font: { bold: true, color: "#FFFFFF" }, fill: "#1F4E78", align: "center", valign: "middle", wrap: true },
    { tool: "set_borders", range: t.ref, where: "all", style: "thin", color: "#BFBFBF" },
    { tool: "rows_columns", range: t.ref, autofit: "columns" },
  ] },
  { id: "header", icon: TextAa, name: "s.header", desc: "s.headerD", actions: (t) => [
    { tool: "format_cells", range: headerOf(t), font: { bold: true }, fill: "#E7EEF7", align: "center" },
  ] },
  { id: "borders", icon: GridFour, name: "s.borders", desc: "s.bordersD", actions: (t) => [{ tool: "set_borders", range: t.ref, where: "all", style: "thin" }] },
  { id: "autofit", icon: ArrowsOutLineHorizontal, name: "s.autofit", desc: "s.autofitD", actions: (t) => [{ tool: "rows_columns", range: t.ref, autofit: "both" }] },
  { id: "center", icon: TextAlignCenter, name: "s.center", desc: "s.centerD", actions: (t) => [{ tool: "format_cells", range: t.ref, align: "center", valign: "middle" }] },
  { id: "wrap", icon: ArrowsInLineHorizontal, name: "s.wrap", desc: "s.wrapD", actions: (t) => [{ tool: "format_cells", range: t.ref, wrap: true, valign: "top" }] },
  { id: "freeze", icon: PushPin, name: "s.freeze", desc: "s.freezeD", actions: (t) => {
    const { row } = cellPos(t.address.split(":")[0] ?? "A1");
    return [{ tool: "freeze_panes", sheet: t.sheet, rows: row + 1, columns: 0 }];
  } },
  { id: "clearFormat", icon: Eraser, name: "s.clear", desc: "s.clearD", actions: (t) => [{ tool: "clear_range", range: t.ref, what: "formats" }] },
];

const ANALYZE: Op[] = [
  { id: "bars", icon: ChartBar, name: "a.bars", desc: "a.barsD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "data_bar", color: "#5B9BD5" }] },
  { id: "scale", icon: Thermometer, name: "a.scale", desc: "a.scaleD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "color_scale", colors: ["#F8696B", "#FFEB84", "#63BE7B"] }] },
  { id: "top", icon: TrendUp, name: "a.top", desc: "a.topD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "top_bottom", rank: 10, style: { fill: "#C6EFCE", font_color: "#006100" } }] },
  { id: "dups", icon: Copy, name: "a.dups", desc: "a.dupsD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "duplicates", style: { fill: "#FFC7CE", font_color: "#9C0006" } }] },
  { id: "cfClear", icon: Eraser, name: "a.clear", desc: "a.clearD", actions: (t) => [{ tool: "conditional_format", range: t.ref, type: "clear" }] },
];

const DATA: Op[] = [
  { id: "sortAsc", icon: SortAscending, name: "d.sortAsc", desc: "d.sortD", actions: (t) => [{ tool: "sort_range", range: t.ref, by: [{ column: t.cell.replace(/\d+/g, ""), ascending: true }], has_headers: true }] },
  { id: "sortDesc", icon: SortDescending, name: "d.sortDesc", desc: "d.sortD", actions: (t) => [{ tool: "sort_range", range: t.ref, by: [{ column: t.cell.replace(/\d+/g, ""), ascending: false }], has_headers: true }] },
  { id: "dedupe", icon: Stack, name: "d.dedupe", desc: "d.dedupeD", actions: (t) => [{ tool: "remove_duplicates", range: t.ref, has_headers: true }] },
];

const CLEAN: Op[] = [
  { id: "trim", icon: Broom, name: "c.trim", desc: "c.trimD", clean: "trim" },
  { id: "toNumber", icon: Hash, name: "c.toNumber", desc: "c.toNumberD", clean: "toNumber" },
  { id: "proper", icon: TextAa, name: "c.proper", desc: "c.properD", clean: "proper" },
  { id: "upper", icon: TextAa, name: "c.upper", desc: "c.upperD", clean: "upper" },
  { id: "lower", icon: TextAa, name: "c.lower", desc: "c.lowerD", clean: "lower" },
  { id: "lineBreaks", icon: Rows, name: "c.lineBreaks", desc: "c.lineBreaksD", clean: "lineBreaks" },
  { id: "fillDown", icon: Rows, name: "c.fillDown", desc: "c.fillDownD", clean: "fillDown" },
];

const GROUPS: { title: XkKey; tone: string; ops: Op[] }[] = [
  { title: "g.numbers", tone: "g-create", ops: NUMBERS },
  { title: "g.style", tone: "g-edit", ops: STYLE },
  { title: "g.analyze", tone: "g-create", ops: ANALYZE },
  { title: "g.data", tone: "g-edit", ops: DATA },
  { title: "g.clean", tone: "g-fix", ops: CLEAN },
];

/** Formatting and cleaning in Excel: one click on the selection (or the table around the active cell), each with Undo. */
export function ExcelFormatView() {
  const x = useXk();
  const { locale } = useI18n();
  const [busy, setBusy] = useState<string | null>(null);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  const [undo, setUndo] = useState<UndoStep[] | null>(null);

  const run = async (op: Op) => {
    setBusy(op.id);
    setNote(null);
    try {
      if (op.clean) {
        const kind = op.clean;
        const out = await transformSelection((values, formulas) =>
          kind === "fillDown" ? fillDownGrid(values, formulas) : values.map((r) => r.map((v) => cleanValue(kind, v))));
        setUndo(out.count ? out.undo : null);
        setNote({ ok: out.count > 0, text: out.count ? x("done.cells", { count: out.count }) : x("done.nothing") });
        return;
      }
      const t = await workRange();
      const actions = op.actions?.(t, locale) ?? [];
      const res = await applyExcelActions(actions);
      const failed = res.results.find((r) => !r.ok);
      setUndo(res.undo);
      if (failed) setNote({ ok: false, text: `${x(failed.error === "unsupported" ? "err.unsupported" : "err.excel")}${failed.detail ? ` (${failed.detail})` : ""}` });
      else setNote({ ok: true, text: `${x("done.range", { address: t.address })}${res.undo ? "" : ` ${x("done.noUndo")}`}` });
    } catch (err) {
      setNote({ ok: false, text: x(err instanceof Error && err.message === "too many cells" ? "err.tooMany" : "err.excel") });
    } finally {
      setBusy(null);
    }
  };

  const restore = async () => {
    if (!undo) return;
    try {
      await undoSteps(undo);
      setUndo(null);
      setNote({ ok: true, text: x("undone") });
    } catch {
      setNote({ ok: false, text: x("err.excel") });
    }
  };

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><PaintBrush size={26} weight="duotone" /></span>
        <span className="tr-greet"><Wrench size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("fm.title")} <em>{x("fm.titleEm")}</em></h2>
        <p className="tr-sub">{x("fm.sub")}</p>
      </section>

      {note ? (
        <div className="xk-float">
          <div className={`tl-notice ${note.ok ? "ok" : "error"}`} role="status">
            {note.ok ? <CheckCircle size={16} weight="fill" /> : <WarningCircle size={16} weight="fill" />}
            <span>{note.text}</span>
            {undo?.length ? <button type="button" className="tr-chip" onClick={() => void restore()}><ArrowCounterClockwise size={13} weight="bold" />{x("undo")}</button> : null}
          </div>
        </div>
      ) : null}

      <section className="tr-card">
        <p className="xk-muted small">{x("fm.hint")}</p>
        {GROUPS.map((g) => (
          <div key={g.title} className={`wr-group ${g.tone}`}>
            <div className="wr-group-title">{x(g.title)}</div>
            <div className="wr-ops">
              {g.ops.map((op) => (
                <OpButton key={op.id} icon={op.icon} name={x(op.name)} desc={x(op.desc)} busy={busy === op.id} disabled={!!busy} onClick={() => void run(op)} />
              ))}
            </div>
          </div>
        ))}
        <p className="sp-hint">{x("undoNote")}</p>
      </section>
    </div>
  );
}

function OpButton({ icon: Ic, name, desc, busy, disabled, onClick }: { icon: Icon; name: string; desc: ReactNode; busy: boolean; disabled: boolean; onClick: () => void }) {
  return (
    <button type="button" className="wr-op" disabled={disabled} onClick={onClick}>
      <span className="wr-op-ic">{busy ? <CircleNotch size={16} className="au-spin" /> : <Ic size={16} weight="bold" />}</span>
      <span className="wr-op-text"><span className="wr-op-name">{name}</span><span className="wr-op-desc">{desc}</span></span>
    </button>
  );
}
