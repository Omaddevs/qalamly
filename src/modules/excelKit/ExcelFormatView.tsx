import { useState, type ReactNode } from "react";
import type { Icon } from "@phosphor-icons/react";
import {
  ArrowCounterClockwise, ArrowsInLineHorizontal, ArrowsOutLineHorizontal, Broom, CalendarBlank, ChartBar, CheckCircle,
  CircleNotch, Coins, Copy, CurrencyDollar, Eraser, GridFour, Hash, ListNumbers, PaintBrush, Percent, PushPin,
  Rows, SortAscending, SortDescending, Stack, Table, TextAa, TextAlignCenter, TextT, Thermometer, TrendUp,
  WarningCircle, Wrench,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { applyExcelActions, type UndoStep } from "../../services/office/excelActions";
import { transformSelection, undoSteps, workRange } from "../../services/office/excelCells";
import { cleanValue, fillDownGrid } from "./cleanup";
import { FORMAT_GROUPS, type FormatOp } from "./formatOps";
import { useXk } from "./texts";

const ICONS: Record<string, Icon> = {
  som: Coins, thousands: Hash, decimals: ListNumbers, usd: CurrencyDollar, percent: Percent, date: CalendarBlank, text: TextT, table: Table, report: PaintBrush, header: TextAa, borders: GridFour, autofit: ArrowsOutLineHorizontal, center: TextAlignCenter, wrap: ArrowsInLineHorizontal, freeze: PushPin, clearFormat: Eraser, bars: ChartBar, scale: Thermometer, top: TrendUp, dups: Copy, cfClear: Eraser, sortAsc: SortAscending, sortDesc: SortDescending, dedupe: Stack, trim: Broom, toNumber: Hash, proper: TextAa, upper: TextAa, lower: TextAa, lineBreaks: Rows, fillDown: Rows,
};

/** Formatting and cleaning in Excel: one click on the selection (or the table around the active cell), each with Undo. */
export function ExcelFormatView() {
  const x = useXk();
  const { locale } = useI18n();
  const [busy, setBusy] = useState<string | null>(null);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  const [undo, setUndo] = useState<UndoStep[] | null>(null);

  const run = async (op: FormatOp) => {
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
        {FORMAT_GROUPS.map((g) => (
          <div key={g.title} className={`wr-group ${g.tone}`}>
            <div className="wr-group-title">{x(g.title)}</div>
            <div className="wr-ops">
              {g.ops.map((op) => (
                <OpButton key={op.id} icon={ICONS[op.id] as Icon} name={x(op.name)} desc={x(op.desc)} busy={busy === op.id} disabled={!!busy} onClick={() => void run(op)} />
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
