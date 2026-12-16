import { useState } from "react";
import type { Icon } from "@phosphor-icons/react";
import {
  ArrowCounterClockwise, Bank, CalendarCheck, ChartLineUp, CheckCircle, CircleNotch, ClipboardText, Layout, ListChecks,
  Package, Receipt, Users, Wallet, WarningCircle,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { applyExcelActions, undoExcelActions } from "../../services/office/excelActions";
import { listSheets } from "../../services/office/excelReview";
import { freeSheetName, templateActions, templateDesc, templateName, templateSheet, TEMPLATES, type TemplateId } from "./excelTemplates";
import { useXk } from "./texts";

const ICONS: Record<TemplateId, Icon> = {
  budget: Wallet, invoice: Receipt, payroll: Users, inventory: Package, attendance: CalendarCheck, loan: Bank, tasks: ListChecks, sales: ChartLineUp,
};

/** Ready-made workbooks: each one is built on a new sheet, with formulas, and can be removed in one click. */
export function ExcelTemplatesView() {
  const x = useXk();
  const { locale } = useI18n();
  const [busy, setBusy] = useState<TemplateId | null>(null);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  /** The sheet the last template made, to remove it again. */
  const [made, setMade] = useState<string | null>(null);

  const create = async (id: TemplateId) => {
    const info = TEMPLATES.find((t) => t.id === id);
    if (!info) return;
    setBusy(id);
    setNote(null);
    try {
      const { names } = await listSheets();
      const sheet = freeSheetName(templateSheet(info, locale), names);
      const res = await applyExcelActions(templateActions(id, locale, sheet));
      if (!res.results[0]?.ok) throw new Error(res.results[0]?.detail ?? "sheet");
      const failed = res.results.filter((r) => !r.ok).length;
      setMade(sheet);
      setNote({ ok: true, text: failed ? x("tp.partly", { sheet, count: failed }) : x("tp.done", { sheet }) });
    } catch {
      setNote({ ok: false, text: x("err.excel") });
    } finally {
      setBusy(null);
    }
  };

  const remove = async () => {
    if (!made) return;
    try {
      await undoExcelActions([{ kind: "deleteSheet", name: made }]);
      setNote({ ok: true, text: x("tp.removed", { sheet: made }) });
      setMade(null);
    } catch {
      setNote({ ok: false, text: x("err.excel") });
    }
  };

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><Layout size={26} weight="duotone" /></span>
        <span className="tr-greet"><ClipboardText size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("tp.title")} <em>{x("tp.titleEm")}</em></h2>
        <p className="tr-sub">{x("tp.sub")}</p>
      </section>

      {note ? (
        <div className="xk-float">
          <div className={`tl-notice ${note.ok ? "ok" : "error"}`} role="status">
            {note.ok ? <CheckCircle size={16} weight="fill" /> : <WarningCircle size={16} weight="fill" />}
            <span>{note.text}</span>
            {made && note.ok ? (
              <button type="button" className="tr-chip" onClick={() => void remove()}><ArrowCounterClockwise size={13} weight="bold" />{x("tp.remove")}</button>
            ) : null}
          </div>
        </div>
      ) : null}

      <section className="tr-card">
        <div className="xk-tpls">
          {TEMPLATES.map((t) => {
            const Ic = ICONS[t.id];
            return (
              <button key={t.id} type="button" className="xk-tpl" disabled={!!busy} onClick={() => void create(t.id)}>
                <span className="xk-tpl-ic">{busy === t.id ? <CircleNotch size={20} className="au-spin" /> : <Ic size={20} weight="duotone" />}</span>
                <span className="xk-tpl-text">
                  <span className="xk-tpl-name">{templateName(t, locale)}</span>
                  <span className="xk-tpl-desc">{templateDesc(t, locale)}</span>
                </span>
              </button>
            );
          })}
        </div>
        <p className="sp-hint">{x("tp.hint")}</p>
      </section>
    </div>
  );
}
