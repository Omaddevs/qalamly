import { useState } from "react";
import {
  ArrowCounterClockwise, ArrowsClockwise, ArrowsLeftRight, ArrowsOut, ChartBar, ChatCircleText, CheckCircle, CircleNotch, Copy,
  CursorClick, Eraser, Eye, FileXls, Funnel, GridFour, ImageSquare, LinkSimple, Lock, MagicWand, Palette, PencilSimpleLine,
  Printer, Rows, SortAscending, SquaresFour, Table, Tag, TextAa, TextAlignCenter, Trash, TreeStructure, WarningCircle, Function,
  CheckSquare, PaintBucket, Snowflake, Plus,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { sheetsDeleted, type ExcelAction, type ExcelActionResult, type ExcelTool } from "../../services/office/excelActions";

type T = ReturnType<typeof useI18n>["t"];

const ICON: Record<ExcelTool, Icon> = {
  write_cells: PencilSimpleLine, fill_formula: Function, clear_range: Eraser, insert_cells: Plus, delete_cells: Trash,
  copy_range: Copy, move_range: ArrowsLeftRight, autofill: ArrowsOut, sort_range: SortAscending, filter_range: Funnel,
  remove_duplicates: SquaresFour, find_replace: ArrowsClockwise, transliterate: TextAa, format_cells: Palette,
  set_borders: GridFour, merge_cells: TextAlignCenter, rows_columns: Rows, conditional_format: PaintBucket,
  data_validation: CheckSquare, freeze_panes: Snowflake, create_table: Table, edit_table: Table, create_chart: ChartBar,
  edit_chart: ChartBar, create_pivot: TreeStructure, manage_sheet: FileXls, define_name: Tag, add_comment: ChatCircleText,
  set_hyperlink: LinkSimple, group_rows_columns: Rows, protect_sheet: Lock, page_layout: Printer, sheet_view: Eye,
  insert_image: ImageSquare, select_range: CursorClick,
};

const short = (s: string) => (s.length > 40 ? `${s.slice(0, 40)}…` : s);
const quote = (s: string) => `«${short(s)}»`;

/** A short, human description of a workbook action. */
export function describeExcelAction(t: T, a: ExcelAction): string {
  const key = (k: string) => `chat.xa.${k}` as MessageKey;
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
    case "manage_sheet": return t(key(`sheet.${a.action}`), { name: a.action === "rename" || a.action === "copy" ? `${a.sheet} → ${a.new_name ?? ""}` : a.sheet });
    case "define_name": return t(key(a.tool), { name: a.name });
    case "add_comment":
    case "set_hyperlink": return t(key(a.tool), { range: short(a.cell) });
    case "protect_sheet": return t(key(a.protect ? "protect_sheet" : "unprotect"));
    case "freeze_panes":
    case "page_layout":
    case "sheet_view": return t(key(a.tool));
    case "insert_image": return t(key(a.tool), { name: a.image });
    default: return t(key(a.tool), { range: short(a.range) });
  }
}

function resultText(t: T, r: ExcelActionResult): string {
  if (r.ok) return r.count !== undefined ? t("chat.act.doneCount", { count: r.count }) : t("chat.act.done");
  return r.error === "unsupported" ? t("chat.xa.err.unsupported") : t(`chat.act.err.${r.error ?? "failed"}` as MessageKey);
}

/**
 * The workbook changes of an answer. They are made as soon as the answer ends; the card shows the
 * result of each one and, when all of them can be undone, an Undo button. An answer that deletes a sheet
 * waits here until the user confirms it.
 */
export function ExcelActionsCard({ actions, results, inExcel, applying, canUndo, undone, onApply, onUndo }: {
  actions: readonly ExcelAction[];
  results?: readonly ExcelActionResult[];
  inExcel: boolean;
  /** The answer is still being written or its changes are being made. */
  applying?: boolean;
  canUndo: boolean;
  undone?: boolean;
  onApply: () => Promise<void>;
  onUndo: () => Promise<void>;
}) {
  const { t } = useI18n();
  const [busy, setBusy] = useState(false);
  const ok = results?.filter((r) => r.ok).length ?? 0;
  const run = async (job: () => Promise<void>) => {
    setBusy(true);
    try {
      await job();
    } finally {
      setBusy(false);
    }
  };
  const working = busy || !!applying;
  const deleting = sheetsDeleted(actions);
  return (
    <div className="chat-acts">
      <div className="chat-acts-head"><MagicWand size={14} weight="fill" />{t("chat.xa.title", { count: actions.length })}</div>
      <ol className="chat-acts-list">
        {actions.map((a, i) => {
          const Ic = ICON[a.tool] ?? PencilSimpleLine;
          const r = results?.[i];
          return (
            <li key={i} className={r ? (r.ok ? "ok" : "fail") : undefined} title={r && !r.ok ? r.detail : undefined}>
              <span className="chat-acts-ic">{r ? (r.ok ? <CheckCircle size={14} weight="fill" /> : <WarningCircle size={14} weight="fill" />) : <Ic size={14} weight="bold" />}</span>
              <span className="chat-acts-text">
                {describeExcelAction(t, a)}
                {r ? <i>{resultText(t, r)}</i> : null}
              </span>
            </li>
          );
        })}
      </ol>
      {results ? (
        <div className="chat-acts-foot">
          <span>{t("chat.act.applied", { ok, total: actions.length })}</span>
          {undone ? <span className="chat-acts-hint">{t("chat.xa.undone")}</span>
            : ok === 0 ? null
            : canUndo ? (
              <>
                <span className="chat-acts-hint">{t("chat.xa.undoHint")}</span>
                <div className="chat-acts-review">
                  <button type="button" className="btn sm" disabled={busy} onClick={() => void run(onUndo)}>
                    {busy ? <CircleNotch size={14} weight="bold" className="au-spin" /> : <ArrowCounterClockwise size={14} weight="bold" />}
                    {t("chat.xa.undo")}
                  </button>
                </div>
              </>
            )
            : <span className="chat-acts-hint">{t("chat.xa.noUndo")}</span>}
        </div>
      ) : applying ? (
        <div className="chat-acts-foot"><span className="chat-acts-hint"><CircleNotch size={12} weight="bold" className="au-spin" /> {t("chat.act.applying")}</span></div>
      ) : (
        <>
          {deleting.length ? (
            <div className="chat-acts-warn">
              <WarningCircle size={14} weight="fill" />
              <span>{t("chat.xa.confirmDelete", { names: deleting.map(quote).join(", ") })}</span>
            </div>
          ) : null}
          <button type="button" className={`btn primary sm chat-acts-apply${deleting.length ? " danger" : ""}`}
            disabled={!inExcel || working} onClick={() => void run(onApply)}>
            {working ? <CircleNotch size={14} weight="bold" className="au-spin" /> : deleting.length ? <Trash size={14} weight="bold" /> : <CheckCircle size={14} weight="fill" />}
            {working ? t("chat.act.applying") : deleting.length ? t("chat.xa.applyDelete") : t("chat.xa.apply")}
          </button>
        </>
      )}
    </div>
  );
}
