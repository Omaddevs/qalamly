import { useState } from "react";
import {
  ArrowsClockwise, ArrowsOut, BoundingBox, Checks, ImageSquare, LinkSimple, ListNumbers, Note, TextT, ChatCircleText, CheckCircle, CircleNotch, Eraser, FileText, Layout, ListBullets, MagicWand,
  Columns, PencilSimpleLine, Rows, Scissors, SquaresFour, Table, TextAa, TextHOne, Trash, WarningCircle,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import type { ActionResult, Target, WordAction } from "../../services/office/wordActions";

type T = ReturnType<typeof useI18n>["t"];

const ICON: Record<WordAction["tool"], Icon> = {
  insert_content: PencilSimpleLine, replace_text: ArrowsClockwise, format_text: TextAa, apply_style: TextHOne,
  format_tables: Table, page_setup: Layout, header_footer: Rows, insert_break: Scissors, insert_toc: ListBullets,
  add_comment: ChatCircleText, clean_up: Eraser, track_changes: FileText,
  edit_table_cells: Table, edit_table_rows: Rows, edit_table_columns: Columns, merge_table_cells: SquaresFour, delete_table: Trash,
  replace_paragraphs: PencilSimpleLine, delete_paragraphs: Trash, insert_image: ImageSquare, resize_images: ArrowsOut,
  add_footnote: Note, add_link: LinkSimple, list_level: ListNumbers, text_columns: Columns, table_borders: BoundingBox,
  insert_caption: TextT, review_changes: Checks, reply_comment: ChatCircleText, resolve_comment: CheckCircle,
};

/** "Heading1" → "Heading 1". */
const styleName = (s: string) => s.replace(/([a-z])([A-Z0-9])/g, "$1 $2");
const quote = (s: string) => `«${s.length > 40 ? `${s.slice(0, 40)}…` : s}»`;

function target(t: T, x: Target): string {
  switch (x.type) {
    case "selection": return t("chat.act.t.selection");
    case "document": return t("chat.act.t.document");
    // Outline numbers start at 0; people count from 1.
    case "paragraphs": return x.from === x.to ? t("chat.act.t.paragraph", { n: x.from + 1 }) : t("chat.act.t.paragraphs", { from: x.from + 1, to: x.to + 1 });
    case "text": return quote(x.text);
    case "style": return t("chat.act.t.style", { style: styleName(x.style) });
  }
}

/** A short, human description of an action. */
export function describeAction(t: T, a: WordAction): string {
  switch (a.tool) {
    case "insert_content": return t(`chat.act.insert.${a.position}` as MessageKey, { n: (a.paragraph ?? 0) + 1 });
    case "replace_text": return a.replace ? t("chat.act.replace", { find: quote(a.find), replace: quote(a.replace) }) : t("chat.act.delete", { find: quote(a.find) });
    case "format_text": return t("chat.act.format", { target: target(t, a.target) });
    case "apply_style": return t("chat.act.style", { style: styleName(a.style), target: target(t, a.target) });
    case "format_tables": return a.which === "table" ? t("chat.act.tableFormat", { n: a.table ?? "?" }) : t("chat.act.tables");
    case "page_setup": return t("chat.act.page");
    case "header_footer": return t(a.page_numbers && a.page_numbers !== "none" ? "chat.act.pageNumbers" : "chat.act.headerFooter");
    case "insert_break": return t(a.kind === "page" ? "chat.act.pageBreak" : "chat.act.sectionBreak");
    case "insert_toc": return t("chat.act.toc");
    case "add_comment": return t("chat.act.comment", { find: quote(a.find) });
    case "clean_up": return t("chat.act.cleanup");
    case "track_changes": return t(a.on ? "chat.act.trackOn" : "chat.act.trackOff");
    case "edit_table_cells": return t("chat.act.tableCells", { n: a.table, count: a.cells.length });
    case "edit_table_rows": return t(a.action === "insert" ? "chat.act.tableRowsInsert" : "chat.act.tableRowsDelete", { n: a.table });
    case "edit_table_columns": return t(a.action === "insert" ? "chat.act.tableColsInsert" : "chat.act.tableColsDelete", { n: a.table });
    case "merge_table_cells": return t("chat.act.tableMerge", { n: a.table });
    case "delete_table": return t("chat.act.tableDelete", { n: a.table });
    case "replace_paragraphs": return t("chat.act.replaceParagraphs", { target: target(t, { type: "paragraphs", from: a.from, to: a.to }) });
    case "delete_paragraphs": return t("chat.act.deleteParagraphs", { target: target(t, { type: "paragraphs", from: a.from, to: a.to }) });
    case "insert_image": return t("chat.act.image", { name: a.image });
    case "resize_images": return t("chat.act.resizeImages");
    case "add_footnote": return t("chat.act.footnote", { find: quote(a.find) });
    case "add_link": return t("chat.act.link", { find: quote(a.find) });
    case "list_level": return t("chat.act.listLevel", { level: a.level, target: target(t, a.target) });
    case "text_columns": return t("chat.act.columns", { count: a.count });
    case "table_borders": return t("chat.act.tableBorders", { n: a.table });
    case "insert_caption": return t("chat.act.caption", { text: quote(a.text.replace(/#/g, "1")) });
    case "review_changes": return t(a.action === "accept_all" ? "chat.act.acceptAll" : "chat.act.rejectAll");
    case "reply_comment": return t("chat.act.replyComment", { n: a.comment });
    case "resolve_comment": return t("chat.act.resolveComment", { n: a.comment });
  }
}

function resultText(t: T, r: ActionResult): string {
  if (r.ok) return r.count !== undefined ? t("chat.act.doneCount", { count: r.count }) : t("chat.act.done");
  return t(`chat.act.err.${r.error ?? "failed"}` as MessageKey);
}

/** The document changes an answer proposes, with the Apply button and, after it, the result of each one. */
export function ActionsCard({ actions, results, inWord, onApply }: {
  actions: readonly WordAction[];
  results?: readonly ActionResult[];
  inWord: boolean;
  onApply: () => Promise<void>;
}) {
  const { t } = useI18n();
  const [busy, setBusy] = useState(false);
  const ok = results?.filter((r) => r.ok).length ?? 0;
  const apply = async () => {
    setBusy(true);
    try {
      await onApply();
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="chat-acts">
      <div className="chat-acts-head"><MagicWand size={14} weight="fill" />{t("chat.act.title", { count: actions.length })}</div>
      <ol className="chat-acts-list">
        {actions.map((a, i) => {
          const Ic = ICON[a.tool];
          const r = results?.[i];
          return (
            <li key={i} className={r ? (r.ok ? "ok" : "fail") : undefined}>
              <span className="chat-acts-ic">{r ? (r.ok ? <CheckCircle size={14} weight="fill" /> : <WarningCircle size={14} weight="fill" />) : <Ic size={14} weight="bold" />}</span>
              <span className="chat-acts-text">
                {describeAction(t, a)}
                {r ? <i>{resultText(t, r)}</i> : null}
              </span>
            </li>
          );
        })}
      </ol>
      {results ? (
        <div className="chat-acts-foot">
          <span>{t("chat.act.applied", { ok, total: actions.length })}</span>
          <span className="chat-acts-hint">{t("chat.act.undo")}</span>
        </div>
      ) : (
        <button type="button" className="btn primary sm chat-acts-apply" disabled={!inWord || busy} onClick={() => void apply()}
          title={inWord ? undefined : t("tl.notInWord")}>
          {busy ? <CircleNotch size={14} weight="bold" className="au-spin" /> : <CheckCircle size={14} weight="fill" />}
          {busy ? t("chat.act.applying") : t("chat.act.apply")}
        </button>
      )}
    </div>
  );
}
