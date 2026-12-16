import { useState } from "react";
import { ArrowCounterClockwise, CheckCircle, CircleNotch, TextAa, Translate, WarningCircle } from "@phosphor-icons/react";
import { convert, detectScript, WORD, type Script } from "../transliteration/alifbo";
import { readTextCells, writeTextCells, type CellScope, type TextCell } from "../../services/office/excelReview";
import { ScopePicker } from "./ScopePicker";
import { useXr } from "./texts";

/** A cell's text in another script, word by word, so a cell that mixes scripts comes out whole. */
export const toScript = (text: string, to: Script) => text.replace(WORD, (w) => convert(w, detectScript(w), to));

/** Cyrillic ↔ Latin ↔ new Latin for text cells; formulas, numbers and dates are never touched. */
export function ExcelTranslitView() {
  const x = useXr();
  const [scope, setScope] = useState<CellScope>("selection");
  const [to, setTo] = useState<Script>("old");
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  /** The cells as they were before the last conversion, for Undo. */
  const [undo, setUndo] = useState<(TextCell & { next: string })[] | null>(null);

  const run = async () => {
    setBusy(true);
    setNote(null);
    try {
      const cells = await readTextCells(scope);
      const changes = cells.map((c) => ({ ...c, next: toScript(c.text, to) })).filter((c) => c.next !== c.text);
      if (!changes.length) {
        setNote({ ok: false, text: x(cells.length ? "tl.nothing" : "noText") });
        return;
      }
      const ok = await writeTextCells(changes);
      const done = changes.filter((_, i) => ok[i]);
      setUndo(done.map((c) => ({ ...c, text: c.next, next: c.text })));
      setNote({ ok: true, text: x("tl.done", { count: done.length }) });
    } catch (err) {
      setNote({ ok: false, text: x(err instanceof Error && err.message === "too many cells" ? "err.tooMany" : "err.excel") });
    } finally {
      setBusy(false);
    }
  };

  const restore = async () => {
    if (!undo) return;
    setBusy(true);
    try {
      await writeTextCells(undo);
      setUndo(null);
      setNote({ ok: true, text: x("undone") });
    } catch {
      setNote({ ok: false, text: x("err.excel") });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><TextAa size={26} weight="duotone" /></span>
        <span className="tr-greet"><Translate size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("tl.title")} <em>{x("tl.titleEm")}</em></h2>
        <p className="tr-sub">{x("tl.sub")}</p>
      </section>

      <section className="tr-card">
        <ScopePicker value={scope} onChange={setScope} disabled={busy} />
        <span className="tc-label">{x("tl.to")}</span>
        <div role="radiogroup" style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
          {(["old", "new", "cyr"] as const).map((s) => (
            <button key={s} type="button" role="radio" aria-checked={to === s} disabled={busy}
              className={to === s ? "btn primary sm" : "tr-chip"} onClick={() => setTo(s)}>{x(`tl.${s}`)}</button>
          ))}
        </div>
        <button type="button" className="tr-go" disabled={busy} onClick={() => void run()}>
          {busy ? <CircleNotch size={18} className="au-spin" /> : <TextAa size={18} weight="bold" />}{x("tl.run")}
        </button>
        {note ? (
          <div className={`tl-notice ${note.ok ? "ok" : "error"}`} role="status">
            {note.ok ? <CheckCircle size={16} weight="fill" /> : <WarningCircle size={16} weight="fill" />}<span>{note.text}</span>
          </div>
        ) : null}
        {undo?.length ? (
          <button type="button" className="tr-chip" disabled={busy} onClick={() => void restore()}>
            <ArrowCounterClockwise size={13} weight="bold" />{x("undo")}
          </button>
        ) : null}
        <p className="sp-hint">{x("undoNote")}</p>
      </section>
    </div>
  );
}
