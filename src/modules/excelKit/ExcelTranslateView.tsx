import { useRef, useState } from "react";
import { ArrowCounterClockwise, ArrowRight, CheckCircle, CircleNotch, Stop, Translate, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { useActivityLog } from "../../services/history/useHistory";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { batchItems, translateTexts } from "../../services/ai/textApi";
import { readTextCells, writeTextCells, type CellScope, type TextCell } from "../../services/office/excelReview";
import { languageLabelKey, TRANSLATION_LANGUAGES, type SourceLanguage, type TranslationLanguage } from "../translation/languages";
import { GlossaryCard } from "../translation/GlossaryCard";
import { ScopePicker } from "../excelReview/ScopePicker";
import { useXk } from "./texts";

/** Translating the text cells of the selection, the sheet or the workbook, in place, with Undo. */
export function ExcelTranslateView({ onOpenAccount }: { onOpenAccount?: () => void }) {
  const x = useXk();
  const { t, locale } = useI18n();
  const { user } = useAuth();
  const log = useActivityLog("excel");
  const describe = useDescribeProblem();
  const [scope, setScope] = useState<CellScope>("selection");
  const [source, setSource] = useState<SourceLanguage>("auto");
  const [target, setTarget] = useState<TranslationLanguage>(locale === "ru" ? "uz" : locale === "en" ? "uz" : "ru");
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [problem, setProblem] = useState<Problem>(null);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  const [undo, setUndo] = useState<(TextCell & { next: string })[] | null>(null);
  const abortRef = useRef<AbortController | null>(null);

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    setNote(null);
    let cells: TextCell[];
    try {
      cells = (await readTextCells(scope)).filter((c) => /\p{L}/u.test(c.text));
    } catch (err) {
      setNote({ ok: false, text: x(err instanceof Error && err.message === "too many cells" ? "err.tooMany" : "err.excel") });
      return;
    }
    if (!cells.length) {
      setNote({ ok: false, text: x("tr.noText") });
      return;
    }
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    const batches = batchItems(cells, (c) => c.text.length);
    setProgress({ done: 0, total: cells.length });
    const changes: (TextCell & { next: string })[] = [];
    try {
      let done = 0;
      for (const batch of batches) {
        const out = await translateTexts({ texts: batch.map((c) => c.text), source, target, lang: locale, signal: ctrl.signal });
        batch.forEach((c, i) => {
          const next = out[i] ?? c.text;
          if (next.trim() && next !== c.text) changes.push({ ...c, next });
        });
        done += batch.length;
        setProgress({ done, total: cells.length });
      }
    } catch (err) {
      if (!ctrl.signal.aborted) setProblem(describe(err));
      if (!changes.length) {
        setProgress(null);
        return;
      }
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
    }
    try {
      const ok = await writeTextCells(changes);
      const written = changes.filter((_, i) => ok[i]);
      setUndo(written.map((c) => ({ ...c, text: c.next, next: c.text })));
      setNote({ ok: true, text: x("tr.done", { count: written.length }) });
      const lang = (c: SourceLanguage) => (c === "auto" ? t("tr.autoShort") : t(languageLabelKey(c)));
      if (written.length) log({
        kind: "cellsTranslate", label: `${lang(source)} → ${lang(target)} · ${t("hist.label.cells", { count: written.length })}`,
        output: written.map((c) => `${c.text} → ${c.next}`).join("\n"),
      });
    } catch {
      setNote({ ok: false, text: x("err.excel") });
    } finally {
      setProgress(null);
    }
  };

  const restore = async () => {
    if (!undo) return;
    try {
      await writeTextCells(undo);
      setUndo(null);
      setNote({ ok: true, text: x("undone") });
    } catch {
      setNote({ ok: false, text: x("err.excel") });
    }
  };

  const busy = progress !== null;
  const sources: SourceLanguage[] = ["auto", ...TRANSLATION_LANGUAGES];

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><Translate size={26} weight="duotone" /></span>
        <span className="tr-greet"><Translate size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("tr.title")} <em>{x("tr.titleEm")}</em></h2>
        <p className="tr-sub">{x("tr.sub")}</p>
      </section>

      <section className="tr-card">
        <span className="tc-label">{x("tr.where")}</span>
        <ScopePicker value={scope} onChange={setScope} disabled={busy} />
        <span className="tc-label">{x("tr.from")}</span>
        <div className="xk-chips">
          {sources.map((l) => (
            <button key={l} type="button" disabled={busy} className={source === l ? "btn primary sm" : "tr-chip"} onClick={() => setSource(l)}>
              {l === "auto" ? x("tr.auto") : t(languageLabelKey(l))}
            </button>
          ))}
        </div>
        <span className="tc-label">{x("tr.to")} <ArrowRight size={11} weight="bold" /></span>
        <div className="xk-chips">
          {TRANSLATION_LANGUAGES.map((l) => (
            <button key={l} type="button" disabled={busy} className={target === l ? "btn primary sm" : "tr-chip"} onClick={() => setTarget(l)}>
              {t(languageLabelKey(l))}
            </button>
          ))}
        </div>

        <AiProblem problem={problem} onOpenAccount={onOpenAccount} />

        {busy ? (
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}>
            <Stop size={18} weight="fill" />{x("tr.running", { done: progress.done, total: progress.total })}
          </button>
        ) : (
          <button type="button" className="tr-go" disabled={source === target} onClick={() => void run()}>
            {busy ? <CircleNotch size={18} className="au-spin" /> : <Translate size={18} weight="bold" />}{x("tr.run")}
          </button>
        )}
        {note ? (
          <div className={`tl-notice ${note.ok ? "ok" : "error"}`} role="status">
            {note.ok ? <CheckCircle size={16} weight="fill" /> : <WarningCircle size={16} weight="fill" />}<span>{note.text}</span>
          </div>
        ) : null}
        {undo?.length ? (
          <button type="button" className="tr-chip" onClick={() => void restore()}><ArrowCounterClockwise size={13} weight="bold" />{x("undo")}</button>
        ) : null}
        <p className="sp-hint">{x("tr.note")}</p>
      </section>

      <GlossaryCard />
    </div>
  );
}
