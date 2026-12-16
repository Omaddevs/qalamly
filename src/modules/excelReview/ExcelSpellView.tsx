import { useRef, useState } from "react";
import { ArrowCounterClockwise, ArrowRight, Check, CheckCircle, Checks, CircleNotch, SealCheck, SkipForward, Sparkle, Stop, TextAUnderline, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { checkParagraphs, type SpellIssue } from "../../services/ai/spellApi";
import { readTextCells, selectCell, writeTextCells, type CellScope, type TextCell } from "../../services/office/excelReview";
import { ScopePicker } from "./ScopePicker";
import { useXr } from "./texts";

/** How a cell address looks in the lists. */
export const CELL = { fontFamily: "ui-monospace, Menlo, monospace", fontSize: 11.5 } as const;

type Status = "open" | "fixed" | "skipped" | "failed";
interface Item extends SpellIssue {
  id: number;
  status: Status;
}

/** Uzbek spelling check of text cells: each mistake fixed, skipped or shown with one click. */
export function ExcelSpellView({ onOpenAccount }: { onOpenAccount?: () => void }) {
  const { locale, t } = useI18n();
  const x = useXr();
  const { user } = useAuth();
  const describe = useDescribeProblem();
  const [scope, setScope] = useState<CellScope>("sheet");
  const [items, setItems] = useState<Item[] | null>(null);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [problem, setProblem] = useState<Problem>(null);
  const [fixing, setFixing] = useState(false);
  /** Cells as read, and what each one holds now (after fixes). */
  const cellsRef = useRef<TextCell[]>([]);
  const nowRef = useRef<string[]>([]);
  /** What each fixed cell held before the first fix, for Undo. */
  const [undo, setUndo] = useState<Map<number, string>>(new Map());
  const abortRef = useRef<AbortController | null>(null);

  const checking = progress !== null;
  const open = items?.filter((i) => i.status === "open") ?? [];
  const error = (text: string) => setProblem({ kind: "error", text });

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    let cells: TextCell[];
    try {
      cells = await readTextCells(scope);
    } catch (err) {
      error(x(err instanceof Error && err.message === "too many cells" ? "err.tooMany" : "err.excel"));
      return;
    }
    if (!cells.some((c) => /\p{L}/u.test(c.text))) {
      error(x("noText"));
      return;
    }
    cellsRef.current = cells;
    nowRef.current = cells.map((c) => c.text);
    setUndo(new Map());
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setItems([]);
    setProgress({ done: 0, total: 1 });
    let next = 0;
    try {
      await checkParagraphs(cells.map((c) => c.text), {
        lang: locale, signal: ctrl.signal,
        onBatch: (found, done, total) => {
          setItems((cur) => [...(cur ?? []), ...found.map((i) => ({ ...i, id: next++, status: "open" as const }))]);
          setProgress({ done, total });
        },
      });
    } catch (err) {
      if (!ctrl.signal.aborted) setProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setProgress(null);
    }
  };

  /** Fix these mistakes: all of one cell's fixes go in one write. */
  const fix = async (list: Item[]) => {
    if (!list.length) return;
    setFixing(true);
    setProblem(null);
    try {
      const byCell = new Map<number, Item[]>();
      for (const i of list) byCell.set(i.paragraph, [...(byCell.get(i.paragraph) ?? []), i]);
      const writes = [...byCell].map(([cell, fixes]) => {
        const before = nowRef.current[cell] as string;
        const after = fixes.reduce((s, f) => s.split(f.find).join(f.replace), before);
        return { cell, fixes, before, after };
      });
      const ok = await writeTextCells(writes.map((w) => ({ ...(cellsRef.current[w.cell] as TextCell), text: w.before, next: w.after })));
      const status = new Map<number, Status>();
      const saved = new Map(undo);
      writes.forEach((w, k) => {
        if (ok[k]) {
          if (!saved.has(w.cell)) saved.set(w.cell, w.before);
          nowRef.current[w.cell] = w.after;
        }
        for (const f of w.fixes) status.set(f.id, ok[k] ? "fixed" : "failed");
      });
      setUndo(saved);
      setItems((cur) => cur?.map((i) => (status.has(i.id) ? { ...i, status: status.get(i.id) as Status } : i)) ?? null);
    } catch {
      error(x("err.excel"));
    } finally {
      setFixing(false);
    }
  };

  const restore = async () => {
    setFixing(true);
    try {
      const list = [...undo];
      await writeTextCells(list.map(([cell, was]) => ({ ...(cellsRef.current[cell] as TextCell), text: nowRef.current[cell] as string, next: was })));
      for (const [cell, was] of list) nowRef.current[cell] = was;
      setUndo(new Map());
      setItems((cur) => cur?.map((i) => (i.status === "fixed" ? { ...i, status: "open" } : i)) ?? null);
    } catch {
      error(x("err.excel"));
    } finally {
      setFixing(false);
    }
  };

  const show = (i: Item) => {
    const c = cellsRef.current[i.paragraph];
    if (c) void selectCell(c.sheet, c.address).catch(() => undefined);
  };

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><TextAUnderline size={26} weight="duotone" /></span>
        <span className="tr-greet"><SealCheck size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("sp.title")} <em>{x("sp.titleEm")}</em></h2>
        <p className="tr-sub">{x("sp.sub")}</p>
      </section>

      <section className="tr-card">
        <ScopePicker value={scope} onChange={setScope} disabled={checking || fixing} />
        <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
        {checking ? (
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}><Stop size={18} weight="fill" />{t("tpl.stop")}</button>
        ) : (
          <button type="button" className="tr-go" disabled={fixing} onClick={() => void run()}>
            <Sparkle size={18} weight="fill" />{x(items ? "sp.again" : "sp.run")}
          </button>
        )}
        {checking ? (
          <div className="sp-progress" role="status">
            <CircleNotch size={14} className="au-spin" />
            <span>{x("sp.running", { done: progress.done, total: progress.total })}</span>
            <i style={{ width: `${Math.round((progress.done / Math.max(1, progress.total)) * 100)}%` }} />
          </div>
        ) : null}
        {items && !checking && !items.length && !problem ? <div className="sp-clean"><CheckCircle size={18} weight="fill" />{x("sp.none")}</div> : null}

        {items?.length ? (
          <>
            <div className="sp-summary">
              <span>{x("sp.found", { count: items.length })}</span>
              {open.length > 1 ? (
                <button type="button" className="btn primary sm" disabled={fixing || checking} onClick={() => void fix(open)}>
                  {fixing ? <CircleNotch size={14} className="au-spin" /> : <Checks size={14} weight="bold" />}{x("sp.fixAll", { count: open.length })}
                </button>
              ) : null}
            </div>
            {undo.size ? (
              <button type="button" className="tr-chip" disabled={fixing} onClick={() => void restore()}>
                <ArrowCounterClockwise size={13} weight="bold" />{x("undo")}
              </button>
            ) : null}
            <ul className="sp-list">
              {items.map((i) => {
                const c = cellsRef.current[i.paragraph];
                return (
                  <li key={i.id} className={`sp-item ${i.status}`}>
                    <button type="button" className="sp-words" onClick={() => show(i)} title={x("sp.show")}>
                      <s>{i.find}</s><ArrowRight size={12} weight="bold" /><b>{i.replace}</b>
                    </button>
                    <div className="sp-meta">
                      <span className={`sp-kind ${i.kind}`}>{x(`sp.kind.${i.kind}`)}</span>
                      {c ? <span style={CELL}>{c.sheet}!{c.address}</span> : null}
                      {i.note ? <span>{i.note}</span> : null}
                    </div>
                    {i.status === "open" ? (
                      <div className="sp-acts">
                        <button type="button" className="tr-chip" disabled={fixing} onClick={() => void fix([i])}><Check size={13} weight="bold" />{x("sp.fix")}</button>
                        <button type="button" className="tr-chip" disabled={fixing}
                          onClick={() => setItems((cur) => cur?.map((y) => (y.id === i.id ? { ...y, status: "skipped" } : y)) ?? null)}>
                          <SkipForward size={13} weight="bold" />{x("sp.skip")}
                        </button>
                      </div>
                    ) : (
                      <div className="sp-state">
                        {i.status === "failed" ? <WarningCircle size={13} weight="fill" /> : <CheckCircle size={13} weight="fill" />}
                        {x(`sp.${i.status}`)}
                      </div>
                    )}
                  </li>
                );
              })}
            </ul>
            <p className="sp-hint">{x("undoNote")}</p>
          </>
        ) : null}
      </section>
    </div>
  );
}
