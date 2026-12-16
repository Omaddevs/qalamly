import { useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowCounterClockwise, CaretDown, CaretRight, CheckCircle, CircleNotch, Copy, CrosshairSimple, Function as FunctionIcon,
  Lightbulb, MagnifyingGlass, Plus, Sigma, Sparkle, Stop, WarningCircle, X,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { useActivityLog } from "../../services/history/useHistory";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { MarkdownView } from "../chat/MarkdownView";
import { askFormula } from "../../services/ai/formulaApi";
import type { UndoStep } from "../../services/office/excelActions";
import {
  onSelectionChanged, quickTotal, readActiveFormula, readSelection, refFor, sheetContext, undoSteps, writeFormula,
  type Aggregate, type SelectionInfo,
} from "../../services/office/excelCells";
import {
  ARG, buildFormula, CATEGORIES, CATEGORY_LABEL, FUNCTIONS, inCategory, missingArgs, pick, searchFunctions, syntax,
  type ArgKind, type Category, type FnDef,
} from "./formulaCatalog";
import { useXk, type XkKey } from "./texts";

type Note = { ok: boolean; text: string } | null;

/** Excel's error values and what each one means. */
const ERRORS: Record<string, XkKey> = {
  "#N/A": "err.na", "#REF!": "err.ref", "#VALUE!": "err.value", "#DIV/0!": "err.div0", "#NAME?": "err.name",
  "#NUM!": "err.num", "#SPILL!": "err.spill", "#CALC!": "err.calc", "#NULL!": "err.null",
};

/** The Formulas tab: AI writes or explains formulas, quick totals, and every common function with its fields. */
export function FormulasView({ onOpenAccount }: { onOpenAccount?: () => void }) {
  const x = useXk();
  const [sel, setSel] = useState<SelectionInfo | null>(null);
  /** Who wants the next selection in Excel: an argument field of the open function. */
  const pickRef = useRef<((s: SelectionInfo) => void) | null>(null);
  const [undo, setUndo] = useState<UndoStep[] | null>(null);
  const [note, setNote] = useState<Note>(null);

  useEffect(() => {
    let alive = true;
    const refresh = () => {
      void readSelection().then((s) => {
        if (!alive) return;
        setSel(s);
        pickRef.current?.(s);
      }).catch(() => undefined);
    };
    refresh();
    const stop = onSelectionChanged(refresh);
    return () => {
      alive = false;
      stop();
    };
  }, []);

  /** After a change: keep its undo, and say what happened. */
  const done = (steps: UndoStep[], text: string, ok = true) => {
    setUndo(steps);
    setNote({ ok, text });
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
        <span className="wr-orb" aria-hidden><FunctionIcon size={26} weight="duotone" /></span>
        <span className="tr-greet"><Sigma size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("fx.title")} <em>{x("fx.titleEm")}</em></h2>
        <p className="tr-sub">{x("fx.sub", { count: FUNCTIONS.length })}</p>
      </section>

      <SelectionBar sel={sel} />

      {note ? (
        <div className="xk-float">
          <div className={`tl-notice ${note.ok ? "ok" : "error"}`} role="status">
            {note.ok ? <CheckCircle size={16} weight="fill" /> : <WarningCircle size={16} weight="fill" />}
            <span>{note.text}</span>
            {undo?.length ? (
              <button type="button" className="tr-chip" onClick={() => void restore()}><ArrowCounterClockwise size={13} weight="bold" />{x("undo")}</button>
            ) : null}
            <button type="button" className="xk-x" aria-label={x("close")} onClick={() => setNote(null)}><X size={12} weight="bold" /></button>
          </div>
        </div>
      ) : null}

      <AiFormula sel={sel} onOpenAccount={onOpenAccount} onDone={done} />
      <QuickTotals onDone={done} onError={(text) => setNote({ ok: false, text })} />
      <Library sel={sel} pickRef={pickRef} onDone={done} />
      <p className="sp-hint">{x("undoNote")}</p>
    </div>
  );
}

function SelectionBar({ sel }: { sel: SelectionInfo | null }) {
  const x = useXk();
  if (!sel) return null;
  return (
    <div className="xk-sel">
      <CrosshairSimple size={14} weight="bold" />
      <span>{x("sel.now")}</span>
      <code>{sel.sheet}!{sel.address}</code>
    </div>
  );
}

// ── AI: write a formula, or explain the one in the active cell ─────────────

function AiFormula({ sel, onOpenAccount, onDone }: {
  sel: SelectionInfo | null; onOpenAccount?: () => void; onDone: (undo: UndoStep[], text: string, ok?: boolean) => void;
}) {
  const x = useXk();
  const { locale } = useI18n();
  const { user } = useAuth();
  const log = useActivityLog("excel");
  const describe = useDescribeProblem();
  const [mode, setMode] = useState<"write" | "explain">("write");
  const [request, setRequest] = useState("");
  const [busy, setBusy] = useState(false);
  const [problem, setProblem] = useState<Problem>(null);
  const [answer, setAnswer] = useState<{ formula: string; explanation: string; sheet: string; cell: string } | null>(null);
  const [current, setCurrent] = useState<{ sheet: string; cell: string; formula: string } | null>(null);
  const [copied, setCopied] = useState(false);
  const abortRef = useRef<AbortController | null>(null);

  // In "explain", follow the active cell's formula.
  useEffect(() => {
    if (mode !== "explain") return;
    let alive = true;
    void readActiveFormula().then((f) => alive && setCurrent(f)).catch(() => undefined);
    return () => {
      alive = false;
    };
  }, [mode, sel?.cell, sel?.sheet]);

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    setAnswer(null);
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setBusy(true);
    try {
      const target = mode === "explain" && current ? { sheet: current.sheet, cell: current.cell } : await readSelection();
      const ctx = await sheetContext().catch(() => null);
      const out = await askFormula({
        mode, lang: locale, signal: ctrl.signal,
        ...(mode === "write" ? { request: request.trim() } : { formula: current?.formula ?? "" }),
        cell: `${target.sheet}!${target.cell}`,
        context: ctx?.text,
      });
      setAnswer({ ...out, sheet: target.sheet, cell: target.cell });
      const asked = mode === "write" ? request.trim() : current?.formula ?? "";
      log({ kind: "formula", label: `${target.sheet}!${target.cell}`, input: asked, output: out.formula || asked, note: out.explanation });
    } catch (err) {
      if (!ctrl.signal.aborted) setProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setBusy(false);
    }
  };

  /** Put the answer's formula into the cell it was written for (write) or fixed for (explain). */
  const insert = async () => {
    if (!answer?.formula) return;
    try {
      const target = mode === "write" ? await readSelection() : answer;
      const res = await writeFormula(target.sheet, target.cell, answer.formula);
      onDone(res.undo, res.error ? `${x("fx.inserted", { cell: target.cell })} ${errorText(x, res.error)}` : `${x("fx.inserted", { cell: target.cell })} ${x("fx.result", { value: res.shown })}`, !res.error);
    } catch (err) {
      onDone([], x("fx.rejected", { detail: err instanceof Error ? err.message : "" }), false);
    }
  };

  const copy = async () => {
    if (!answer?.formula) return;
    try {
      await navigator.clipboard.writeText(answer.formula);
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      /* clipboard blocked */
    }
  };

  const canRun = !busy && (mode === "write" ? request.trim().length > 2 : !!current?.formula);

  return (
    <section className="tr-card">
      <div className="xk-card-head">
        <span className="wr-selected-ic"><Sparkle size={18} weight="fill" /></span>
        <span className="wr-selected-text">
          <span className="tr-lang-cap">{x("ai.cap")}</span>
          <span className="tr-lang-name">{x(mode === "write" ? "ai.write" : "ai.explain")}</span>
        </span>
        <div className="tr-seg" role="radiogroup">
          {(["write", "explain"] as const).map((m) => (
            <button key={m} type="button" role="radio" aria-checked={mode === m} className={mode === m ? "on" : undefined}
              onClick={() => { setMode(m); setAnswer(null); setProblem(null); }}>
              {x(m === "write" ? "ai.modeWrite" : "ai.modeExplain")}
            </button>
          ))}
        </div>
      </div>

      {mode === "write" ? (
        <div className="tr-pane in">
          <textarea className="tr-input xk-input" value={request} maxLength={2000} placeholder={x("ai.placeholder")}
            aria-label={x("ai.write")} onChange={(e) => setRequest(e.target.value)}
            onKeyDown={(e) => { if (e.key === "Enter" && (e.metaKey || e.ctrlKey) && canRun) void run(); }} />
          <div className="xk-examples">
            {(["ai.ex1", "ai.ex2", "ai.ex3"] as const).map((k) => (
              <button key={k} type="button" className="wr-quick-chip" onClick={() => setRequest(x(k))}>{x(k)}</button>
            ))}
          </div>
        </div>
      ) : (
        <div className="xk-current">
          {current?.formula ? (
            <><span className="tr-lang-cap">{current.sheet}!{current.cell}</span><code className="xk-code">{current.formula}</code></>
          ) : (
            <span className="xk-muted">{x("ai.noFormula")}</span>
          )}
        </div>
      )}

      <AiProblem problem={problem} onOpenAccount={onOpenAccount} />

      {busy ? (
        <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}><Stop size={18} weight="fill" />{x("stop")}</button>
      ) : (
        <button type="button" className="tr-go" disabled={!canRun} onClick={() => void run()}>
          {mode === "write" ? <Sparkle size={18} weight="fill" /> : <Lightbulb size={18} weight="fill" />}
          {x(mode === "write" ? "ai.runWrite" : "ai.runExplain")}
        </button>
      )}

      {busy || answer ? (
        <div className="tr-pane out">
          {busy ? (
            <div className="tr-out-empty">
              <div className="tr-skel" aria-hidden><i /><i /><i /></div>
              <span><CircleNotch size={13} className="au-spin" /> {x("ai.thinking")}</span>
            </div>
          ) : answer ? (
            <>
              {answer.formula ? (
                <div className="xk-answer">
                  {mode === "explain" ? <span className="tr-lang-cap">{x("ai.fixed")}</span> : null}
                  <code className="xk-code big">{answer.formula}</code>
                </div>
              ) : null}
              {answer.explanation ? <div className="tr-out-text"><MarkdownView text={answer.explanation} /></div> : null}
              <div className="tr-pane-foot">
                {copied ? <span className="tr-note"><CheckCircle size={13} weight="bold" />{x("copied")}</span> : null}
                {answer.formula ? (
                  <>
                    <button type="button" className="tr-chip" onClick={() => void copy()}><Copy size={13} weight="bold" />{x("copy")}</button>
                    <button type="button" className="tr-chip ok" onClick={() => void insert()}>
                      <Plus size={13} weight="bold" />{mode === "write" ? x("ai.insert", { cell: sel?.cell ?? "" }) : x("ai.insertFix", { cell: answer.cell })}
                    </button>
                  </>
                ) : null}
              </div>
            </>
          ) : null}
        </div>
      ) : null}
    </section>
  );
}

function errorText(x: ReturnType<typeof useXk>, error: string): string {
  const key = ERRORS[error];
  return key ? `${error}: ${x(key)}` : error;
}

// ── Quick totals (AutoSum) ─────────────────────────────────────────────────

const AGGREGATES: { fn: Aggregate; key: XkKey }[] = [
  { fn: "SUM", key: "q.sum" }, { fn: "AVERAGE", key: "q.avg" }, { fn: "COUNT", key: "q.count" },
  { fn: "MAX", key: "q.max" }, { fn: "MIN", key: "q.min" },
];

function QuickTotals({ onDone, onError }: { onDone: (undo: UndoStep[], text: string) => void; onError: (text: string) => void }) {
  const x = useXk();
  const [busy, setBusy] = useState(false);
  const run = async (fn: Aggregate) => {
    setBusy(true);
    try {
      const out = await quickTotal(fn);
      onDone(out.undo, x("q.done", { address: out.address }));
    } catch (err) {
      onError(x(err instanceof Error && err.message === "no numbers" ? "q.noNumbers" : "err.excel"));
    } finally {
      setBusy(false);
    }
  };
  return (
    <section className="tr-card">
      <span className="tc-label">{x("q.title")}</span>
      <div className="xk-quick">
        {AGGREGATES.map((a) => (
          <button key={a.fn} type="button" className="xk-q" disabled={busy} onClick={() => void run(a.fn)}>
            <b>{a.fn === "SUM" ? "Σ" : a.fn.slice(0, 3)}</b><span>{x(a.key)}</span>
          </button>
        ))}
      </div>
      <p className="sp-hint">{x("q.hint")}</p>
    </section>
  );
}

// ── The function library ───────────────────────────────────────────────────

function Library({ sel, pickRef, onDone }: {
  sel: SelectionInfo | null;
  pickRef: React.MutableRefObject<((s: SelectionInfo) => void) | null>;
  onDone: (undo: UndoStep[], text: string, ok?: boolean) => void;
}) {
  const x = useXk();
  const { locale } = useI18n();
  const [query, setQuery] = useState("");
  const [cat, setCat] = useState<Category>("popular");
  const [open, setOpen] = useState<string | null>(null);
  const list = useMemo(() => (query.trim() ? searchFunctions(query) : inCategory(cat)), [query, cat]);

  // The open function stops listening to the selection when it closes.
  useEffect(() => {
    if (!open) pickRef.current = null;
  }, [open, pickRef]);

  return (
    <section className="tr-card">
      <span className="tc-label">{x("lib.title")} <i>· {x("lib.count", { count: FUNCTIONS.length })}</i></span>
      <label className="xk-search">
        <MagnifyingGlass size={15} weight="bold" />
        <input value={query} placeholder={x("lib.search")} onChange={(e) => setQuery(e.target.value)} />
        {query ? <button type="button" className="xk-x" aria-label={x("close")} onClick={() => setQuery("")}><X size={12} weight="bold" /></button> : null}
      </label>
      {!query.trim() ? (
        <div className="xk-cats" role="tablist">
          {CATEGORIES.map((c) => (
            <button key={c} type="button" role="tab" aria-selected={cat === c} className={cat === c ? "on" : undefined} onClick={() => setCat(c)}>
              {pick(CATEGORY_LABEL[c], locale)}
            </button>
          ))}
        </div>
      ) : null}
      <div className="xk-fns">
        {list.length ? list.map((f) => (
          <FunctionRow key={f.name} f={f} open={open === f.name} onToggle={() => setOpen(open === f.name ? null : f.name)}
            sel={sel} pickRef={pickRef} onDone={onDone} />
        )) : <p className="xk-muted">{x("lib.none")}</p>}
      </div>
    </section>
  );
}

interface Field { label: string; kind: ArgKind; optional: boolean; repeat: boolean; value: string }

function fieldsOf(f: FnDef, lang: string): Field[] {
  return f.args.map((a) => ({ label: pick(ARG[a.id], lang) + (a.repeat ? "1" : ""), kind: a.kind, optional: !!a.optional, repeat: !!a.repeat, value: "" }));
}

function FunctionRow({ f, open, onToggle, sel, pickRef, onDone }: {
  f: FnDef; open: boolean; onToggle: () => void; sel: SelectionInfo | null;
  pickRef: React.MutableRefObject<((s: SelectionInfo) => void) | null>;
  onDone: (undo: UndoStep[], text: string, ok?: boolean) => void;
}) {
  const x = useXk();
  const { locale } = useI18n();
  const [fields, setFields] = useState<Field[]>(() => fieldsOf(f, locale));
  /** Which field the next selection in Excel goes into; -1 is the result cell. */
  const [active, setActive] = useState(0);
  const [target, setTarget] = useState<{ sheet: string; cell: string } | null>(null);
  const [busy, setBusy] = useState(false);

  // When opened: the result goes into the active cell, and the selection fills the fields.
  useEffect(() => {
    if (!open) return;
    if (sel) setTarget((t) => t ?? { sheet: sel.sheet, cell: sel.cell });
    setActive(f.args.length ? 0 : -1);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open]);

  useEffect(() => {
    if (!open) return;
    pickRef.current = (s) => {
      if (active === -1) {
        setTarget({ sheet: s.sheet, cell: s.cell });
        return;
      }
      setFields((cur) => cur.map((fl, i) => (i === active ? { ...fl, value: refFor(s.sheet, s.address, target?.sheet ?? s.sheet) } : fl)));
    };
  }, [open, active, target, pickRef]);

  const formula = buildFormula(f.name, fields.map((fl) => ({ raw: fl.value, kind: fl.kind })));
  const missing = missingArgs({ ...f, args: fields.map((fl) => ({ id: "value", kind: fl.kind, optional: fl.optional })) }, fields.map((fl) => fl.value));

  const addRepeat = (i: number) => {
    const base = fields[i] as Field;
    const n = fields.filter((fl) => fl.repeat && fl.label.replace(/\d+$/, "") === base.label.replace(/\d+$/, "")).length + 1;
    if (n > 30) return;
    const copy: Field = { ...base, optional: true, value: "", label: base.label.replace(/\d+$/, String(n)) };
    let at = i + 1;
    while (fields[at]?.repeat && fields[at]?.label.replace(/\d+$/, "") === base.label.replace(/\d+$/, "")) at++;
    setFields([...fields.slice(0, at), copy, ...fields.slice(at)]);
    setActive(at);
  };

  const insert = async () => {
    if (!target) return;
    setBusy(true);
    try {
      const res = await writeFormula(target.sheet, target.cell, formula);
      onDone(res.undo, res.error ? `${x("fx.inserted", { cell: target.cell })} ${errorText(x, res.error)}` : `${x("fx.inserted", { cell: target.cell })} ${x("fx.result", { value: res.shown })}`, !res.error);
    } catch (err) {
      onDone([], x("fx.rejected", { detail: err instanceof Error ? err.message : "" }), false);
    } finally {
      setBusy(false);
    }
  };

  const tryExample = async () => {
    if (!sel) return;
    setTarget({ sheet: sel.sheet, cell: sel.cell });
    try {
      const res = await writeFormula(sel.sheet, sel.cell, f.example);
      onDone(res.undo, `${x("fx.inserted", { cell: sel.cell })} ${res.error ? errorText(x, res.error) : x("fx.result", { value: res.shown })}`, !res.error);
    } catch (err) {
      onDone([], x("fx.rejected", { detail: err instanceof Error ? err.message : "" }), false);
    }
  };

  return (
    <div className={`xk-fn${open ? " open" : ""}`}>
      <button type="button" className="xk-fn-row" aria-expanded={open} onClick={onToggle}>
        <span className="xk-fn-name">{f.name}{f.since ? <i className={`xk-since s${f.since}`}>{f.since === "365" ? "365" : "2019+"}</i> : null}</span>
        <span className="xk-fn-desc">{pick(f.desc, locale)}</span>
        {open ? <CaretDown size={14} weight="bold" /> : <CaretRight size={14} weight="bold" />}
      </button>
      {open ? (
        <div className="xk-fn-body">
          <code className="xk-syntax">{syntax(f, locale)}</code>
          <div className="xk-example">
            <span>{x("lib.example")}</span><code>{f.example}</code>
            <button type="button" className="xk-link" onClick={() => void tryExample()}>{x("lib.tryExample")}</button>
          </div>
          {f.since ? <p className="xk-muted small">{x(f.since === "365" ? "lib.since365" : "lib.since2019")}</p> : null}

          {fields.length ? <p className="xk-muted small"><CrosshairSimple size={12} weight="bold" /> {x("lib.pickHint")}</p> : null}
          <div className="xk-fields">
            {fields.map((fl, i) => (
              <div key={`${fl.label}-${i}`} className={`xk-field${active === i ? " on" : ""}${missing.includes(i) ? " need" : ""}`}>
                <label>
                  <span>{fl.label}{fl.optional ? <i> · {x("lib.optional")}</i> : null}</span>
                  <input value={fl.value} placeholder={placeholderFor(fl.kind, x)} onFocus={() => setActive(i)}
                    onChange={(e) => setFields(fields.map((g, k) => (k === i ? { ...g, value: e.target.value } : g)))} />
                </label>
                {fl.repeat ? (
                  <button type="button" className="xk-add" aria-label={x("lib.addArg")} title={x("lib.addArg")} onClick={() => addRepeat(i)}><Plus size={12} weight="bold" /></button>
                ) : null}
              </div>
            ))}
            <div className={`xk-field target${active === -1 ? " on" : ""}`}>
              <label>
                <span>{x("lib.target")}</span>
                <input readOnly value={target ? `${target.sheet}!${target.cell}` : ""} onFocus={() => setActive(-1)} />
              </label>
            </div>
          </div>

          <div className="xk-preview"><span className="tr-lang-cap">{x("lib.preview")}</span><code className="xk-code">{formula}</code></div>
          <button type="button" className="tr-go" disabled={busy || !target || missing.length > 0} onClick={() => void insert()}>
            {busy ? <CircleNotch size={18} className="au-spin" /> : <FunctionIcon size={18} weight="bold" />}
            {missing.length ? x("lib.fill", { count: missing.length }) : x("lib.insert", { cell: target?.cell ?? "" })}
          </button>
        </div>
      ) : null}
    </div>
  );
}

function placeholderFor(kind: ArgKind, x: ReturnType<typeof useXk>): string {
  switch (kind) {
    case "range": return x("ph.range");
    case "criteria": return x("ph.criteria");
    case "text": return x("ph.text");
    case "number": return x("ph.number");
    case "bool": return "TRUE / FALSE";
    default: return x("ph.value");
  }
}
