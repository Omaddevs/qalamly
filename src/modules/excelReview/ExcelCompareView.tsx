import { useEffect, useRef, useState } from "react";
import { ArrowsLeftRight, CheckCircle, CircleNotch, GitDiff, PaintBucket, Sparkle, Stop, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { compareVersions } from "../../services/ai/compareApi";
import { listSheets, markCells, readSheetGrid, selectCell } from "../../services/office/excelReview";
import { MarkdownView } from "../chat/MarkdownView";
import { delimitedRows } from "../merge/table";
import { xlsxRows } from "../merge/xlsx";
import { diffGrids, gridText, type CellDiff } from "./compareGrid";
import { CELL } from "./ExcelSpellView";
import { useXr } from "./texts";

/** Most differences listed; all of them are counted and can be coloured. */
const LIST_MAX = 300;

type Other = { kind: "sheet"; name: string } | { kind: "file"; name: string; grid: string[][] };

/** Two sheets, or a sheet and an Excel/CSV file, compared cell by cell; AI explains the changes on request. */
export function ExcelCompareView({ onOpenAccount }: { onOpenAccount?: () => void }) {
  const { locale, t } = useI18n();
  const x = useXr();
  const { user } = useAuth();
  const describe = useDescribeProblem();
  const [sheets, setSheets] = useState<string[]>([]);
  const [a, setA] = useState("");
  const [b, setB] = useState<Other | null>(null);
  const [diffs, setDiffs] = useState<CellDiff[] | null>(null);
  const [grids, setGrids] = useState<{ a: string[][]; b: string[][]; bName: string } | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [marked, setMarked] = useState(false);
  const [summary, setSummary] = useState("");
  const [aiBusy, setAiBusy] = useState(false);
  const [aiProblem, setAiProblem] = useState<Problem>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const abortRef = useRef<AbortController | null>(null);

  useEffect(() => {
    listSheets().then(({ names, active }) => {
      setSheets(names);
      setA(active);
      const other = names.find((n) => n !== active);
      if (other) setB({ kind: "sheet", name: other });
    }).catch(() => setError(x("err.excel")));
    // Read the sheets once when the view opens.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const pickFile = async (file: File | undefined) => {
    if (!file) return;
    setError("");
    try {
      const grid = file.name.toLowerCase().endsWith(".xlsx") ? await xlsxRows(new Uint8Array(await file.arrayBuffer())) : delimitedRows(await file.text());
      setB({ kind: "file", name: file.name, grid });
    } catch {
      setError(x("cm.err.file", { name: file.name }));
    }
  };

  const run = async () => {
    if (!a || !b) return;
    setBusy(true);
    setError("");
    setDiffs(null);
    setMarked(false);
    setSummary("");
    setAiProblem(null);
    try {
      const ga = await readSheetGrid(a);
      const gb = b.kind === "sheet" ? await readSheetGrid(b.name) : b.grid;
      setGrids({ a: ga, b: gb, bName: b.name });
      setDiffs(diffGrids(ga, gb));
    } catch (err) {
      setError(x(err instanceof Error && err.message === "too many cells" ? "err.tooMany" : "err.excel"));
    } finally {
      setBusy(false);
    }
  };

  const mark = async () => {
    if (!diffs?.length) return;
    try {
      await markCells(a, diffs.map((d) => d.address));
      setMarked(true);
    } catch {
      setError(x("err.excel"));
    }
  };

  const explain = async () => {
    if (!grids) return;
    if (!user) {
      setAiProblem({ kind: "signIn" });
      return;
    }
    setAiProblem(null);
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setAiBusy(true);
    try {
      const out = await compareVersions({
        a: { kind: "text", name: a, text: gridText(grids.a) || x("cm.empty") },
        b: { kind: "text", name: grids.bName, text: gridText(grids.b) || x("cm.empty") },
        lang: locale, signal: ctrl.signal, onText: setSummary,
      });
      setSummary(out.text);
    } catch (err) {
      if (!ctrl.signal.aborted) setAiProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setAiBusy(false);
    }
  };

  const select = { width: "100%", height: 38, padding: "0 10px", border: "1px solid var(--line)", borderRadius: 12, background: "#fff", font: "inherit" } as const;

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><GitDiff size={26} weight="duotone" /></span>
        <span className="tr-greet"><ArrowsLeftRight size={15} weight="duotone" />Excel</span>
        <h2 className="tr-title wr-title">{x("cm.title")} <em>{x("cm.titleEm")}</em></h2>
        <p className="tr-sub">{x("cm.sub")}</p>
      </section>

      <section className="tr-card">
        <span className="tc-label">{x("cm.a")}</span>
        <select style={select} value={a} onChange={(e) => setA(e.target.value)}>
          {sheets.map((n) => <option key={n} value={n}>{n}</option>)}
        </select>
        <span className="tc-label">{x("cm.b")}</span>
        <select style={select} value={b?.kind === "sheet" ? `s:${b.name}` : b ? "file" : ""}
          onChange={(e) => {
            const v = e.target.value;
            if (v === "pick") fileRef.current?.click();
            else if (v.startsWith("s:")) setB({ kind: "sheet", name: v.slice(2) });
          }}>
          {!b ? <option value="" /> : null}
          {sheets.map((n) => <option key={n} value={`s:${n}`}>{n}</option>)}
          {b?.kind === "file" ? <option value="file">{b.name}</option> : null}
          <option value="pick">{x("cm.file")}</option>
        </select>
        <input ref={fileRef} type="file" accept=".xlsx,.csv,.txt,.tsv" hidden onChange={(e) => { void pickFile(e.target.files?.[0]); e.target.value = ""; }} />
        {error ? <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{error}</span></div> : null}
        <button type="button" className="tr-go" disabled={!a || !b || busy || (b.kind === "sheet" && b.name === a)} onClick={() => void run()}>
          {busy ? <CircleNotch size={18} className="au-spin" /> : <Sparkle size={18} weight="fill" />}{x("cm.run")}
        </button>
      </section>

      {diffs ? (
        <section className="tr-card">
          {diffs.length ? (
            <>
              <div className="sp-summary">
                <span>{x("cm.counts", { count: diffs.length })}</span>
                <button type="button" className="btn sm" disabled={marked} onClick={() => void mark()}>
                  <PaintBucket size={14} weight="bold" />{x("cm.mark")}
                </button>
              </div>
              {marked ? <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{x("cm.marked")}</span></div> : null}
              <ol className="cm-list">
                {diffs.slice(0, LIST_MAX).map((d) => (
                  <li key={d.address} className="cm-item changed link" onClick={() => void selectCell(a, d.address).catch(() => undefined)}>
                    <span className="cm-tag" style={CELL}>{d.address}</span>
                    <p><del>{d.a || x("cm.empty")}</del> → <ins>{d.b || x("cm.empty")}</ins></p>
                  </li>
                ))}
              </ol>
              {diffs.length > LIST_MAX ? <p className="sp-hint">{x("cm.more", { count: diffs.length - LIST_MAX })}</p> : null}
            </>
          ) : <div className="sp-clean"><CheckCircle size={18} weight="fill" />{x("cm.same")}</div>}
        </section>
      ) : null}

      {diffs?.length ? (
        <section className="tr-card">
          <span className="tc-label"><Sparkle size={12} weight="fill" /> {x("cm.ai")}</span>
          <AiProblem problem={aiProblem} onOpenAccount={onOpenAccount} />
          {summary ? <div className="cm-summary"><MarkdownView text={summary} /></div> : null}
          {aiBusy ? (
            <button type="button" className="tr-chip" onClick={() => abortRef.current?.abort()}><Stop size={13} weight="fill" />{t("tpl.stop")}</button>
          ) : !summary ? (
            <button type="button" className="btn primary sm" onClick={() => void explain()}><Sparkle size={14} weight="fill" />{x("cm.aiRun")}</button>
          ) : null}
        </section>
      ) : null}
    </div>
  );
}
