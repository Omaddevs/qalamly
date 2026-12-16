import { useRef, useState } from "react";
import { ArrowsLeftRight, CircleNotch, FileText, GitDiff, Paperclip, Sparkle, Stop, X } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { historyApp, useActivityLog } from "../../services/history/useHistory";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { compareVersions } from "../../services/ai/compareApi";
import { readParagraphTexts, selectInParagraph } from "../../services/office/wordActions";
import { ACCEPT, AttachmentError, readAttachment, type Attachment } from "../chat/attachments";
import { MarkdownView } from "../chat/MarkdownView";
import { compareTexts, paragraphsOf, type Change } from "./diff";

/** The server's limit for a text attachment. */
const MAX_TEXT = 120_000;

type Side = { kind: "current" } | { kind: "file"; file: Attachment } | { kind: "none" };

/** The open document as paragraphs, with where each one is in Word. */
interface Current {
  texts: string[];
  /** Paragraph i of the comparison is Word paragraph at[i]. */
  at: number[];
}

/** Two versions of a document: the exact paragraph and word changes, and AI's account of what they mean. */
export function CompareView({ inWord = false, onOpenAccount }: { inWord?: boolean; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { user } = useAuth();
  const log = useActivityLog(historyApp(inWord));
  const describe = useDescribeProblem();
  const [a, setA] = useState<Side>(inWord ? { kind: "current" } : { kind: "none" });
  const [b, setB] = useState<Side>({ kind: "none" });
  const [loading, setLoading] = useState<"a" | "b" | null>(null);
  const [changes, setChanges] = useState<Change[] | null>(null);
  const [summary, setSummary] = useState("");
  const [busy, setBusy] = useState(false);
  const [problem, setProblem] = useState<Problem>(null);
  const [aiProblem, setAiProblem] = useState<Problem>(null);
  const currentRef = useRef<Current | null>(null);
  const abortRef = useRef<AbortController | null>(null);
  const pickA = useRef<HTMLInputElement>(null);
  const pickB = useRef<HTMLInputElement>(null);

  const pick = async (side: "a" | "b", file: File | undefined) => {
    if (!file) return;
    setProblem(null);
    setLoading(side);
    try {
      const att = await readAttachment(file);
      (side === "a" ? setA : setB)({ kind: "file", file: att });
    } catch (err) {
      const code = err instanceof AttachmentError ? err.code : "unreadable";
      setProblem({ kind: "error", text: t(`chat.file.${code}`, { name: file.name }) });
    } finally {
      setLoading(null);
    }
  };

  const run = async () => {
    if (a.kind === "none" || b.kind !== "file") return;
    setProblem(null);
    setAiProblem(null);
    setChanges(null);
    setSummary("");
    // Version A as an attachment, and its paragraphs when it is text.
    let aAtt: Attachment;
    let aParas: string[] | null = null;
    currentRef.current = null;
    if (a.kind === "current") {
      try {
        const texts = await readParagraphTexts();
        const at: number[] = [];
        const paras: string[] = [];
        texts.forEach((p, i) => {
          const norm = p.replace(/\s+/g, " ").trim();
          if (norm) {
            at.push(i);
            paras.push(norm);
          }
        });
        if (!paras.length) {
          setProblem({ kind: "error", text: t("ai.emptyDoc") });
          return;
        }
        currentRef.current = { texts, at };
        aParas = paras;
        aAtt = { kind: "text", name: t("cmp.current"), text: paras.join("\n").slice(0, MAX_TEXT) };
      } catch {
        setProblem({ kind: "error", text: t("ai.err.word") });
        return;
      }
    } else {
      aAtt = a.file;
      if (a.file.kind === "text") aParas = paragraphsOf(a.file.text);
    }
    const bAtt = b.file;
    const bParas = bAtt.kind === "text" ? paragraphsOf(bAtt.text) : null;
    if (aParas && bParas) setChanges(compareTexts(aParas, bParas));

    if (!user) {
      setAiProblem({ kind: "signIn" });
      return;
    }
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setBusy(true);
    try {
      const out = await compareVersions({ a: aAtt, b: bAtt, lang: locale, signal: ctrl.signal, onText: setSummary });
      setSummary(out.text);
      log({ kind: "compare", label: `${aAtt.name} ↔ ${bAtt.name}`, output: out.text });
    } catch (err) {
      if (!ctrl.signal.aborted) setAiProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setBusy(false);
    }
  };

  const show = async (c: Change) => {
    const cur = currentRef.current;
    if (!cur || c.type === "added") return;
    const para = cur.at[c.aIndex];
    if (para === undefined) return;
    const raw = (cur.texts[para] ?? "").trim();
    try {
      await selectInParagraph(para, raw.slice(0, 60), cur.texts);
    } catch {
      // Selecting is only a help.
    }
  };

  const sideBox = (side: "a" | "b", value: Side, set: (s: Side) => void, ref: React.RefObject<HTMLInputElement | null>) => (
    <div className="cm-side">
      <span className="tc-label">{t(side === "a" ? "cmp.a" : "cmp.b")}</span>
      {value.kind === "current" ? (
        <div className="cm-chosen">
          <FileText size={16} weight="duotone" /><span>{t("cmp.current")}</span>
          <button type="button" className="tr-chip" onClick={() => ref.current?.click()}>{t("cmp.useFile")}</button>
        </div>
      ) : value.kind === "file" ? (
        <div className="cm-chosen">
          <Paperclip size={16} weight="duotone" /><span title={value.file.name}>{value.file.name}</span>
          <button type="button" aria-label={t("scan.remove")} className="cm-x"
            onClick={() => set(side === "a" && inWord ? { kind: "current" } : { kind: "none" })}><X size={12} weight="bold" /></button>
        </div>
      ) : (
        <button type="button" className="cm-pick" onClick={() => ref.current?.click()}>
          {loading === side ? <CircleNotch size={16} className="au-spin" /> : <Paperclip size={16} weight="bold" />}
          {t("cmp.pick")}
        </button>
      )}
      <input ref={ref} type="file" accept={ACCEPT} hidden onChange={(e) => { void pick(side, e.target.files?.[0]); e.target.value = ""; }} />
    </div>
  );

  const counts = changes ? {
    added: changes.filter((c) => c.type === "added").length,
    removed: changes.filter((c) => c.type === "removed").length,
    changed: changes.filter((c) => c.type === "changed").length,
  } : null;
  const canRun = a.kind !== "none" && b.kind !== "none" && !busy && !loading;

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><GitDiff size={26} weight="duotone" /></span>
        <span className="tr-greet"><ArrowsLeftRight size={15} weight="duotone" />{t("cmp.eyebrow")}</span>
        <h2 className="tr-title wr-title">{t("cmp.title")} <em>{t("cmp.titleEm")}</em></h2>
        <p className="tr-sub">{t("cmp.sub")}</p>
      </section>

      <section className="tr-card">
        {sideBox("a", a, setA, pickA)}
        {sideBox("b", b, setB, pickB)}
        <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
        {busy ? (
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}><Stop size={18} weight="fill" />{t("tpl.stop")}</button>
        ) : (
          <button type="button" className="tr-go" disabled={!canRun} onClick={() => void run()}>
            <Sparkle size={18} weight="fill" />{t("cmp.run")}
          </button>
        )}
      </section>

      {summary || busy || aiProblem ? (
        <section className="tr-card">
          <span className="tc-label"><Sparkle size={12} weight="fill" /> {t("cmp.ai")}</span>
          <AiProblem problem={aiProblem} onOpenAccount={onOpenAccount} />
          {summary ? <div className="cm-summary"><MarkdownView text={summary} /></div>
            : busy ? <div className="tr-skel" aria-hidden><i /><i /><i /></div> : null}
        </section>
      ) : null}

      {changes && counts ? (
        <section className="tr-card">
          <div className="cm-counts">
            <span className="tc-label">{t("cmp.exact")}</span>
            {changes.length ? (
              <span>
                <i className="add">+{counts.added}</i><i className="del">−{counts.removed}</i><i className="chg">~{counts.changed}</i>
              </span>
            ) : null}
          </div>
          {changes.length ? (
            <ol className="cm-list">
              {changes.map((c, i) => (
                <li key={i} className={`cm-item ${c.type}${currentRef.current && c.type !== "added" ? " link" : ""}`}
                  onClick={() => void show(c)}>
                  <span className="cm-tag">{t(`cmp.${c.type}` as MessageKey)}</span>
                  {c.type === "changed" ? (
                    <p>{c.pieces.map((p, k) => (p.type === "same" ? <span key={k}>{p.text}</span> : p.type === "removed" ? <del key={k}>{p.text}</del> : <ins key={k}>{p.text}</ins>))}</p>
                  ) : <p>{c.type === "added" ? c.b : c.a}</p>}
                </li>
              ))}
            </ol>
          ) : <p className="cm-same">{t("cmp.same")}</p>}
          {currentRef.current && changes.length ? <p className="sp-hint">{t("cmp.hint")}</p> : null}
        </section>
      ) : null}

      <ConnectionAlert compact />
    </div>
  );
}
