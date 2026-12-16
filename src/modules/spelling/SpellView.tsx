import { useRef, useState } from "react";
import { ArrowRight, Check, CheckCircle, Checks, CircleNotch, SealCheck, SkipForward, Sparkle, Stop, TextAUnderline, WarningCircle } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { useAuth } from "../../hooks/useAuth";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { checkParagraphs, type SpellIssue } from "../../services/ai/spellApi";
import { applyWordActions, readParagraphTexts, selectInParagraph, type WordAction } from "../../services/office/wordActions";

type Status = "open" | "fixed" | "skipped" | "failed";
interface Item extends SpellIssue {
  id: number;
  status: Status;
}

const fixAction = (i: SpellIssue): WordAction => ({
  tool: "replace_text", find: i.find, replace: i.replace, match_case: true,
  in_paragraphs: { from: i.paragraph, to: i.paragraph },
});

/** Uzbek spelling check of the whole document: the mistakes found, each fixed or skipped with one click. */
export function SpellView({ inWord = false, onOpenAccount }: { inWord?: boolean; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { connected } = useBackend();
  const { user } = useAuth();
  const describe = useDescribeProblem();
  const [items, setItems] = useState<Item[] | null>(null);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [problem, setProblem] = useState<Problem>(null);
  const [fixing, setFixing] = useState(false);
  const abortRef = useRef<AbortController | null>(null);
  /** The paragraphs as they were read for the check: fixes find their paragraph again from these. */
  const textsRef = useRef<string[]>([]);

  const checking = progress !== null;
  const open = items?.filter((i) => i.status === "open") ?? [];
  const canRun = connected && inWord && !checking && !fixing;

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    let texts: string[];
    try {
      texts = await readParagraphTexts();
    } catch {
      setProblem({ kind: "error", text: t("ai.err.word") });
      return;
    }
    if (!texts.some((p) => /\p{L}/u.test(p))) {
      setProblem({ kind: "error", text: t("ai.emptyDoc") });
      return;
    }
    textsRef.current = texts;
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setItems([]);
    setProgress({ done: 0, total: 1 });
    let next = 0;
    try {
      await checkParagraphs(texts, {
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

  const mark = (ids: number[], statuses: Status[]) =>
    setItems((cur) => cur?.map((x) => {
      const k = ids.indexOf(x.id);
      return k >= 0 ? { ...x, status: statuses[k] as Status } : x;
    }) ?? null);

  const fix = async (list: Item[]) => {
    if (!list.length) return;
    setFixing(true);
    setProblem(null);
    try {
      const texts = textsRef.current;
      const out = await applyWordActions(list.map(fixAction), {
        outlineParagraphs: texts.length, outlineTexts: texts, tocPlaceholder: "",
      });
      mark(list.map((i) => i.id), out.results.map((r) => (r.ok ? "fixed" : "failed")));
    } catch {
      setProblem({ kind: "error", text: t("ai.err.word") });
    } finally {
      setFixing(false);
    }
  };

  const show = async (i: Item) => {
    try {
      if (!(await selectInParagraph(i.paragraph, i.status === "fixed" ? i.replace : i.find, textsRef.current))) mark([i.id], ["failed"]);
    } catch {
      // Selecting is only a help: nothing to report.
    }
  };

  const fixedCount = items?.filter((i) => i.status === "fixed").length ?? 0;

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><TextAUnderline size={26} weight="duotone" /></span>
        <span className="tr-greet"><SealCheck size={15} weight="duotone" />{t("sp.eyebrow")}</span>
        <h2 className="tr-title wr-title">{t("sp.title")} <em>{t("sp.titleEm")}</em></h2>
        <p className="tr-sub">{t("sp.sub")}</p>
      </section>

      <section className="tr-card">
        <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
        {!inWord ? <p className="tr-hint">{t("tl.notInWord")}</p> : null}

        {checking ? (
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}>
            <Stop size={18} weight="fill" />{t("tpl.stop")}
          </button>
        ) : (
          <button type="button" className="tr-go" disabled={!canRun} onClick={() => void run()}>
            <Sparkle size={18} weight="fill" />{t(items ? "sp.again" : "sp.run")}
          </button>
        )}

        {checking ? (
          <div className="sp-progress" role="status">
            <CircleNotch size={14} className="au-spin" />
            <span>{t("sp.running", { done: progress.done, total: progress.total })}</span>
            <i style={{ width: `${Math.round((progress.done / Math.max(1, progress.total)) * 100)}%` }} />
          </div>
        ) : null}

        {items && !checking && !items.length && !problem ? (
          <div className="sp-clean"><CheckCircle size={18} weight="fill" />{t("sp.none")}</div>
        ) : null}

        {items?.length ? (
          <>
            <div className="sp-summary">
              <span>
                {t("sp.found", { count: items.length })}
                {fixedCount ? <i> · {t("sp.fixedCount", { count: fixedCount })}</i> : null}
              </span>
              {open.length > 1 ? (
                <button type="button" className="btn primary sm" disabled={fixing || checking} onClick={() => void fix(open)}>
                  {fixing ? <CircleNotch size={14} className="au-spin" /> : <Checks size={14} weight="bold" />}
                  {t("sp.fixAll", { count: open.length })}
                </button>
              ) : null}
            </div>
            <ul className="sp-list">
              {items.map((i) => (
                <li key={i.id} className={`sp-item ${i.status}`}>
                  <button type="button" className="sp-words" onClick={() => void show(i)} title={t("sp.showHint")}>
                    <s>{i.find}</s>
                    <ArrowRight size={12} weight="bold" />
                    <b>{i.replace}</b>
                  </button>
                  <div className="sp-meta">
                    <span className={`sp-kind ${i.kind}`}>{t(`sp.kind.${i.kind}` as MessageKey)}</span>
                    {i.note ? <span>{i.note}</span> : null}
                    {i.count > 1 ? <span>· {t("sp.times", { count: i.count })}</span> : null}
                  </div>
                  {i.status === "open" ? (
                    <div className="sp-acts">
                      <button type="button" className="tr-chip" disabled={fixing} onClick={() => void fix([i])}>
                        <Check size={13} weight="bold" />{t("sp.fix")}
                      </button>
                      <button type="button" className="tr-chip" disabled={fixing} onClick={() => mark([i.id], ["skipped"])}>
                        <SkipForward size={13} weight="bold" />{t("sp.skip")}
                      </button>
                    </div>
                  ) : (
                    <div className="sp-state">
                      {i.status === "failed" ? <WarningCircle size={13} weight="fill" /> : <CheckCircle size={13} weight="fill" />}
                      {t(`sp.${i.status}` as MessageKey)}
                    </div>
                  )}
                </li>
              ))}
            </ul>
            <p className="sp-hint">{t("sp.hint")}</p>
          </>
        ) : null}
      </section>

      <ConnectionAlert compact />
    </div>
  );
}
