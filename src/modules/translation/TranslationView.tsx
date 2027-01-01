import { useRef, useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import {
  ArrowRight, ArrowsLeftRight, ArrowSquareIn, Check, CheckCircle, CircleNotch, Copy, FilePlus, FileText, Sparkle, Stop, TextT, Translate,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { useAuth } from "../../hooks/useAuth";
import { historyApp, useActivityLog } from "../../services/history/useHistory";
import { batchItems, translateTexts, TRANSLATE_CHARS } from "../../services/ai/textApi";
import { insertBlocksAfterSelection, readSelectionText, replaceSelectionText } from "../../services/office/document";
import { translateDocument } from "../../services/office/wordRewrite";
import { copyRich } from "../chat/clipboard";
import { parseMarkdown } from "../chat/markdown";
import { PickerButton, type PickerItem } from "../../components/PickerButton";
import { GlossaryCard } from "./GlossaryCard";
import type { Scope } from "../../types/scope";
import {
  languageLabelKey, swapLanguages, TRANSLATION_LANGUAGES, MAX_SOURCE_CHARS,
  type SourceLanguage, type TranslationLanguage,
} from "./languages";

/** Greetings floating in the header: real words, not translations produced by the app. */
const GREETINGS = [
  { code: "uz", word: "Salom" },
  { code: "en", word: "Hello" },
  { code: "ru", word: "Привет" },
  { code: "tr", word: "Merhaba" },
  { code: "de", word: "Hallo" },
  { code: "fr", word: "Bonjour" },
] as const;

function LangBadge({ code }: { code: SourceLanguage }) {
  if (code === "auto") return <span className="tr-code auto"><Sparkle size={13} weight="fill" /></span>;
  return <span className={`tr-code c-${code}`}>{code.toUpperCase()}</span>;
}

export function TranslationView({ inWord = false, onOpenAccount }: { inWord?: boolean; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { connected } = useBackend();
  const { user } = useAuth();
  const log = useActivityLog(historyApp(inWord));
  const describe = useDescribeProblem();
  const [busy, setBusy] = useState(false);
  const [output, setOutput] = useState("");
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [docDone, setDocDone] = useState<number | null>(null);
  const [note, setNote] = useState<"copied" | "inserted" | "replaced" | null>(null);
  const [problem, setProblem] = useState<Problem>(null);
  const abortRef = useRef<AbortController | null>(null);
  const [source, setSource] = useState<SourceLanguage>("auto");
  const [target, setTarget] = useState<TranslationLanguage>("en");
  const [scope, setScope] = useState<Scope>("selection");
  const [text, setText] = useState("");
  const [spin, setSpin] = useState(0);

  const name = (c: SourceLanguage) => (c === "auto" ? t("tr.autoShort") : t(languageLabelKey(c)));
  const item = <T extends SourceLanguage>(c: T): PickerItem<T> => ({ value: c, label: name(c), badge: <LangBadge code={c} /> });
  const sourceItems = (["auto", ...TRANSLATION_LANGUAGES] as SourceLanguage[]).map(item);
  const targetItems = TRANSLATION_LANGUAGES.map(item);

  const swap = () => {
    const next = swapLanguages(source, target);
    setSource(next.source);
    setTarget(next.target);
    setSpin((s) => s + 1);
  };

  const sameLang = source === target;
  const canRun = connected && !busy && !sameLang && (scope === "document" ? inWord : text.trim().length > 0);

  const flash = (n: "copied" | "inserted" | "replaced") => {
    setNote(n);
    window.setTimeout(() => setNote((cur) => (cur === n ? null : cur)), 2200);
  };

  const fromWord = async () => {
    setProblem(null);
    try {
      const sel = await readSelectionText();
      if (!sel.text.trim()) setProblem({ kind: "error", text: t("ai.noSelection") });
      else setText(sel.text.slice(0, MAX_SOURCE_CHARS));
    } catch {
      setProblem({ kind: "error", text: t("ai.err.word") });
    }
  };

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    setNote(null);
    setDocDone(null);
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setBusy(true);
    const call = (texts: string[]) => translateTexts({ texts, source, target, lang: locale, signal: ctrl.signal });
    try {
      if (scope === "selection") {
        setOutput("");
        const lines = text.replace(/\r\n?/g, "\n").split("\n");
        const out: string[] = [];
        for (const batch of batchItems(lines, (l) => l.length)) out.push(...(await call(batch)));
        const result = out.join("\n");
        setOutput(result);
        log({ kind: "translate", label: `${name(source)} → ${name(target)}`, input: text, output: result });
      } else {
        setProgress({ done: 0, total: 1 });
        const changed = await translateDocument(
          async (texts) => {
            const out: string[] = [];
            for (const batch of batchItems(texts, (tx) => tx.length)) out.push(...(await call(batch)));
            return out;
          },
          { maxChars: TRANSLATE_CHARS, onProgress: (done, total) => setProgress({ done, total }) },
        );
        setDocDone(changed);
        if (changed) log({ kind: "translate", label: `${name(source)} → ${name(target)} · ${t("hist.label.doc")}`, output: t("tr.docDone", { n: changed }), summary: true });
      }
    } catch (err) {
      if (!ctrl.signal.aborted) setProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setBusy(false);
      setProgress(null);
    }
  };

  const copy = async () => {
    if (await copyRich(output)) flash("copied");
  };
  const insert = async () => {
    try {
      await insertBlocksAfterSelection(parseMarkdown(output));
      flash("inserted");
    } catch {
      setProblem({ kind: "error", text: t("chat.err.insert") });
    }
  };
  const replace = async () => {
    try {
      if (await replaceSelectionText(output)) flash("replaced");
      else setProblem({ kind: "error", text: t("ai.noSelection") });
    } catch {
      setProblem({ kind: "error", text: t("ai.err.word") });
    }
  };

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="tr-greet"><Translate size={15} weight="duotone" />{t("tr.eyebrow")}</span>
        <h2 className="tr-title">{t("tr.title")} <em>{t("tr.titleEm")}</em></h2>
        <p className="tr-sub">{t("tr.sub")}</p>
        <ul className="tr-words" aria-hidden>
          {GREETINGS.map((g, i) => (
            <li key={g.code} style={{ animationDelay: `${i * 0.9}s` }}>
              <span className={`tr-dot c-${g.code}`} />{g.word}
            </li>
          ))}
        </ul>
      </section>

      <section className="tr-card">
        <div className="tr-langbar">
          <PickerButton value={source} items={sourceItems}
            onChange={setSource} caption={t("tr.fromCap")} ariaLabel={t("tr.pickSource")} />
          <Tooltip content={t("tr.swap")} relationship="label">
            <button type="button" className="tr-swap" onClick={swap} disabled={source === "auto"}>
              <ArrowsLeftRight size={16} weight="bold" style={{ transform: `rotate(${spin * 180}deg)` }} />
            </button>
          </Tooltip>
          <PickerButton value={target} items={targetItems}
            onChange={setTarget} caption={t("tr.toCap")} ariaLabel={t("tr.pickTarget")} />
        </div>

        <div className="tr-pane in">
          <div className="tr-pane-top">
            <div className="tr-seg" role="radiogroup" aria-label={t("common.scope")}>
              {(["selection", "document"] as const).map((s) => (
                <button key={s} type="button" role="radio" aria-checked={scope === s}
                  className={scope === s ? "on" : undefined} onClick={() => setScope(s)}>
                  {s === "selection" ? <TextT size={14} weight="bold" /> : <FileText size={14} weight="bold" />}
                  {t(s === "selection" ? "common.selection" : "common.document")}
                </button>
              ))}
            </div>
          </div>
          {scope === "selection" ? (
            <textarea className="tr-input" value={text} maxLength={MAX_SOURCE_CHARS}
              placeholder={t("tr.sourcePlaceholder")} onChange={(e) => setText(e.target.value)} />
          ) : (
            <div className="tr-doc">
              <span className="tr-doc-ic"><FileText size={22} weight="duotone" /></span>
              <span>{t("tr.docHint")}</span>
            </div>
          )}
          <div className="tr-pane-foot">
            <span className="tr-count">
              {scope === "selection" ? <>{t("tr.chars", { n: text.length })}<i> / {MAX_SOURCE_CHARS}</i></> : null}
            </span>
            {scope === "selection" ? (
              <Tooltip content={inWord ? t("tr.fromWordSoon") : t("tl.notInWord")} relationship="description">
                <button type="button" className="tr-chip" disabled={!inWord || busy} onClick={() => void fromWord()}>
                  <ArrowSquareIn size={13} weight="bold" />{t("tr.fromWord")}
                </button>
              </Tooltip>
            ) : null}
          </div>
        </div>

        <div className="tr-flow" aria-hidden><span><ArrowRight size={13} weight="bold" /></span></div>

        <div className="tr-pane out">
          <div className="tr-pane-top">
            <span className="tr-out-lang"><LangBadge code={target} />{t(languageLabelKey(target))}</span>
          </div>
          {busy ? (
            <div className="tr-out-empty">
              <div className="tr-skel" aria-hidden><i /><i /><i /></div>
              <span><CircleNotch size={13} className="au-spin" /> {progress ? t("tr.docProgress", progress) : t("tr.running")}</span>
            </div>
          ) : scope === "document" ? (
            <div className="tr-out-empty">
              {docDone !== null ? <span className="tr-note"><CheckCircle size={15} weight="fill" />{t("tr.docDone", { n: docDone })}</span> : <span>{t("tr.docWarn")}</span>}
            </div>
          ) : output ? (
            <div className="tr-out-text">{output}</div>
          ) : (
            <div className="tr-out-empty">
              <div className="tr-skel" aria-hidden><i /><i /><i /></div>
              <span>{t("tr.outputPlaceholder")}</span>
            </div>
          )}
          {scope === "selection" ? (
            <div className="tr-pane-foot">
              {note ? <span className="tr-note"><Check size={13} weight="bold" />{t(note === "copied" ? "ai.copied" : note === "inserted" ? "ai.inserted" : "ai.replaced")}</span> : null}
              <button type="button" className="tr-chip" disabled={!output || busy} onClick={() => void copy()}><Copy size={13} weight="bold" />{t("common.copy")}</button>
              {inWord ? <button type="button" className="tr-chip" disabled={!output || busy} onClick={() => void replace()}><ArrowsLeftRight size={13} weight="bold" />{t("common.replace")}</button> : null}
              <Tooltip content={inWord ? t("common.insert") : t("tl.notInWord")} relationship="description">
                <button type="button" className="tr-chip" disabled={!output || busy || !inWord} onClick={() => void insert()}><FilePlus size={13} weight="bold" />{t("common.insert")}</button>
              </Tooltip>
            </div>
          ) : null}
        </div>

        <AiProblem problem={problem} onOpenAccount={onOpenAccount} />

        {busy ? (
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}>
            <Stop size={18} weight="fill" />{t("tpl.stop")}
          </button>
        ) : (
          <button type="button" className="tr-go" disabled={!canRun} onClick={() => void run()}>
            <Translate size={18} weight="bold" />
            {scope === "document" ? t("tr.docRun") : t("tr.run")}
          </button>
        )}
        {scope === "document" && !inWord ? <p className="tr-hint">{t("tl.notInWord")}</p> : null}
        {sameLang ? <p className="tr-hint">{t("tr.sameLang")}</p> : null}
      </section>

      <GlossaryCard />

      <ConnectionAlert compact />
    </div>
  );
}
