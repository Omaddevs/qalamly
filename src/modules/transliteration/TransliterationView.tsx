import { useEffect, useMemo, useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import {
  ArrowRight, ArrowsLeftRight, ArrowSquareIn, Check, CheckCircle, CircleNotch, CloudSlash, Copy, FilePlus, FileText,
  Info, Keyboard, Lightning, LockSimple, Sparkle, TextAa, TextT, WarningCircle,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { PickerButton, type PickerItem } from "../../components/PickerButton";
import type { Scope } from "../../types/scope";
import type { HostInfo } from "../../services/office/officeHost";
import {
  insertAfterSelection, readSelectionText, MAX_SELECTION_CHARS,
} from "../../services/office/document";
import { transliterateDocument, transliterateSelection } from "../../services/office/wordRewrite";
import { convert, detectScript, SCRIPTS, type Script } from "./alifbo";
import { converterFor, type FromScript } from "./plan";
import { useAutoConvert } from "../../hooks/useAutoConvert";
import { useActivityLog } from "../../services/history/useHistory";

type Busy = null | "load" | "selection" | "document" | "insert";
type Notice = { tone: "ok" | "info" | "error"; text: string };

const MAX_CHARS = MAX_SELECTION_CHARS;
const GLYPH: Record<Script, string> = { old: "Oʻ", new: "Ö", cyr: "Ў" };
const RULES = ["Oʻ", "Gʻ", "Sh", "Ch"] as const;
const DEMO = "Oʻzbekiston";

function ScriptBadge({ script }: { script: FromScript }) {
  if (script === "auto") return <span className="tr-code auto"><Sparkle size={13} weight="fill" /></span>;
  return <span className={`tr-code s-${script}`}>{GLYPH[script]}</span>;
}

/** The header word, shown in each script in turn. Every form comes from the real converter. */
function MorphWord() {
  const forms = useMemo(() => SCRIPTS.map((s) => ({ s, word: convert(DEMO, "old", s) })), []);
  const [i, setI] = useState(0);
  useEffect(() => {
    if (typeof window === "undefined" || window.matchMedia?.("(prefers-reduced-motion: reduce)").matches) return;
    const id = window.setInterval(() => setI((n) => (n + 1) % forms.length), 2200);
    return () => window.clearInterval(id);
  }, [forms.length]);
  return (
    <div className="tl-morph" aria-hidden>
      {forms.map((f, n) => (
        <span key={f.s} className={`tl-morph-word${n === i ? " on" : ""}`}>
          <ScriptBadge script={f.s} />{f.word}
        </span>
      ))}
    </div>
  );
}

async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    // Office webviews can refuse the async clipboard; fall back to a selection copy.
    const area = document.createElement("textarea");
    area.value = text;
    area.style.position = "fixed";
    area.style.opacity = "0";
    document.body.appendChild(area);
    area.select();
    const ok = document.execCommand("copy");
    area.remove();
    return ok;
  }
}

export function TransliterationView({ host }: { host: HostInfo | null }) {
  const { t } = useI18n();
  const inWord = !!host?.inOffice;
  const log = useActivityLog(host?.app === "word" ? "word" : "web");
  const [busy, setBusy] = useState<Busy>(null);
  const [confirmDoc, setConfirmDoc] = useState(false);
  const [notice, setNotice] = useState<Notice | null>(null);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const auto = useAutoConvert();
  const { from, to, setFrom, setTo } = auto;
  const [scope, setScope] = useState<Scope>("selection");
  const [text, setText] = useState("");
  const [copied, setCopied] = useState(false);
  const [spin, setSpin] = useState(0);

  const scriptName = (s: FromScript) => t(`tl.script.${s}` as MessageKey);
  const detected = detectScript(text);
  const effectiveFrom: Script = from === "auto" ? detected : from;
  const output = useMemo(() => convert(text, effectiveFrom, to), [text, effectiveFrom, to]);
  const same = text.trim().length > 0 && effectiveFrom === to;
  const autoSame = from === to;

  const fromItems: PickerItem<FromScript>[] = (["auto", ...SCRIPTS] as FromScript[]).map((s) => ({
    value: s, label: scriptName(s), badge: <ScriptBadge script={s} />,
  }));
  const toItems: PickerItem<Script>[] = SCRIPTS.map((s) => ({ value: s, label: scriptName(s), badge: <ScriptBadge script={s} /> }));

  const swap = () => {
    setFrom(to);
    setTo(effectiveFrom);
    if (output) setText(output);
    setSpin((n) => n + 1);
  };

  const onCopy = async () => {
    if (!output || !(await copyText(output))) return;
    setCopied(true);
    window.setTimeout(() => setCopied(false), 1600);
  };

  /** Run a Word action with one busy state and a clear outcome message. */
  const run = async (kind: Exclude<Busy, null>, action: () => Promise<Notice | null>) => {
    setBusy(kind);
    setNotice(null);
    try {
      const result = await action();
      if (result) setNotice(result);
    } catch {
      setNotice({ tone: "error", text: t("tl.failed") });
    } finally {
      setBusy(null);
      setProgress(null);
    }
  };
  const planner = () => converterFor(from, to);
  const direction = () => `${scriptName(from)} → ${scriptName(to)}`;
  /** A change made in place goes into the history as a note of what was done. */
  const logInPlace = (n: number | null, where: "common.selection" | "common.document") => {
    if (n) log({ kind: "translit", label: `${direction()} · ${t(where)}`, output: t("tl.done", { n }), summary: true });
  };
  const changedNotice = (n: number): Notice =>
    n > 0 ? { tone: "ok", text: t("tl.done", { n }) } : { tone: "info", text: t("tl.noneChanged") };

  const loadFromWord = () => run("load", async () => {
    const { text: selected, truncated } = await readSelectionText();
    if (!selected.trim()) return { tone: "info", text: t("tl.noSelection") };
    setText(selected);
    return { tone: truncated ? "info" : "ok", text: truncated ? t("tl.truncated", { n: MAX_SELECTION_CHARS }) : t("tl.loaded") };
  });
  const applySelection = () => run("selection", async () => {
    const n = await transliterateSelection(planner());
    logInPlace(n, "common.selection");
    return n === null ? { tone: "info", text: t("tl.noSelection") } : changedNotice(n);
  });
  const applyDocument = () => {
    setConfirmDoc(false);
    void run("document", async () => {
      const n = await transliterateDocument(planner(), (done, total) => setProgress({ done, total }));
      logInPlace(n, "common.document");
      return changedNotice(n);
    });
  };
  const insertResult = () => run("insert", async () => {
    await insertAfterSelection(output);
    log({ kind: "translit", label: `${scriptName(effectiveFrom)} → ${scriptName(to)}`, input: text, output });
    return { tone: "ok", text: t("tl.inserted") };
  });

  const notInWord = t("tl.notInWord");
  const wordTip = (node: React.ReactElement) =>
    inWord ? node : <Tooltip content={notInWord} relationship="description">{node}</Tooltip>;

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="tr-greet"><TextAa size={15} weight="duotone" />{t("tl.eyebrow")}</span>
        <h2 className="tr-title">{t("tl.title")} <em>{t("tl.titleEm")}</em></h2>
        <p className="tr-sub">{t("tl.sub")}</p>
        <MorphWord />
      </section>

      <section className="tr-card">
        <div className="tr-langbar">
          <PickerButton value={from} items={fromItems} onChange={setFrom}
            caption={t("tl.fromCap")} ariaLabel={t("tl.pickFrom")} />
          <Tooltip content={t("tl.swap")} relationship="label">
            <button type="button" className="tr-swap" onClick={swap}>
              <ArrowsLeftRight size={16} weight="bold" style={{ transform: `rotate(${spin * 180}deg)` }} />
            </button>
          </Tooltip>
          <PickerButton value={to} items={toItems} onChange={setTo}
            caption={t("tl.toCap")} ariaLabel={t("tl.pickTo")} />
        </div>

        <div className={`tl-auto${auto.live ? " on" : ""}`}>
          <span className="tl-auto-ic"><Keyboard size={18} weight="duotone" /></span>
          <div className="tl-auto-text">
            <b>
              {t("tl.auto.title")}
              {auto.live ? <span className="tl-auto-live"><i aria-hidden />{t("tl.auto.on", { n: auto.count })}</span> : null}
            </b>
            <small>{autoSame ? t("tl.same") : t("tl.auto.desc", { script: scriptName(to) })}</small>
          </div>
          {wordTip(
            <button type="button" role="switch" aria-checked={auto.enabled} aria-label={t("tl.auto.title")}
              className={`tl-switch${auto.enabled ? " on" : ""}`} disabled={!inWord}
              onClick={() => auto.setEnabled(!auto.enabled)}>
              <i aria-hidden />
            </button>,
          )}
          {auto.live ? <p className="tl-auto-hint">{t("tl.auto.hint")}</p> : null}
        </div>

        <div className="tr-pane in">
          <div className="tr-pane-top">
            <div className="tr-seg" role="radiogroup" aria-label={t("common.scope")}>
              {(["selection", "document"] as const).map((s) => (
                <button key={s} type="button" role="radio" aria-checked={scope === s}
                  className={scope === s ? "on" : undefined} onClick={() => { setScope(s); setConfirmDoc(false); setNotice(null); }}>
                  {s === "selection" ? <TextT size={14} weight="bold" /> : <FileText size={14} weight="bold" />}
                  {t(s === "selection" ? "common.selection" : "common.document")}
                </button>
              ))}
            </div>
          </div>
          {scope === "selection" ? (
            <textarea className="tr-input" value={text} maxLength={MAX_CHARS} spellCheck={false}
              placeholder={t("tl.placeholder")} onChange={(e) => setText(e.target.value)} />
          ) : (
            <div className="tr-doc">
              <span className="tr-doc-ic"><FileText size={22} weight="duotone" /></span>
              <span>{t("tl.docHint")}</span>
            </div>
          )}
          <div className="tr-pane-foot">
            <span className="tr-count">
              {scope === "selection" && from === "auto" && text.trim() ? (
                <span className="tl-detect"><Sparkle size={12} weight="fill" />{t("tl.detected", { script: scriptName(detected) })}</span>
              ) : scope === "selection" ? (
                <>{t("tr.chars", { n: text.length })}</>
              ) : null}
            </span>
            {scope === "selection" ? wordTip(
              <button type="button" className="tr-chip" disabled={!inWord || busy !== null} onClick={() => void loadFromWord()}>
                {busy === "load" ? <CircleNotch size={13} className="au-spin" /> : <ArrowSquareIn size={13} weight="bold" />}
                {t("tr.fromWord")}
              </button>,
            ) : null}
          </div>
        </div>

        <div className="tr-flow" aria-hidden><span><ArrowRight size={13} weight="bold" /></span></div>

        <div className={`tr-pane out${output ? " live" : ""}`}>
          <div className="tr-pane-top">
            <span className="tr-out-lang"><ScriptBadge script={to} />{scriptName(to)}</span>
          </div>
          {output && scope === "selection" ? (
            <div className="tl-output" aria-live="polite">{output}</div>
          ) : (
            <div className="tr-out-empty">
              <div className="tr-skel" aria-hidden><i /><i /><i /></div>
              <span>{t("tl.outputEmpty")}</span>
            </div>
          )}
          <div className="tr-pane-foot">
            {same ? <span className="tr-count tl-same">{t("tl.same")}</span> : null}
            <button type="button" className={`tr-chip${copied ? " ok" : ""}`} onClick={onCopy}
              disabled={!output || scope !== "selection"}>
              {copied ? <Check size={13} weight="bold" /> : <Copy size={13} weight="bold" />}
              {copied ? t("tl.copied") : t("common.copy")}
            </button>
            {wordTip(
              <button type="button" className="tr-chip" disabled={!inWord || !output || scope !== "selection" || busy !== null}
                onClick={() => void insertResult()}>
                {busy === "insert" ? <CircleNotch size={13} className="au-spin" /> : <FilePlus size={13} weight="bold" />}
                {t("common.insert")}
              </button>,
            )}
          </div>
        </div>

        {confirmDoc ? (
          <div className="tl-confirm" role="alertdialog" aria-label={t("tl.applyDoc")}>
            <span className="tl-confirm-ic"><WarningCircle size={18} weight="fill" /></span>
            <p>{t("tl.confirmDoc", { script: scriptName(to) })}</p>
            <div className="tl-confirm-actions">
              <button type="button" className="tr-chip" onClick={() => setConfirmDoc(false)}>{t("tl.cancel")}</button>
              <button type="button" className="tl-confirm-go" onClick={applyDocument}>{t("tl.confirm")}</button>
            </div>
          </div>
        ) : wordTip(
          <button type="button" className="tr-go" disabled={!inWord || busy !== null}
            onClick={() => (scope === "document" ? setConfirmDoc(true) : void applySelection())}>
            {busy === "selection" || busy === "document" ? <CircleNotch size={18} className="au-spin" /> : <TextAa size={18} weight="bold" />}
            {busy === "document" && progress ? t("tl.progress", progress)
              : busy ? t("tl.working")
              : scope === "document" ? t("tl.applyDoc") : t("tl.applySel")}
          </button>,
        )}

        {notice ? (
          <div className={`tl-notice ${notice.tone}`} role="status">
            {notice.tone === "ok" ? <CheckCircle size={16} weight="fill" /> : notice.tone === "error" ? <WarningCircle size={16} weight="fill" /> : <Info size={16} weight="fill" />}
            <span>{notice.text}</span>
          </div>
        ) : null}
      </section>

      <section className="tl-rules">
        <h3 className="tl-rules-title">{t("tl.rules")}</h3>
        <div className="tl-rules-grid">
          {RULES.map((r) => (
            <div key={r} className="tl-rule">
              <span className="tl-rule-old">{r}</span>
              <span className="tl-rule-new">{convert(r, "old", "new")}</span>
              <span className="tl-rule-cyr">{convert(r, "old", "cyr")}</span>
            </div>
          ))}
        </div>
        <ul className="tl-trust">
          <li><CloudSlash size={14} weight="bold" />{t("tl.offline")}</li>
          <li><Lightning size={14} weight="bold" />{t("tl.noAi")}</li>
          <li><LockSimple size={14} weight="bold" />{t("tl.private")}</li>
        </ul>
      </section>
    </div>
  );
}
