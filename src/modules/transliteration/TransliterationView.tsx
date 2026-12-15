import { useEffect, useMemo, useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import {
  ArrowRight, ArrowsLeftRight, ArrowSquareIn, Check, CloudSlash, Copy, FilePlus, FileText, Lightning,
  LockSimple, Sparkle, TextAa, TextT,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { PickerButton, type PickerItem } from "../../components/PickerButton";
import type { Scope } from "../../types/scope";
import { convert, detectScript, SCRIPTS, type Script } from "./alifbo";

type FromScript = Script | "auto";

const MAX_CHARS = 20000;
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

export function TransliterationView() {
  const { t } = useI18n();
  const [from, setFrom] = useState<FromScript>("auto");
  const [to, setTo] = useState<Script>("new");
  const [scope, setScope] = useState<Scope>("selection");
  const [text, setText] = useState("");
  const [copied, setCopied] = useState(false);
  const [spin, setSpin] = useState(0);

  const scriptName = (s: FromScript) => t(`tl.script.${s}` as MessageKey);
  const detected = detectScript(text);
  const effectiveFrom: Script = from === "auto" ? detected : from;
  const output = useMemo(() => convert(text, effectiveFrom, to), [text, effectiveFrom, to]);
  const same = text.trim().length > 0 && effectiveFrom === to;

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

  const stage3 = t("common.comingInStage", { stage: 3 });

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
            <textarea className="tr-input" value={text} maxLength={MAX_CHARS} spellCheck={false}
              placeholder={t("tl.placeholder")} onChange={(e) => setText(e.target.value)} />
          ) : (
            <div className="tr-doc">
              <span className="tr-doc-ic"><FileText size={22} weight="duotone" /></span>
              <span>{t("tr.docHint")}</span>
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
            <Tooltip content={t("tr.fromWordSoon")} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled>
                <ArrowSquareIn size={13} weight="bold" />{t("tr.fromWord")}
              </button>
            </Tooltip>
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
            <Tooltip content={stage3} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled><FilePlus size={13} weight="bold" />{t("common.insert")}</button>
            </Tooltip>
          </div>
        </div>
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
