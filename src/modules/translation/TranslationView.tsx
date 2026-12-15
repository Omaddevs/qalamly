import { useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import {
  ArrowRight, ArrowsLeftRight, ArrowSquareIn, Copy, FilePlus, FileText, Sparkle, TextT, Translate,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { PickerButton, type PickerItem } from "../../components/PickerButton";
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

export function TranslationView() {
  const { t } = useI18n();
  const { connected } = useBackend();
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
  const canRun = connected && !sameLang && (scope === "document" || text.trim().length > 0);
  const stage3 = t("common.comingInStage", { stage: 3 });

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
            <Tooltip content={t("tr.fromWordSoon")} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled>
                <ArrowSquareIn size={13} weight="bold" />{t("tr.fromWord")}
              </button>
            </Tooltip>
          </div>
        </div>

        <div className="tr-flow" aria-hidden><span><ArrowRight size={13} weight="bold" /></span></div>

        <div className="tr-pane out">
          <div className="tr-pane-top">
            <span className="tr-out-lang"><LangBadge code={target} />{t(languageLabelKey(target))}</span>
          </div>
          <div className="tr-out-empty">
            <div className="tr-skel" aria-hidden><i /><i /><i /></div>
            <span>{t("tr.outputPlaceholder")}</span>
          </div>
          <div className="tr-pane-foot">
            <Tooltip content={stage3} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled><Copy size={13} weight="bold" />{t("common.copy")}</button>
            </Tooltip>
            <Tooltip content={stage3} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled><FilePlus size={13} weight="bold" />{t("common.insert")}</button>
            </Tooltip>
          </div>
        </div>

        <button type="button" className="tr-go" disabled={!canRun}>
          <Translate size={18} weight="bold" />
          {t("tr.run")}
        </button>
        {sameLang ? <p className="tr-hint">{t("tr.sameLang")}</p> : null}
      </section>

      <ConnectionAlert compact />
    </div>
  );
}
