import { useState } from "react";
import { Menu, MenuItemRadio, MenuList, MenuPopover, MenuTrigger, Tooltip } from "@fluentui/react-components";
import {
  ArrowRight, ArrowsLeftRight, CaretDown, ArrowSquareIn, Copy, FilePlus, FileText, Sparkle, TextT, Translate,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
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

function LangPicker<T extends SourceLanguage>({
  value, options, onChange, caption, ariaLabel,
}: { value: T; options: readonly T[]; onChange: (v: T) => void; caption: string; ariaLabel: string }) {
  const { t } = useI18n();
  const name = (c: SourceLanguage) => (c === "auto" ? t("tr.autoShort") : t(languageLabelKey(c)));
  return (
    <Menu
      checkedValues={{ lang: [value] }}
      onCheckedValueChange={(_, d) => d.checkedItems[0] && onChange(d.checkedItems[0] as T)}
      positioning={{ position: "below", align: "start", offset: 6 }}
    >
      <MenuTrigger disableButtonEnhancement>
        <button type="button" className="tr-lang" aria-label={ariaLabel}>
          <LangBadge code={value} />
          <span className="tr-lang-text">
            <span className="tr-lang-cap">{caption}</span>
            <span className="tr-lang-name">{name(value)}</span>
          </span>
          <CaretDown size={13} weight="bold" className="tr-lang-caret" />
        </button>
      </MenuTrigger>
      <MenuPopover className="tr-menu">
        <MenuList>
          {options.map((c) => (
            <MenuItemRadio key={c} name="lang" value={c} icon={<LangBadge code={c} />}>{name(c)}</MenuItemRadio>
          ))}
        </MenuList>
      </MenuPopover>
    </Menu>
  );
}

export function TranslationView() {
  const { t } = useI18n();
  const { connected } = useBackend();
  const [source, setSource] = useState<SourceLanguage>("auto");
  const [target, setTarget] = useState<TranslationLanguage>("en");
  const [scope, setScope] = useState<Scope>("selection");
  const [text, setText] = useState("");
  const [spin, setSpin] = useState(0);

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
          <LangPicker value={source} options={["auto", ...TRANSLATION_LANGUAGES] as SourceLanguage[]}
            onChange={setSource} caption={t("tr.fromCap")} ariaLabel={t("tr.pickSource")} />
          <Tooltip content={t("tr.swap")} relationship="label">
            <button type="button" className="tr-swap" onClick={swap} disabled={source === "auto"}>
              <ArrowsLeftRight size={16} weight="bold" style={{ transform: `rotate(${spin * 180}deg)` }} />
            </button>
          </Tooltip>
          <LangPicker value={target} options={TRANSLATION_LANGUAGES}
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
