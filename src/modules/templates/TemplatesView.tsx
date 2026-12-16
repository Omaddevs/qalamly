import { useMemo, useRef, useState } from "react";
import {
  ArrowRight, Briefcase, FileDoc, Files, Info, Scan, Stamp, Layout, MagnifyingGlass, SquaresFour, UserCircle, X,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { TemplateThumbnail } from "./TemplateThumbnail";
import { TemplateComposer } from "./TemplateComposer";
import { ScanView } from "../scan/ScanView";
import { MergeView } from "../merge/MergeView";
import { searchTemplates, TEMPLATE_CATEGORIES, TEMPLATES, type TemplateCategory, type TemplateInfo } from "./catalog";

type Filter = TemplateCategory | "all";

const categoryKey = (c: TemplateCategory) => `tpl.cat.${c}` as MessageKey;

/** Category colour: accent for the page sketch, soft for the card's backdrop. */
const TONE: Record<TemplateCategory, { accent: string; soft: string }> = {
  official: { accent: "#8db310", soft: "#f4fcdb" },
  business: { accent: "#3b6fe0", soft: "#e8efff" },
  personal: { accent: "#8a5cf0", soft: "#f0eafe" },
};
const ICON: Record<Filter, Icon> = {
  all: SquaresFour, official: Stamp, business: Briefcase, personal: UserCircle,
};

/** Three real catalogue thumbnails fanned out behind the header text. */
function HeaderStack() {
  const picks = useMemo(() => {
    const first = (c: TemplateCategory) => TEMPLATES.find((t) => t.category === c);
    return (["business", "official", "personal"] as const).map(first).filter((t): t is TemplateInfo => !!t);
  }, []);
  return (
    <div className="tp-stack" aria-hidden>
      {picks.map((tpl, i) => (
        <span key={tpl.id} className={`tp-stack-page p${i}`}>
          <TemplateThumbnail layout={tpl.layout} width={56} {...TONE[tpl.category]} />
        </span>
      ))}
    </div>
  );
}

export function TemplatesView({ inWord = false, onOpenAccount }: { inWord?: boolean; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const [selected, setSelected] = useState<TemplateInfo | null>(null);
  const [scanning, setScanning] = useState(false);
  const [merging, setMerging] = useState(false);
  const [query, setQuery] = useState("");
  const [category, setCategory] = useState<Filter>("all");
  const inputRef = useRef<HTMLInputElement>(null);

  const results = useMemo(() => searchTemplates(TEMPLATES, query, category), [query, category]);
  const counts = useMemo(() => {
    const n = (c: Filter) => searchTemplates(TEMPLATES, query, c).length;
    return { all: n("all"), official: n("official"), business: n("business"), personal: n("personal") };
  }, [query]);

  const filters: Filter[] = ["all", ...TEMPLATE_CATEGORIES];
  const reset = () => {
    setQuery("");
    setCategory("all");
    inputRef.current?.focus();
  };

  if (merging) return <MergeView inWord={inWord} onBack={() => setMerging(false)} />;
  if (scanning) return <ScanView inWord={inWord} onOpenAccount={onOpenAccount} onBack={() => setScanning(false)} />;
  if (selected) {
    return <TemplateComposer template={selected} inWord={inWord} onOpenAccount={onOpenAccount} onBack={() => setSelected(null)} />;
  }

  return (
    <div className="tr">
      <section className="tr-head tp-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <HeaderStack />
        <span className="tr-greet"><Layout size={15} weight="duotone" />{t("tpl.eyebrow", { count: TEMPLATES.length })}</span>
        <h2 className="tr-title tp-title">{t("tpl.title")} <em>{t("tpl.titleEm")}</em> {t("tpl.titleEnd")}</h2>
        <p className="tr-sub">{t("tpl.sub")}</p>
      </section>

      <button type="button" className="sc-entry" onClick={() => setScanning(true)}>
        <span className="sc-entry-ic"><Scan size={22} weight="duotone" /></span>
        <span className="sc-entry-text">
          <b>{t("scan.entry")}</b>
          <span>{t("scan.entryHint")}</span>
        </span>
        <ArrowRight size={16} weight="bold" />
      </button>
      <button type="button" className="sc-entry" onClick={() => setMerging(true)}>
        <span className="sc-entry-ic"><Files size={22} weight="duotone" /></span>
        <span className="sc-entry-text">
          <b>{t("mm.entry")}</b>
          <span>{t("mm.entryHint")}</span>
        </span>
        <ArrowRight size={16} weight="bold" />
      </button>

      <div className="tp-tools">
        <label className="tp-search">
          <MagnifyingGlass size={17} weight="bold" />
          <input ref={inputRef} type="search" value={query} placeholder={t("tpl.search")}
            onChange={(e) => setQuery(e.target.value)} aria-label={t("tpl.search")} />
          {query ? (
            <button type="button" className="tp-search-clear" onClick={() => setQuery("")} aria-label={t("tpl.clear")}>
              <X size={13} weight="bold" />
            </button>
          ) : null}
        </label>
        <div className="tp-filters" role="tablist">
          {filters.map((c) => {
            const Ic = ICON[c];
            const on = category === c;
            return (
              <button key={c} type="button" role="tab" aria-selected={on} className={`tp-filter${on ? " on" : ""}`}
                onClick={() => setCategory(c)}>
                <Ic size={15} weight={on ? "fill" : "bold"} />
                {c === "all" ? t("tpl.all") : t(categoryKey(c))}
                <span className="tp-filter-n">{counts[c]}</span>
              </button>
            );
          })}
        </div>
      </div>

      <div className="tp-soon"><Info size={16} weight="fill" /><span>{t("tpl.soon")}</span></div>

      <div className="tp-count">{t("tpl.count", { count: results.length })}</div>

      {results.length === 0 ? (
        <div className="tp-empty">
          <span className="tp-empty-ic"><MagnifyingGlass size={26} weight="duotone" /></span>
          <b>{t("tpl.empty")}</b>
          <span>{t("tpl.emptyHint")}</span>
          <button type="button" className="btn primary sm" onClick={reset}>{t("tpl.clear")}</button>
        </div>
      ) : (
        <ul className="tp-grid">
          {results.map((tpl, i) => {
            const tone = TONE[tpl.category];
            const CatIcon = ICON[tpl.category];
            return (
              <li key={tpl.id} className="tp-card" style={{ animationDelay: `${Math.min(i, 10) * 35}ms`, ["--tp-soft" as string]: tone.soft, ["--tp-accent" as string]: tone.accent }}>
                <button type="button" className="tp-card-btn" onClick={() => setSelected(tpl)} aria-label={`${t("tpl.use")}: ${tpl.title[locale]}`}>
                <div className="tp-preview">
                  <span className="tp-page"><TemplateThumbnail layout={tpl.layout} width={66} {...tone} /></span>
                  <span className="tp-format"><FileDoc size={12} weight="fill" />{tpl.format}</span>
                </div>
                <div className="tp-body">
                  <span className="tp-cat"><CatIcon size={12} weight="fill" />{t(categoryKey(tpl.category))}</span>
                  <h3 className="tp-name">{tpl.title[locale]}</h3>
                  <p className="tp-desc">{tpl.description[locale]}</p>
                  <div className="tp-langs" title={t("tpl.language")}>
                    {tpl.languages.map((l) => <span key={l}>{l.toUpperCase()}</span>)}
                  </div>
                </div>
                </button>
              </li>
            );
          })}
        </ul>
      )}
    </div>
  );
}
