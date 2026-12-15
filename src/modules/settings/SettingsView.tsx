import {
  Check, Eye, FloppyDiskBack, GearSix, Globe, Key, LockSimple, PaperPlaneTilt, ShieldCheck,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { isLocale, LOCALE_NAMES, LOCALES, useI18n, type Locale, type MessageKey } from "../../i18n";
import type { HostInfo } from "../../services/office/officeHost";
import { ConnectionTiles } from "../../components/ConnectionTiles";
import { Wordmark } from "../../components/Logo";

/** Shown under each language name, written in that language. */
const GREETING: Record<Locale, string> = { uz: "Salom! Qalaysiz?", en: "Hello! How are you?", ru: "Привет! Как дела?" };
const PRIVACY: { icon: Icon; key: MessageKey }[] = [
  { icon: Key, key: "set.p.keys" },
  { icon: PaperPlaneTilt, key: "set.p.send" },
  { icon: FloppyDiskBack, key: "set.p.store" },
  { icon: Eye, key: "set.p.confirm" },
];

export function SettingsView({ host }: { host: HostInfo | null }) {
  const { t, locale, setLocale } = useI18n();
  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="st-gear" aria-hidden><GearSix size={30} weight="duotone" /></span>
        <span className="tr-greet"><GearSix size={15} weight="duotone" />{t("set.eyebrow")}</span>
        <h2 className="tr-title st-title">{t("set.title")} <em>{t("set.titleEm")}</em> {t("set.titleEnd")}</h2>
        <p className="tr-sub">{t("set.sub")}</p>
      </section>

      <section className="st-section">
        <h3 className="fm-card-title"><Globe size={15} weight="bold" />{t("set.language")}</h3>
        <div className="st-langs" role="radiogroup" aria-label={t("set.language")}>
          {Object.keys(LOCALES).filter(isLocale).map((l) => {
            const on = locale === l;
            return (
              <button key={l} type="button" role="radio" aria-checked={on} className={`st-lang${on ? " on" : ""}`}
                onClick={() => setLocale(l)} lang={l}>
                <span className={`tr-code c-${l}`}>{l.toUpperCase()}</span>
                <span className="st-lang-text">
                  <b>{LOCALE_NAMES[l]}</b>
                  <span>{GREETING[l]}</span>
                </span>
                <span className="st-radio">{on ? <Check size={12} weight="bold" /> : null}</span>
              </button>
            );
          })}
        </div>
      </section>

      <section className="st-section">
        <h3 className="fm-card-title"><ShieldCheck size={15} weight="bold" />{t("set.connection")}</h3>
        <ConnectionTiles host={host} />
      </section>

      <section className="st-section">
        <h3 className="fm-card-title"><LockSimple size={15} weight="bold" />{t("set.privacy")}</h3>
        <ul className="st-privacy">
          {PRIVACY.map(({ icon: Ic, key }) => (
            <li key={key}><span><Ic size={16} weight="duotone" /></span>{t(key)}</li>
          ))}
        </ul>
      </section>

      <section className="st-about">
        <div className="st-about-mark"><Wordmark size={24} /></div>
        <span className="st-about-sub">{t("set.addin")}</span>
        <span className="st-about-ver">{t("set.version")} {__APP_VERSION__}</span>
      </section>
    </div>
  );
}
