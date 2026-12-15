import {
  ArrowClockwise, Check, CheckCircle, CircleNotch, CloudSlash, Cloud, Eye, FloppyDiskBack, GearSix, Globe,
  Key, LockSimple, MicrosoftWordLogo, PaperPlaneTilt, ShieldCheck, Warning,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { isLocale, LOCALE_NAMES, LOCALES, useI18n, type Locale, type MessageKey } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { getApiConfig } from "../../services/api/config";
import { meetsVersion, type HostInfo } from "../../services/office/officeHost";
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
  const { status, recheck } = useBackend();
  const api = getApiConfig();
  const unknown = t("common.unknown");

  const word = !host
    ? { tone: "busy", label: t("set.loading") }
    : host.inOffice ? { tone: "ok", label: t("set.ok") } : { tone: "warn", label: t("set.notInWord") };
  const server = {
    connected: { tone: "ok", label: t("set.ok") },
    checking: { tone: "busy", label: t("set.checking") },
    unreachable: { tone: "warn", label: t("set.unreachable") },
    notConfigured: { tone: "off", label: t("set.off") },
  }[status];
  const apiOk = meetsVersion(host?.wordApi ?? null);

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
        <div className="st-conn">
          <div className={`st-tile ${word.tone}`}>
            <div className="st-tile-head">
              <span className="st-tile-ic word"><MicrosoftWordLogo size={20} weight="fill" /></span>
              <span className="st-tile-text">
                <span className="st-tile-name">{t("set.word")}</span>
                <span className={`st-pill ${word.tone}`}><i />{word.label}</span>
              </span>
            </div>
            {host?.inOffice ? (
              <>
                <dl className="st-facts" data-testid="host-status">
                  <div><dt>{t("status.platform")}</dt><dd>{host.platform ?? unknown}</dd></div>
                  <div><dt>{t("status.version")}</dt><dd>{host.version ?? unknown}</dd></div>
                  <div><dt>{t("status.wordApi")}</dt><dd>{host.wordApi ?? unknown}</dd></div>
                </dl>
                <div className={`st-req ${apiOk ? "ok" : "warn"}`}>
                  {apiOk ? <CheckCircle size={14} weight="fill" /> : <Warning size={14} weight="fill" />}
                  {t(apiOk ? "set.wordApiOk" : "set.wordApiLow", { v: host.wordApi ?? "?" })}
                </div>
              </>
            ) : host ? <p className="st-tile-note">{t("status.notInOffice")}</p> : null}
          </div>

          <div className={`st-tile ${server.tone}`}>
            <div className="st-tile-head">
              <span className="st-tile-ic server">{status === "connected" ? <Cloud size={20} weight="fill" /> : <CloudSlash size={20} weight="fill" />}</span>
              <span className="st-tile-text">
                <span className="st-tile-name">{t("set.server")}</span>
                <span className={`st-pill ${server.tone}`}><i />{server.label}</span>
              </span>
            </div>
            {api.ok ? <code className="st-url">{api.baseUrl}</code> : <p className="st-tile-note">{t("conn.body")}</p>}
            <button type="button" className="tr-chip st-recheck" onClick={recheck} disabled={status === "checking"}>
              {status === "checking"
                ? <CircleNotch size={13} weight="bold" style={{ animation: "qa-spin 0.9s linear infinite" }} />
                : <ArrowClockwise size={13} weight="bold" />}
              {t("set.recheck")}
            </button>
          </div>
        </div>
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
