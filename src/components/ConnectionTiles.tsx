import {
  ArrowClockwise, CheckCircle, CircleNotch, Cloud, CloudSlash, MicrosoftExcelLogo, MicrosoftPowerpointLogo, MicrosoftWordLogo, Warning,
} from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useBackend } from "../hooks/useBackend";
import { getApiConfig } from "../services/api/config";
import { meetsVersion, MIN_EXCEL_API, MIN_PPT_API, type HostInfo } from "../services/office/officeHost";

/** Technical details (host facts, server URL) are for developers; users see them only when something is wrong. */
const SHOW_TECH = import.meta.env.DEV;

/** Word and qalamly server status, shown in Settings and in the header's status popover. */
export function ConnectionTiles({ host }: { host: HostInfo | null }) {
  const { t } = useI18n();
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
  const app = host?.app === "excel" ? "excel" : host?.app === "powerpoint" ? "ppt" : "word";
  const apiVersion = app === "excel" ? host?.excelApi ?? null : app === "ppt" ? host?.pptApi ?? null : host?.wordApi ?? null;
  const apiOk = meetsVersion(apiVersion, app === "excel" ? MIN_EXCEL_API : app === "ppt" ? MIN_PPT_API : undefined);
  const AppLogo = app === "excel" ? MicrosoftExcelLogo : app === "ppt" ? MicrosoftPowerpointLogo : MicrosoftWordLogo;

  return (
    <div className="st-conn">
      <div className={`st-tile ${word.tone}`}>
        <div className="st-tile-head">
          <span className={`st-tile-ic ${app}`}>
            <AppLogo size={20} weight="fill" />
          </span>
          <span className="st-tile-text">
            <span className="st-tile-name">{t(`set.${app}`)}</span>
            <span className={`st-pill ${word.tone}`}><i />{word.label}</span>
          </span>
        </div>
        {host?.inOffice ? (SHOW_TECH || !apiOk) && (
          <>
            <dl className="st-facts" data-testid="host-status">
              <div><dt>{t("status.platform")}</dt><dd>{host.platform ?? unknown}</dd></div>
              <div><dt>{t("status.version")}</dt><dd>{host.version ?? unknown}</dd></div>
              <div><dt>{t(`status.${app}Api`)}</dt><dd>{apiVersion ?? unknown}</dd></div>
            </dl>
            <div className={`st-req ${apiOk ? "ok" : "warn"}`}>
              {apiOk ? <CheckCircle size={14} weight="fill" /> : <Warning size={14} weight="fill" />}
              {t(`set.${app}Api${apiOk ? "Ok" : "Low"}`, { v: apiVersion ?? "?" })}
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
        {status !== "connected" && <p className="st-tile-note">{t("conn.body")}</p>}
        {SHOW_TECH && api.ok && <code className="st-url">{api.baseUrl}</code>}
        {(SHOW_TECH || status !== "connected") && <button type="button" className="tr-chip st-recheck" onClick={recheck} disabled={status === "checking"}>
          {status === "checking"
            ? <CircleNotch size={13} weight="bold" style={{ animation: "qa-spin 0.9s linear infinite" }} />
            : <ArrowClockwise size={13} weight="bold" />}
          {t("set.recheck")}
        </button>}
      </div>
    </div>
  );
}
