import { ArrowClockwise, CircleNotch, CloudSlash } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useBackend } from "../hooks/useBackend";

/** Shown wherever a feature needs the backend and it isn't connected. Renders nothing when connected. */
export function ConnectionAlert() {
  const { t } = useI18n();
  const { status, recheck } = useBackend();
  if (status === "connected") return null;
  const checking = status === "checking";
  return (
    <div className="qa-notice" role="status">
      <span className="qa-notice-ic"><CloudSlash size={22} weight="duotone" /></span>
      <span className="qa-notice-title">{status === "unreachable" ? t("conn.unreachableTitle") : t("conn.title")}</span>
      <span className="qa-notice-body">{t("conn.body")}</span>
      <div className="qa-notice-actions">
        <button type="button" className="btn primary sm" onClick={recheck} disabled={checking}>
          {checking ? <CircleNotch size={16} weight="bold" style={{ animation: "qa-spin 0.9s linear infinite" }} /> : <ArrowClockwise size={16} weight="bold" />}
          {t("conn.retry")}
        </button>
      </div>
    </div>
  );
}
