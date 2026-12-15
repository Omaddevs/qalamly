import { Popover, PopoverSurface, PopoverTrigger } from "@fluentui/react-components";
import { CaretDown, CircleNotch, CloudCheck, CloudSlash, ShieldCheck } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useBackend } from "../hooks/useBackend";
import { ConnectionTiles } from "./ConnectionTiles";
import type { HostInfo } from "../services/office/officeHost";

/** Backend status — the web app's sync badge; opens connection details. */
export function StatusPill({ host }: { host: HostInfo | null }) {
  const { t } = useI18n();
  const { status } = useBackend();
  const view =
    status === "connected" ? { cls: "ok", Icon: CloudCheck, label: t("header.status.connected") }
    : status === "checking" ? { cls: "busy", Icon: CircleNotch, label: t("header.status.checking") }
    : { cls: "off", Icon: CloudSlash, label: t("header.status.disconnected") };

  return (
    <Popover positioning={{ position: "below", align: "start", offset: 8 }}>
      <PopoverTrigger disableButtonEnhancement>
        <button type="button" className={`sync-badge ${view.cls}`} aria-label={`${t("header.status.details")}: ${view.label}`}>
          <view.Icon size={15} weight={view.cls === "busy" ? "bold" : "duotone"} aria-hidden />
          <span>{view.label}</span>
          <CaretDown size={11} weight="bold" className="caret" aria-hidden />
        </button>
      </PopoverTrigger>
      <PopoverSurface className="sp-pop">
        <div className="sp-head">
          <span className="sp-head-ic"><ShieldCheck size={18} weight="fill" /></span>
          <span className="sp-head-text">
            <b>{t("header.status.details")}</b>
            <small>{t("header.status.sub")}</small>
          </span>
        </div>
        <ConnectionTiles host={host} />
      </PopoverSurface>
    </Popover>
  );
}
