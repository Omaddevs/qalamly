import { Popover, PopoverSurface, PopoverTrigger, Text } from "@fluentui/react-components";
import { CaretDown, CircleNotch, CloudCheck, CloudSlash } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useBackend } from "../hooks/useBackend";
import { HostStatus } from "./HostStatus";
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
    <Popover positioning="below-start" withArrow>
      <PopoverTrigger disableButtonEnhancement>
        <button type="button" className={`sync-badge ${view.cls}`} aria-label={`${t("header.status.details")}: ${view.label}`}>
          <view.Icon size={15} weight={view.cls === "busy" ? "bold" : "duotone"} aria-hidden />
          <span>{view.label}</span>
          <CaretDown size={11} weight="bold" className="caret" aria-hidden />
        </button>
      </PopoverTrigger>
      <PopoverSurface style={{ width: 280, padding: 14, display: "flex", flexDirection: "column", gap: 10, borderRadius: 16 }}>
        <Text weight="semibold">{t("header.status.details")}</Text>
        <HostStatus info={host} />
      </PopoverSurface>
    </Popover>
  );
}
