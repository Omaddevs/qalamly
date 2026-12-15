import { makeStyles, mergeClasses, Popover, PopoverSurface, PopoverTrigger, Text } from "@fluentui/react-components";
import { ChevronDown16Regular } from "@fluentui/react-icons";
import { useI18n } from "../i18n";
import { useBackend } from "../hooks/useBackend";
import { HostStatus } from "./HostStatus";
import type { HostInfo } from "../services/office/officeHost";
import { palette } from "../styles/palette";

const useStyles = makeStyles({
  pill: {
    display: "inline-flex",
    alignItems: "center",
    gap: "7px",
    height: "30px",
    padding: "0 10px 0 12px",
    borderRadius: "999px",
    border: "none",
    backgroundColor: palette.limeSoft,
    color: palette.text,
    fontFamily: "inherit",
    fontSize: "13px",
    fontWeight: 500,
    whiteSpace: "nowrap",
    cursor: "pointer",
    flexShrink: 0,
    ":hover": { backgroundColor: "#E8F8D2" },
    "@media (max-width: 400px)": { gap: "5px", padding: "0 7px 0 9px", fontSize: "12px", height: "28px" },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "2px" },
  },
  dot: { width: "8px", height: "8px", borderRadius: "50%", flexShrink: 0 },
  ok: { backgroundColor: palette.dotOk },
  warn: { backgroundColor: palette.dotWarn },
  surface: { width: "280px", padding: "14px", display: "flex", flexDirection: "column", gap: "10px" },
});

export function StatusPill({ host }: { host: HostInfo | null }) {
  const s = useStyles();
  const { t } = useI18n();
  const { status } = useBackend();
  const label =
    status === "connected" ? t("header.status.connected")
    : status === "checking" ? t("header.status.checking")
    : t("header.status.disconnected");

  return (
    <Popover positioning="below-start" withArrow>
      <PopoverTrigger disableButtonEnhancement>
        <button type="button" className={s.pill} aria-label={`${t("header.status.details")}: ${label}`}>
          <span className={mergeClasses(s.dot, status === "connected" ? s.ok : s.warn)} aria-hidden />
          {label}
          <ChevronDown16Regular aria-hidden />
        </button>
      </PopoverTrigger>
      <PopoverSurface className={s.surface}>
        <Text weight="semibold">{t("header.status.details")}</Text>
        <HostStatus info={host} />
      </PopoverSurface>
    </Popover>
  );
}
