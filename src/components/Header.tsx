import { makeStyles, Tooltip } from "@fluentui/react-components";
import { Person24Regular, Settings24Regular } from "@fluentui/react-icons";
import { Logo } from "./Logo";
import { IconButton } from "./IconButton";
import { StatusPill } from "./StatusPill";
import { useI18n } from "../i18n";
import type { View } from "../types/navigation";
import type { HostInfo } from "../services/office/officeHost";
import { palette } from "../styles/palette";

const useStyles = makeStyles({
  root: {
    display: "flex",
    alignItems: "center",
    gap: "10px",
    padding: "14px 14px 12px 16px",
    backgroundColor: palette.surface,
    "@media (max-width: 400px)": { gap: "8px", padding: "12px 10px 10px 12px" },
  },
  brand: { margin: 0, display: "flex", flexShrink: 0 },
  spacer: { flexGrow: 1, minWidth: "4px" },
  actions: { display: "flex", gap: "8px", flexShrink: 0, "@media (max-width: 400px)": { gap: "6px" } },
  button: { "@media (max-width: 400px)": { width: "34px", height: "34px", borderRadius: "10px" } },
});

export function Header(props: { active: View; onOpen: (view: View) => void; host: HostInfo | null }) {
  const s = useStyles();
  const { t } = useI18n();
  return (
    <header className={s.root}>
      <h1 className={s.brand}><Logo /></h1>
      <StatusPill host={props.host} />
      <div className={s.spacer} />
      <div className={s.actions}>
        <Tooltip content={t("nav.settings")} relationship="label">
          <IconButton className={s.button} icon={<Settings24Regular />} active={props.active === "settings"} onClick={() => props.onOpen("settings")} />
        </Tooltip>
        <Tooltip content={t("nav.account")} relationship="label">
          <IconButton className={s.button} icon={<Person24Regular />} active={props.active === "account"} onClick={() => props.onOpen("account")} />
        </Tooltip>
      </div>
    </header>
  );
}
