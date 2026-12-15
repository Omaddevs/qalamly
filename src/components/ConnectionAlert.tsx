import { makeStyles, Spinner } from "@fluentui/react-components";
import { ArrowClockwise20Regular, Warning24Filled } from "@fluentui/react-icons";
import { useI18n } from "../i18n";
import { useBackend } from "../hooks/useBackend";
import { palette } from "../styles/palette";

const useStyles = makeStyles({
  root: {
    display: "grid",
    gridTemplateColumns: "auto 1fr auto",
    gridTemplateAreas: '"icon text button"',
    alignItems: "center",
    columnGap: "12px",
    rowGap: "10px",
    "@media (max-width: 420px)": {
      gridTemplateColumns: "auto 1fr",
      gridTemplateAreas: '"icon text" ". button"',
    },
    padding: "12px 12px 12px 14px",
    borderRadius: "14px",
    border: `1px solid ${palette.warnBorder}`,
    backgroundColor: palette.warnBg,
  },
  icon: { gridArea: "icon", fontSize: "26px", color: palette.warnIcon },
  text: { gridArea: "text", display: "flex", flexDirection: "column", gap: "2px", minWidth: 0 },
  title: { fontSize: "14px", fontWeight: 700, color: palette.text },
  body: { fontSize: "13px", color: palette.textSecondary },
  retry: {
    gridArea: "button",
    justifySelf: "start",
    display: "inline-flex",
    alignItems: "center",
    gap: "6px",
    flexShrink: 0,
    height: "34px",
    padding: "0 12px",
    borderRadius: "10px",
    border: `1px solid ${palette.border}`,
    backgroundColor: palette.surface,
    color: palette.text,
    fontFamily: "inherit",
    fontSize: "13px",
    fontWeight: 500,
    cursor: "pointer",
    ":hover": { backgroundColor: palette.surfaceAlt },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "2px" },
    ":disabled": { cursor: "wait", opacity: 0.7 },
  },
});

/** Shown wherever a feature needs the backend and it isn't connected. Renders nothing when connected. */
export function ConnectionAlert() {
  const s = useStyles();
  const { t } = useI18n();
  const { status, recheck } = useBackend();
  if (status === "connected") return null;
  const checking = status === "checking";

  return (
    <div className={s.root} role="status">
      <Warning24Filled className={s.icon} aria-hidden />
      <div className={s.text}>
        <span className={s.title}>{status === "unreachable" ? t("conn.unreachableTitle") : t("conn.title")}</span>
        <span className={s.body}>{t("conn.body")}</span>
      </div>
      <button type="button" className={s.retry} onClick={recheck} disabled={checking}>
        {checking ? <Spinner size="extra-tiny" /> : <ArrowClockwise20Regular aria-hidden />}
        {t("conn.retry")}
      </button>
    </div>
  );
}
