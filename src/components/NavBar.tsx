import type { FluentIcon } from "@fluentui/react-icons";
import {
  ArrowSwap24Regular, ChatSparkle24Regular, Grid24Regular, TextFontSize24Regular, Translate24Regular, Wand24Regular,
} from "@fluentui/react-icons";
import { makeStyles, mergeClasses } from "@fluentui/react-components";
import { useI18n } from "../i18n";
import { FEATURE_VIEWS, viewLabelKey, type FeatureView, type View } from "../types/navigation";
import { palette } from "../styles/palette";

const ICONS: Record<FeatureView, FluentIcon> = {
  chat: ChatSparkle24Regular,
  translate: Translate24Regular,
  translit: ArrowSwap24Regular,
  templates: Grid24Regular,
  writer: Wand24Regular,
  format: TextFontSize24Regular,
};

const useStyles = makeStyles({
  root: {
    display: "flex",
    gap: "2px",
    padding: "4px 8px 0",
    "@media (max-width: 420px)": { padding: "4px 4px 0", gap: 0 },
    backgroundColor: palette.surface,
    borderBottom: `1px solid ${palette.border}`,
    overflowX: "auto",
    scrollbarWidth: "none",
    "::-webkit-scrollbar": { display: "none" },
  },
  item: {
    position: "relative",
    flex: "1 0 auto",
    minWidth: "58px",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    gap: "4px",
    padding: "9px 6px 11px",
    border: "none",
    borderRadius: "14px 14px 0 0",
    backgroundColor: "transparent",
    color: palette.text,
    fontFamily: "inherit",
    fontSize: "12px",
    fontWeight: 500,
    whiteSpace: "nowrap",
    cursor: "pointer",
    transitionProperty: "background-color, color",
    transitionDuration: "150ms",
    ":hover": { backgroundColor: palette.limeSofter },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "-2px" },
    // Narrow panes: all six tabs must stay visible, so labels may wrap onto two lines.
    "@media (max-width: 420px)": {
      flex: "1 1 0",
      minWidth: 0,
      padding: "8px 2px 10px",
      fontSize: "11px",
      lineHeight: 1.15,
      whiteSpace: "normal",
      textAlign: "center",
      borderRadius: "12px 12px 0 0",
    },
  },
  active: {
    backgroundColor: palette.limeSoft,
    ":hover": { backgroundColor: palette.limeSoft },
    "::after": {
      content: '""',
      position: "absolute",
      left: "18%",
      right: "18%",
      bottom: 0,
      height: "4px",
      borderRadius: "4px 4px 0 0",
      backgroundColor: palette.limeStrong,
    },
  },
  icon: { fontSize: "24px", color: palette.textSecondary },
  iconActive: { color: palette.green },
});

export function NavBar({ active, onSelect }: { active: View; onSelect: (view: FeatureView) => void }) {
  const s = useStyles();
  const { t } = useI18n();
  return (
    <nav className={s.root} aria-label={t("nav.label")}>
      {FEATURE_VIEWS.map((view) => {
        const Icon = ICONS[view];
        const isActive = active === view;
        return (
          <button
            key={view}
            type="button"
            className={mergeClasses(s.item, isActive && s.active)}
            aria-current={isActive ? "page" : undefined}
            onClick={() => onSelect(view)}
          >
            <Icon className={mergeClasses(s.icon, isActive && s.iconActive)} aria-hidden />
            {t(viewLabelKey(view))}
          </button>
        );
      })}
    </nav>
  );
}
