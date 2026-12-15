import { makeStyles } from "@fluentui/react-components";
import { Sparkle28Filled } from "@fluentui/react-icons";
import { useI18n } from "../../i18n";
import { palette } from "../../styles/palette";

const useStyles = makeStyles({
  root: {
    position: "relative",
    overflow: "hidden",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    textAlign: "center",
    padding: "30px 20px 22px",
    borderRadius: "24px 24px 0 0",
    backgroundImage: [
      "radial-gradient(120% 90% at 0% 0%, #E6F9C6 0%, rgba(230,249,198,0) 55%)",
      "radial-gradient(90% 80% at 100% 0%, #EFFBDD 0%, rgba(239,251,221,0) 60%)",
    ].join(", "),
    "::before": {
      content: '""',
      position: "absolute",
      inset: 0,
      backgroundImage: [
        "linear-gradient(rgba(77,138,22,0.06) 1px, transparent 1px)",
        "linear-gradient(90deg, rgba(77,138,22,0.06) 1px, transparent 1px)",
      ].join(", "),
      backgroundSize: "26px 26px",
      maskImage: "radial-gradient(80% 70% at 90% 30%, #000 0%, transparent 75%)",
      WebkitMaskImage: "radial-gradient(80% 70% at 90% 30%, #000 0%, transparent 75%)",
      pointerEvents: "none",
    },
  },
  badge: {
    position: "relative",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    width: "56px",
    height: "56px",
    marginBottom: "18px",
    borderRadius: "16px",
    backgroundImage: "linear-gradient(140deg, #D9FA9C 0%, #B4EC62 100%)",
    boxShadow: "0 10px 24px rgba(155, 225, 93, 0.45)",
    color: "#2F6A0A",
    fontSize: "30px",
  },
  title: {
    position: "relative",
    margin: 0,
    fontSize: "clamp(24px, 7.4vw, 31px)",
    lineHeight: 1.16,
    fontWeight: 800,
    letterSpacing: "-0.6px",
    color: palette.text,
  },
  underlined: { position: "relative", display: "inline-block", paddingBottom: "4px" },
  swoosh: { position: "absolute", left: "-4%", bottom: "-6px", width: "108%", height: "12px" },
  subtitle: {
    position: "relative",
    margin: "14px 0 0",
    fontSize: "14.5px",
    lineHeight: 1.45,
    color: palette.textMuted,
  },
});

export function ChatHero() {
  const s = useStyles();
  const { t } = useI18n();
  return (
    <div className={s.root}>
      <div className={s.badge} aria-hidden>
        <Sparkle28Filled />
      </div>
      <h2 className={s.title}>
        {t("chat.heroLine1")}
        <br />
        <span className={s.underlined}>
          {t("chat.heroLine2")}
          <svg className={s.swoosh} viewBox="0 0 200 12" preserveAspectRatio="none" aria-hidden>
            <path d="M3 8 C 50 3, 120 2, 197 6" stroke={palette.limeStrong} strokeWidth="4" strokeLinecap="round" fill="none" />
          </svg>
        </span>
      </h2>
      <p className={s.subtitle}>{t("chat.heroSubtitle")}</p>
    </div>
  );
}
