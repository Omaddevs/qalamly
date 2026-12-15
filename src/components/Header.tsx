import { makeStyles, Text, tokens } from "@fluentui/react-components";
import { Logo } from "./Logo";
import { useI18n } from "../i18n";

const useStyles = makeStyles({
  root: {
    display: "flex",
    alignItems: "center",
    gap: "10px",
    padding: "12px 16px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  titles: { display: "flex", flexDirection: "column", lineHeight: 1.2 },
  tagline: { color: tokens.colorNeutralForeground3 },
});

export function Header() {
  const styles = useStyles();
  const { t } = useI18n();
  return (
    <header className={styles.root}>
      <Logo />
      <div className={styles.titles}>
        <Text weight="semibold" size={400}>{t("app.name")}</Text>
        <Text size={200} className={styles.tagline}>{t("app.tagline")}</Text>
      </div>
    </header>
  );
}
