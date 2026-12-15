import { makeStyles, Text, tokens } from "@fluentui/react-components";
import { Header } from "../components/Header";
import { HostStatus } from "../components/HostStatus";
import { useOfficeHost } from "../hooks/useOfficeHost";
import { useI18n } from "../i18n";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", minHeight: "100%" },
  content: { display: "flex", flexDirection: "column", gap: "12px", padding: "16px" },
  notice: { color: tokens.colorNeutralForeground3 },
});

export function App() {
  const styles = useStyles();
  const info = useOfficeHost();
  const { t } = useI18n();
  return (
    <div className={styles.root}>
      <Header />
      <main className={styles.content}>
        <HostStatus info={info} />
        <Text size={200} className={styles.notice}>{t("status.stageNotice")}</Text>
      </main>
    </div>
  );
}
