import { Badge, Card, makeStyles, MessageBar, MessageBarBody, Spinner, Text, tokens } from "@fluentui/react-components";
import { useI18n } from "../i18n";
import type { HostInfo } from "../services/office/officeHost";
import { getApiConfig } from "../services/api/config";

const useStyles = makeStyles({
  grid: { display: "grid", gridTemplateColumns: "auto 1fr", columnGap: "12px", rowGap: "6px" },
  label: { color: tokens.colorNeutralForeground3 },
});

export function HostStatus({ info }: { info: HostInfo | null }) {
  const styles = useStyles();
  const { t } = useI18n();
  const api = getApiConfig();

  if (!info) return <Spinner size="small" label={t("status.loading")} />;
  if (!info.inOffice) {
    return (
      <MessageBar intent="warning">
        <MessageBarBody>{t("status.notInOffice")}</MessageBarBody>
      </MessageBar>
    );
  }

  const unknown = t("common.unknown");
  return (
    <Card>
      <Text weight="semibold">{t("status.title")}</Text>
      <Badge appearance="tint" color="success">{t("status.connected")}</Badge>
      <div className={styles.grid} data-testid="host-status">
        <Text className={styles.label}>{t("status.host")}</Text><Text>{info.host ?? unknown}</Text>
        <Text className={styles.label}>{t("status.platform")}</Text><Text>{info.platform ?? unknown}</Text>
        <Text className={styles.label}>{t("status.version")}</Text><Text>{info.version ?? unknown}</Text>
        <Text className={styles.label}>{t("status.wordApi")}</Text><Text>{info.wordApi ?? unknown}</Text>
        <Text className={styles.label}>{t("status.backend")}</Text>
        <Text>{api.ok ? t("status.backendConfigured") : t("status.backendNotConfigured")}</Text>
      </div>
    </Card>
  );
}
