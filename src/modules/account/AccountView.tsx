import { Avatar, Button, Caption1, Card, makeStyles, Text, tokens } from "@fluentui/react-components";
import { User } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { ViewLayout } from "../../components/ViewLayout";

const useStyles = makeStyles({
  user: { display: "flex", alignItems: "center", gap: "12px" },
  muted: { color: tokens.colorNeutralForeground3 },
});

export function AccountView() {
  const styles = useStyles();
  const { t } = useI18n();
  return (
    <ViewLayout title={t("nav.account")}>
      <div className={styles.user}>
        <Avatar size={40} icon={<User size={22} weight="duotone" />} color="neutral" />
        <Text weight="semibold">{t("acc.notSignedIn")}</Text>
      </div>
      <Button appearance="primary" disabled>{t("acc.signIn")}</Button>
      <Caption1 className={styles.muted}>{t("acc.signInNote")}</Caption1>
      <Card>
        <Text weight="semibold">{t("acc.subscription")}</Text>
        <Caption1 className={styles.muted}>{t("acc.subscriptionUnknown")}</Caption1>
      </Card>
    </ViewLayout>
  );
}
