import { Caption1, Field, Radio, RadioGroup, Text } from "@fluentui/react-components";
import { isLocale, LOCALE_NAMES, LOCALES, useI18n } from "../../i18n";
import { ViewLayout } from "../../components/ViewLayout";
import { HostStatus } from "../../components/HostStatus";
import type { HostInfo } from "../../services/office/officeHost";

export function SettingsView({ host }: { host: HostInfo | null }) {
  const { t, locale, setLocale } = useI18n();
  return (
    <ViewLayout title={t("nav.settings")}>
      <Field label={t("set.language")}>
        <RadioGroup value={locale} onChange={(_, d) => isLocale(d.value) && setLocale(d.value)}>
          {Object.keys(LOCALES).filter(isLocale).map((l) => (
            <Radio key={l} value={l} label={LOCALE_NAMES[l]} />
          ))}
        </RadioGroup>
      </Field>
      <HostStatus info={host} />
      <div>
        <Text weight="semibold">{t("set.about")}</Text>
        <br />
        <Caption1>{t("app.name")} · {t("set.version")} {__APP_VERSION__}</Caption1>
      </div>
    </ViewLayout>
  );
}
