import { useState } from "react";
import { Button, Caption1, Field, makeStyles, Radio, RadioGroup, tokens } from "@fluentui/react-components";
import { ArrowSwap20Regular, DocumentAdd20Regular } from "@fluentui/react-icons";
import { useI18n } from "../../i18n";
import { ViewLayout } from "../../components/ViewLayout";
import { FeatureNotice } from "../../components/FeatureNotice";
import { ScopeSelector } from "../../components/ScopeSelector";
import { PreviewBox } from "../../components/PreviewBox";
import { ActionBar } from "../../components/ActionBar";
import type { Scope } from "../../types/scope";

export type TranslitDirection = "toLatin" | "toCyrillic";

const useStyles = makeStyles({ muted: { color: tokens.colorNeutralForeground3 } });

export function TransliterationView() {
  const styles = useStyles();
  const { t } = useI18n();
  const [direction, setDirection] = useState<TranslitDirection>("toLatin");
  const [scope, setScope] = useState<Scope>("selection");

  return (
    <ViewLayout title={t("nav.translit")}>
      <FeatureNotice kind="stage" stage={4} />
      <Field label={t("tl.direction")}>
        <RadioGroup value={direction} onChange={(_, d) => setDirection(d.value as TranslitDirection)}>
          <Radio value="toLatin" label={t("tl.toLatin")} />
          <Radio value="toCyrillic" label={t("tl.toCyrillic")} />
        </RadioGroup>
      </Field>
      <Caption1 className={styles.muted}>{t("tl.orthoNote")}</Caption1>
      <ScopeSelector value={scope} onChange={setScope} />
      <Button appearance="primary" icon={<ArrowSwap20Regular />} disabled>{t("tl.run")}</Button>
      <PreviewBox />
      <ActionBar>
        <Button disabled>{t("common.replace")}</Button>
        <Button icon={<DocumentAdd20Regular />} disabled>{t("common.insert")}</Button>
      </ActionBar>
    </ViewLayout>
  );
}
