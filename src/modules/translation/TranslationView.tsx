import { useState } from "react";
import { Button, Caption1, Dropdown, Field, makeStyles, Option, tokens, Tooltip } from "@fluentui/react-components";
import { ArrowsLeftRight, FilePlus, Translate } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ViewLayout } from "../../components/ViewLayout";
import { FeatureNotice } from "../../components/FeatureNotice";
import { ScopeSelector } from "../../components/ScopeSelector";
import { PreviewBox } from "../../components/PreviewBox";
import { ActionBar } from "../../components/ActionBar";
import type { Scope } from "../../types/scope";
import {
  languageLabelKey, swapLanguages, TRANSLATION_LANGUAGES,
  type SourceLanguage, type TranslationLanguage,
} from "./languages";

const useStyles = makeStyles({
  langs: { display: "grid", gridTemplateColumns: "1fr auto 1fr", alignItems: "end", gap: "6px" },
  dropdown: { minWidth: 0, width: "100%" },
  muted: { color: tokens.colorNeutralForeground3 },
});

export function TranslationView() {
  const styles = useStyles();
  const { t } = useI18n();
  const { connected } = useBackend();
  const [source, setSource] = useState<SourceLanguage>("auto");
  const [target, setTarget] = useState<TranslationLanguage>("en");
  const [scope, setScope] = useState<Scope>("selection");

  const label = (code: SourceLanguage) => (code === "auto" ? t("tr.auto") : t(languageLabelKey(code)));
  const swap = () => {
    const next = swapLanguages(source, target);
    setSource(next.source);
    setTarget(next.target);
  };

  return (
    <ViewLayout title={t("nav.translate")}>
      <FeatureNotice kind="backend" />

      <div className={styles.langs}>
        <Field label={t("tr.source")}>
          <Dropdown className={styles.dropdown} value={source === "auto" ? t("tr.autoShort") : label(source)} selectedOptions={[source]}
            onOptionSelect={(_, d) => d.optionValue && setSource(d.optionValue as SourceLanguage)}>
            <Option value="auto">{t("tr.auto")}</Option>
            {TRANSLATION_LANGUAGES.map((code) => <Option key={code} value={code}>{t(languageLabelKey(code))}</Option>)}
          </Dropdown>
        </Field>
        <Tooltip content={t("tr.swap")} relationship="label">
          <Button appearance="subtle" icon={<ArrowsLeftRight size={18} weight="bold" />} onClick={swap} disabled={source === "auto"} />
        </Tooltip>
        <Field label={t("tr.target")}>
          <Dropdown className={styles.dropdown} value={label(target)} selectedOptions={[target]}
            onOptionSelect={(_, d) => d.optionValue && setTarget(d.optionValue as TranslationLanguage)}>
            {TRANSLATION_LANGUAGES.map((code) => <Option key={code} value={code}>{t(languageLabelKey(code))}</Option>)}
          </Dropdown>
        </Field>
      </div>
      <Caption1 className={styles.muted}>{t("tr.moreLanguages")}</Caption1>

      <ScopeSelector value={scope} onChange={setScope} />
      <Button appearance="primary" icon={<Translate size={18} weight="bold" />} disabled={!connected || source === target}>
        {t("tr.run")}
      </Button>

      <PreviewBox />
      <ActionBar>
        <Button disabled>{t("common.replace")}</Button>
        <Button icon={<FilePlus size={18} />} disabled>{t("common.insert")}</Button>
      </ActionBar>
    </ViewLayout>
  );
}
