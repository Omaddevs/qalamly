import { Field, Radio, RadioGroup } from "@fluentui/react-components";
import { useI18n } from "../i18n";
import type { Scope } from "../types/scope";

export function ScopeSelector({ value, onChange }: { value: Scope; onChange: (scope: Scope) => void }) {
  const { t } = useI18n();
  return (
    <Field label={t("common.scope")}>
      <RadioGroup layout="horizontal" value={value} onChange={(_, data) => onChange(data.value as Scope)}>
        <Radio value="selection" label={t("common.selection")} />
        <Radio value="document" label={t("common.document")} />
      </RadioGroup>
    </Field>
  );
}
