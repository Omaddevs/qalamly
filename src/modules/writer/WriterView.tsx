import { useState } from "react";
import { Button, Field, makeStyles, MessageBar, MessageBarBody, Textarea, ToggleButton } from "@fluentui/react-components";
import { DocumentAdd20Regular, Sparkle20Regular } from "@fluentui/react-icons";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ViewLayout } from "../../components/ViewLayout";
import { FeatureNotice } from "../../components/FeatureNotice";
import { ScopeSelector } from "../../components/ScopeSelector";
import { PreviewBox } from "../../components/PreviewBox";
import { ActionBar } from "../../components/ActionBar";
import type { Scope } from "../../types/scope";
import { operationLabelKey, operationNeedsInput, WRITER_OPERATIONS, type WriterOperation } from "./operations";

const useStyles = makeStyles({
  ops: { display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(120px, 1fr))", gap: "6px" },
  op: { justifyContent: "flex-start", fontWeight: "normal" },
});

export function WriterView() {
  const styles = useStyles();
  const { t } = useI18n();
  const { connected } = useBackend();
  const [operation, setOperation] = useState<WriterOperation>("rewrite");
  const [scope, setScope] = useState<Scope>("selection");
  const [instructions, setInstructions] = useState("");

  return (
    <ViewLayout title={t("nav.writer")}>
      <FeatureNotice kind="backend" />
      <Field label={t("wr.operation")}>
        <div className={styles.ops} role="radiogroup">
          {WRITER_OPERATIONS.map((op) => (
            <ToggleButton key={op} className={styles.op} size="small" role="radio"
              aria-checked={operation === op} checked={operation === op}
              appearance={operation === op ? "primary" : "secondary"}
              onClick={() => setOperation(op)}>
              {t(operationLabelKey(op))}
            </ToggleButton>
          ))}
        </div>
      </Field>
      {operationNeedsInput(operation) && <ScopeSelector value={scope} onChange={setScope} />}
      <Field label={t("wr.instructions")}>
        <Textarea value={instructions} onChange={(_, d) => setInstructions(d.value)}
          placeholder={t("wr.instructionsPlaceholder")} rows={2} resize="vertical" maxLength={1000} />
      </Field>
      <MessageBar intent="info">
        <MessageBarBody>{t("wr.integrity")}</MessageBarBody>
      </MessageBar>
      <Button appearance="primary" icon={<Sparkle20Regular />} disabled={!connected}>{t("wr.run")}</Button>
      <PreviewBox />
      <ActionBar>
        <Button disabled>{t("common.replace")}</Button>
        <Button icon={<DocumentAdd20Regular />} disabled>{t("common.insert")}</Button>
      </ActionBar>
    </ViewLayout>
  );
}
