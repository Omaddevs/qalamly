import { Field, makeStyles, Text, tokens } from "@fluentui/react-components";
import { useI18n } from "../i18n";

const useStyles = makeStyles({
  box: {
    minHeight: "96px",
    maxHeight: "260px",
    overflowY: "auto",
    padding: "10px 12px",
    borderRadius: tokens.borderRadiusMedium,
    border: `1px dashed ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground2,
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
  },
  placeholder: { color: tokens.colorNeutralForeground3 },
});

/** Read-only preview of a proposed change. Empty until a real result exists. */
export function PreviewBox({ text }: { text?: string }) {
  const styles = useStyles();
  const { t } = useI18n();
  return (
    <Field label={t("common.preview")}>
      <div className={styles.box} aria-live="polite">
        {text ? <Text>{text}</Text> : <Text size={200} className={styles.placeholder}>{t("common.previewEmpty")}</Text>}
      </div>
    </Field>
  );
}
