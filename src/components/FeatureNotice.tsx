import { Info } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { ConnectionAlert } from "./ConnectionAlert";

/**
 * Honest status for actions that cannot run yet: either the backend is not
 * connected, or the feature is scheduled for a later development stage.
 */
export function FeatureNotice(props: { kind: "backend" } | { kind: "stage"; stage: number }) {
  const { t } = useI18n();
  if (props.kind === "backend") return <ConnectionAlert />;
  return (
    <div className="qa-info" role="note">
      <Info size={18} weight="duotone" />
      {t("common.comingInStage", { stage: props.stage })}
    </div>
  );
}
