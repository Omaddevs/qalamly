import { useState } from "react";
import {
  Button, Caption1, Combobox, Dropdown, Field, makeStyles, Option, SpinButton, tokens, ToggleButton, Tooltip,
} from "@fluentui/react-components";
import type { FluentIcon } from "@fluentui/react-icons";
import {
  TextAlignCenter20Regular, TextAlignJustify20Regular, TextAlignLeft20Regular, TextAlignRight20Regular,
} from "@fluentui/react-icons";
import { useI18n, type MessageKey } from "../../i18n";
import { ViewLayout } from "../../components/ViewLayout";
import { FeatureNotice } from "../../components/FeatureNotice";
import { ScopeSelector } from "../../components/ScopeSelector";
import type { Scope } from "../../types/scope";
import {
  ACADEMIC_PRESET, FONT_OPTIONS, LIMITS, LINE_SPACING_OPTIONS,
  type Alignment, type FormattingSettings, type PageMarginsCm, type PresetId,
} from "./presets";

const ALIGNMENTS: { value: Alignment; icon: FluentIcon; key: MessageKey }[] = [
  { value: "left", icon: TextAlignLeft20Regular, key: "fm.align.left" },
  { value: "center", icon: TextAlignCenter20Regular, key: "fm.align.center" },
  { value: "right", icon: TextAlignRight20Regular, key: "fm.align.right" },
  { value: "justify", icon: TextAlignJustify20Regular, key: "fm.align.justify" },
];
const MARGINS: { side: keyof PageMarginsCm; key: MessageKey }[] = [
  { side: "top", key: "fm.margin.top" },
  { side: "bottom", key: "fm.margin.bottom" },
  { side: "left", key: "fm.margin.left" },
  { side: "right", key: "fm.margin.right" },
];

const useStyles = makeStyles({
  row: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: "10px" },
  full: { minWidth: 0, width: "100%" },
  align: { display: "flex", gap: "4px" },
  muted: { color: tokens.colorNeutralForeground3 },
});

/** SpinButton reports either a stepped value or typed text; accept both. */
function spinValue(data: { value?: number | null; displayValue?: string }, fallback: number): number {
  if (typeof data.value === "number") return data.value;
  const parsed = Number.parseFloat((data.displayValue ?? "").replace(",", "."));
  return Number.isFinite(parsed) ? parsed : fallback;
}

export function FormattingView() {
  const styles = useStyles();
  const { t } = useI18n();
  const [preset, setPreset] = useState<PresetId>("academic");
  const [s, setS] = useState<FormattingSettings>(ACADEMIC_PRESET);
  const [scope, setScope] = useState<Scope>("document");

  const update = (patch: Partial<FormattingSettings>) => {
    setS((prev) => ({ ...prev, ...patch }));
    setPreset("custom");
  };
  const presetLabel = preset === "academic" ? t("fm.preset.academic") : t("fm.preset.custom");

  return (
    <ViewLayout title={t("nav.format")}>
      <FeatureNotice kind="stage" stage={8} />

      <Field label={t("fm.preset")} hint={t("fm.presetNote")}>
        <Dropdown className={styles.full} value={presetLabel} selectedOptions={[preset]}
          onOptionSelect={(_, d) => {
            if (d.optionValue === "academic") { setS(ACADEMIC_PRESET); setPreset("academic"); }
            else setPreset("custom");
          }}>
          <Option value="academic">{t("fm.preset.academic")}</Option>
          <Option value="custom">{t("fm.preset.custom")}</Option>
        </Dropdown>
      </Field>

      <div className={styles.row}>
        <Field label={t("fm.font")}>
          <Combobox className={styles.full} freeform value={s.fontName} selectedOptions={[s.fontName]}
            onOptionSelect={(_, d) => d.optionText && update({ fontName: d.optionText })}
            onChange={(e) => update({ fontName: e.target.value })}>
            {FONT_OPTIONS.map((f) => <Option key={f}>{f}</Option>)}
          </Combobox>
        </Field>
        <Field label={t("fm.size")}>
          <SpinButton className={styles.full} value={s.fontSizePt} min={LIMITS.fontSizePt.min} max={LIMITS.fontSizePt.max} step={0.5}
            onChange={(_, d) => update({ fontSizePt: spinValue(d, s.fontSizePt) })} />
        </Field>
      </div>

      <Field label={t("fm.align")}>
        <div className={styles.align} role="radiogroup">
          {ALIGNMENTS.map(({ value, icon: Icon, key }) => (
            <Tooltip key={value} content={t(key)} relationship="label">
              <ToggleButton role="radio" aria-checked={s.alignment === value} checked={s.alignment === value}
                icon={<Icon />} onClick={() => update({ alignment: value })} />
            </Tooltip>
          ))}
        </div>
      </Field>

      <div className={styles.row}>
        <Field label={t("fm.lineSpacing")}>
          <Dropdown className={styles.full} value={String(s.lineSpacing)} selectedOptions={[String(s.lineSpacing)]}
            onOptionSelect={(_, d) => d.optionValue && update({ lineSpacing: Number(d.optionValue) })}>
            {LINE_SPACING_OPTIONS.map((v) => <Option key={v} value={String(v)}>{String(v)}</Option>)}
          </Dropdown>
        </Field>
        <Field label={t("fm.firstLine")}>
          <SpinButton className={styles.full} value={s.firstLineIndentCm} min={LIMITS.indentCm.min} max={LIMITS.indentCm.max} step={0.25}
            onChange={(_, d) => update({ firstLineIndentCm: spinValue(d, s.firstLineIndentCm) })} />
        </Field>
      </div>

      <div className={styles.row}>
        <Field label={t("fm.spaceBefore")}>
          <SpinButton className={styles.full} value={s.spaceBeforePt} min={LIMITS.spacingPt.min} max={LIMITS.spacingPt.max} step={1}
            onChange={(_, d) => update({ spaceBeforePt: spinValue(d, s.spaceBeforePt) })} />
        </Field>
        <Field label={t("fm.spaceAfter")}>
          <SpinButton className={styles.full} value={s.spaceAfterPt} min={LIMITS.spacingPt.min} max={LIMITS.spacingPt.max} step={1}
            onChange={(_, d) => update({ spaceAfterPt: spinValue(d, s.spaceAfterPt) })} />
        </Field>
      </div>

      <Field label={t("fm.margins")}>
        <div className={styles.row}>
          {MARGINS.map(({ side, key }) => (
            <Field key={side} label={t(key)} size="small">
              <SpinButton className={styles.full} size="small" value={s.margins[side]}
                min={LIMITS.marginCm.min} max={LIMITS.marginCm.max} step={0.25}
                onChange={(_, d) => update({ margins: { ...s.margins, [side]: spinValue(d, s.margins[side]) } })} />
            </Field>
          ))}
        </div>
      </Field>
      <Caption1 className={styles.muted}>{t("fm.marginsNote")}</Caption1>

      <ScopeSelector value={scope} onChange={setScope} />
      <Button appearance="primary" disabled>{t("fm.apply")}</Button>
    </ViewLayout>
  );
}
