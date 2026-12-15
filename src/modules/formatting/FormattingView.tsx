import { useEffect, useRef, useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import type { Icon } from "@phosphor-icons/react";
import {
  ArrowCounterClockwise, FileText, GraduationCap, Info, Minus, Paragraph, Plus, SlidersHorizontal, TextAa, TextT,
  TextAlignCenter, TextAlignJustify, TextAlignLeft, TextAlignRight,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { PickerButton } from "../../components/PickerButton";
import type { Scope } from "../../types/scope";
import {
  ACADEMIC_PRESET, FONT_OPTIONS, LIMITS, LINE_SPACING_OPTIONS, normalizeSettings, settingsEqual,
  type Alignment, type FormattingSettings, type PageMarginsCm,
} from "./presets";
import { previewMetrics } from "./preview";

const ALIGNMENTS: { value: Alignment; icon: Icon; key: MessageKey }[] = [
  { value: "left", icon: TextAlignLeft, key: "fm.align.left" },
  { value: "center", icon: TextAlignCenter, key: "fm.align.center" },
  { value: "right", icon: TextAlignRight, key: "fm.align.right" },
  { value: "justify", icon: TextAlignJustify, key: "fm.align.justify" },
];

const fmt = (n: number) => String(Math.round(n * 100) / 100);

/** − value + control. Typed values are clamped to the allowed range when the field loses focus. */
function Stepper({ label, value, min, max, step, unit, onChange, compact = false }: {
  label: string; value: number; min: number; max: number; step: number; unit?: string;
  onChange: (v: number) => void; compact?: boolean;
}) {
  const { t } = useI18n();
  const [draft, setDraft] = useState(fmt(value));
  useEffect(() => setDraft(fmt(value)), [value]);
  const clamp = (v: number) => Math.min(max, Math.max(min, v));
  const commit = () => {
    const parsed = Number.parseFloat(draft.replace(",", "."));
    const next = Number.isFinite(parsed) ? clamp(parsed) : value;
    onChange(next);
    setDraft(fmt(next));
  };
  const bump = (dir: 1 | -1) => onChange(clamp(Math.round((value + dir * step) * 100) / 100));
  return (
    <div className={`fm-step${compact ? " compact" : ""}`}>
      {label ? <span className="fm-step-label">{label}</span> : null}
      <div className="fm-step-box">
        <button type="button" onClick={() => bump(-1)} disabled={value <= min} aria-label={`${t("fm.decrease")}: ${label}`}>
          <Minus size={12} weight="bold" />
        </button>
        <input value={draft} inputMode="decimal" aria-label={label}
          onChange={(e) => setDraft(e.target.value)} onBlur={commit}
          onKeyDown={(e) => { if (e.key === "Enter") commit(); }} />
        {unit ? <span className="fm-step-unit">{unit}</span> : null}
        <button type="button" onClick={() => bump(1)} disabled={value >= max} aria-label={`${t("fm.increase")}: ${label}`}>
          <Plus size={12} weight="bold" />
        </button>
      </div>
    </div>
  );
}

/** A4 page drawn to scale from the current settings. */
function PagePreview({ s }: { s: FormattingSettings }) {
  const { t } = useI18n();
  const ref = useRef<HTMLDivElement>(null);
  const [width, setWidth] = useState(220);
  useEffect(() => {
    const el = ref.current;
    if (!el || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver(([entry]) => entry && setWidth(Math.min(300, entry.contentRect.width - 48)));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  const m = previewMetrics(normalizeSettings(s), width);
  const para = {
    fontFamily: `"${s.fontName}", "Times New Roman", serif`,
    fontSize: m.fontSize, lineHeight: `${m.lineHeight}px`, textAlign: s.alignment,
    textIndent: m.indent, marginTop: m.spaceBefore, marginBottom: m.spaceAfter,
  } as const;
  return (
    <div className="fm-desk" ref={ref}>
      <div className="fm-page" style={{ width: m.pageWidth, height: m.pageHeight }}>
        <div className="fm-margin-guide" style={{ top: m.margins.top, right: m.margins.right, bottom: m.margins.bottom, left: m.margins.left }} />
        <div className="fm-page-body" style={{ padding: `${m.margins.top}px ${m.margins.right}px ${m.margins.bottom}px ${m.margins.left}px` }}>
          <p style={{ ...para, textAlign: "center", textIndent: 0, fontWeight: 700 }}>{t("fm.sampleTitle")}</p>
          {[0, 1, 2, 3, 4].map((i) => <p key={i} style={para}>{t("fm.sample")}</p>)}
        </div>
      </div>
      <div className="fm-desk-tags">
        <span>{t("fm.page")}</span>
        <span>{s.fontName} · {fmt(s.fontSizePt)} pt · {fmt(s.lineSpacing)}</span>
      </div>
    </div>
  );
}

export function FormattingView() {
  const { t } = useI18n();
  const [s, setS] = useState<FormattingSettings>(ACADEMIC_PRESET);
  const [scope, setScope] = useState<Scope>("document");
  const isAcademic = settingsEqual(s, ACADEMIC_PRESET);

  const update = (patch: Partial<FormattingSettings>) => setS((prev) => ({ ...prev, ...patch }));
  const setMargin = (side: keyof PageMarginsCm, v: number) => setS((prev) => ({ ...prev, margins: { ...prev.margins, [side]: v } }));
  const marginStep = (side: keyof PageMarginsCm) => (
    <Stepper compact label={t(`fm.margin.${side}` as MessageKey)} value={s.margins[side]}
      min={LIMITS.marginCm.min} max={LIMITS.marginCm.max} step={0.25} onChange={(v) => setMargin(side, v)} />
  );

  const fonts = (FONT_OPTIONS as readonly string[]).includes(s.fontName) ? FONT_OPTIONS : [s.fontName, ...FONT_OPTIONS];
  const fontItems = fonts.map((f) => ({
    value: f, label: f,
    badge: <span className="tr-code fm-font-badge" style={{ fontFamily: `"${f}", serif` }}>Aa</span>,
  }));

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="tr-greet"><Paragraph size={15} weight="duotone" />{t("fm.eyebrow")}</span>
        <h2 className="tr-title">{t("fm.title")} <em>{t("fm.titleEm")}</em> {t("fm.titleEnd")}</h2>
        <p className="tr-sub">{t("fm.sub")}</p>
      </section>

      <section className="fm-presets" role="radiogroup" aria-label={t("fm.preset")}>
        <button type="button" role="radio" aria-checked={isAcademic} className={`fm-preset${isAcademic ? " on" : ""}`}
          onClick={() => setS(ACADEMIC_PRESET)}>
          <span className="fm-preset-ic"><GraduationCap size={18} weight={isAcademic ? "fill" : "duotone"} /></span>
          <span className="fm-preset-text"><b>{t("fm.preset.academicShort")}</b><span>{t("fm.preset.academicDesc")}</span></span>
        </button>
        <div className={`fm-preset${!isAcademic ? " on" : ""}`} role="radio" aria-checked={!isAcademic}>
          <span className="fm-preset-ic"><SlidersHorizontal size={18} weight={!isAcademic ? "fill" : "duotone"} /></span>
          <span className="fm-preset-text"><b>{t("fm.preset.custom")}</b><span>{t("fm.preset.customDesc")}</span></span>
          {!isAcademic ? (
            <Tooltip content={t("fm.reset")} relationship="label">
              <button type="button" className="fm-reset" onClick={() => setS(ACADEMIC_PRESET)}><ArrowCounterClockwise size={14} weight="bold" /></button>
            </Tooltip>
          ) : null}
        </div>
      </section>
      <p className="fm-note">{t("fm.presetNote")}</p>

      <section className="tr-card fm-preview-card">
        <h3 className="fm-card-title"><span className="fm-live" />{t("fm.preview")}</h3>
        <PagePreview s={s} />
      </section>

      <section className="tr-card fm-card">
        <h3 className="fm-card-title"><TextAa size={15} weight="bold" />{t("fm.typography")}</h3>
        <PickerButton value={s.fontName} items={fontItems} onChange={(f) => update({ fontName: f })}
          caption={t("fm.font")} ariaLabel={t("fm.font")} />
        <div className="fm-row">
          <Stepper label={t("fm.size")} value={s.fontSizePt} min={LIMITS.fontSizePt.min} max={LIMITS.fontSizePt.max}
            step={0.5} onChange={(v) => update({ fontSizePt: v })} />
          <div className="fm-step">
            <span className="fm-step-label">{t("fm.align")}</span>
            <div className="tr-seg fm-seg" role="radiogroup" aria-label={t("fm.align")}>
              {ALIGNMENTS.map(({ value, icon: Ic, key }) => (
                <Tooltip key={value} content={t(key)} relationship="label">
                  <button type="button" role="radio" aria-checked={s.alignment === value}
                    className={s.alignment === value ? "on" : undefined} onClick={() => update({ alignment: value })}>
                    <Ic size={15} weight="bold" />
                  </button>
                </Tooltip>
              ))}
            </div>
          </div>
        </div>
      </section>

      <section className="tr-card fm-card">
        <h3 className="fm-card-title"><Paragraph size={15} weight="bold" />{t("fm.paragraph")}</h3>
        <div className="fm-step">
          <span className="fm-step-label">{t("fm.lineSpacing")}</span>
          <div className="tr-seg fm-seg fm-seg-wide" role="radiogroup" aria-label={t("fm.lineSpacing")}>
            {LINE_SPACING_OPTIONS.map((v) => (
              <button key={v} type="button" role="radio" aria-checked={s.lineSpacing === v}
                className={s.lineSpacing === v ? "on" : undefined} onClick={() => update({ lineSpacing: v })}>
                {fmt(v)}
              </button>
            ))}
          </div>
        </div>
        <Stepper label={t("fm.firstLine")} value={s.firstLineIndentCm} min={LIMITS.indentCm.min} max={LIMITS.indentCm.max}
          step={0.25} onChange={(v) => update({ firstLineIndentCm: v })} />
        <div className="fm-row">
          <Stepper label={t("fm.spaceBefore")} value={s.spaceBeforePt} min={LIMITS.spacingPt.min} max={LIMITS.spacingPt.max}
            step={1} onChange={(v) => update({ spaceBeforePt: v })} />
          <Stepper label={t("fm.spaceAfter")} value={s.spaceAfterPt} min={LIMITS.spacingPt.min} max={LIMITS.spacingPt.max}
            step={1} onChange={(v) => update({ spaceAfterPt: v })} />
        </div>
      </section>

      <section className="tr-card fm-card">
        <h3 className="fm-card-title"><FileText size={15} weight="bold" />{t("fm.margins")}</h3>
        <div className="fm-margins">
          <div className="fm-m-top">{marginStep("top")}</div>
          <div className="fm-m-left">{marginStep("left")}</div>
          <div className="fm-m-sheet" aria-hidden>
            <div className="fm-m-area" style={{
              top: `${(s.margins.top / 29.7) * 100}%`, bottom: `${(s.margins.bottom / 29.7) * 100}%`,
              left: `${(s.margins.left / 21) * 100}%`, right: `${(s.margins.right / 21) * 100}%`,
            }}><i /><i /><i /><i /><i /></div>
          </div>
          <div className="fm-m-right">{marginStep("right")}</div>
          <div className="fm-m-bottom">{marginStep("bottom")}</div>
        </div>
        <p className="fm-note">{t("fm.marginsNote")}</p>
      </section>

      <section className="tr-card">
        <div className="tr-seg fm-scope" role="radiogroup" aria-label={t("common.scope")}>
          {(["selection", "document"] as const).map((sc) => (
            <button key={sc} type="button" role="radio" aria-checked={scope === sc}
              className={scope === sc ? "on" : undefined} onClick={() => setScope(sc)}>
              {sc === "selection" ? <TextT size={14} weight="bold" /> : <FileText size={14} weight="bold" />}
              {t(sc === "selection" ? "common.selection" : "common.document")}
            </button>
          ))}
        </div>
        <button type="button" className="tr-go" disabled>
          <Paragraph size={18} weight="bold" />{t("fm.apply")}
        </button>
        <div className="tp-soon"><Info size={16} weight="fill" /><span>{t("fm.applySoon")}</span></div>
      </section>
    </div>
  );
}
