// Formatting settings and presets. Everything is configurable: the presets are
// starting points, not an assumption about every organisation's rules.

export type Alignment = "left" | "center" | "right" | "justify";

export interface PageMarginsCm {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export interface FormattingSettings {
  fontName: string;
  fontSizePt: number;
  alignment: Alignment;
  /** Multiple of single line spacing, e.g. 1.5. */
  lineSpacing: number;
  spaceBeforePt: number;
  spaceAfterPt: number;
  firstLineIndentCm: number;
  margins: PageMarginsCm;
}

export type PresetId = "official" | "business";

/** Official papers in Uzbekistan: Times New Roman 14, justified, wide left margin for filing. */
export const OFFICIAL_PRESET: FormattingSettings = {
  fontName: "Times New Roman",
  fontSizePt: 14,
  alignment: "justify",
  lineSpacing: 1,
  spaceBeforePt: 0,
  spaceAfterPt: 0,
  firstLineIndentCm: 1.25,
  margins: { top: 2, bottom: 2, left: 3, right: 1.5 },
};

/** Everyday business documents: Word's modern defaults. */
export const BUSINESS_PRESET: FormattingSettings = {
  fontName: "Calibri",
  fontSizePt: 11,
  alignment: "left",
  lineSpacing: 1.15,
  spaceBeforePt: 0,
  spaceAfterPt: 8,
  firstLineIndentCm: 0,
  margins: { top: 2, bottom: 2, left: 2, right: 2 },
};

export const PRESETS: Record<PresetId, FormattingSettings> = { official: OFFICIAL_PRESET, business: BUSINESS_PRESET };

export const FONT_OPTIONS = [
  "Times New Roman", "Arial", "Calibri", "Cambria", "Georgia", "Verdana", "Tahoma", "Segoe UI",
] as const;

export const LINE_SPACING_OPTIONS = [1, 1.15, 1.5, 2] as const;

export const LIMITS = {
  fontSizePt: { min: 6, max: 72 },
  spacingPt: { min: 0, max: 72 },
  indentCm: { min: 0, max: 5 },
  marginCm: { min: 0, max: 10 },
} as const;

function clamp(value: number, min: number, max: number): number {
  if (!Number.isFinite(value)) return min;
  return Math.min(max, Math.max(min, value));
}

/** Bring user-entered values into safe ranges before anything touches the document. */
export function normalizeSettings(s: FormattingSettings): FormattingSettings {
  return {
    fontName: s.fontName.trim() || OFFICIAL_PRESET.fontName,
    fontSizePt: clamp(s.fontSizePt, LIMITS.fontSizePt.min, LIMITS.fontSizePt.max),
    alignment: s.alignment,
    lineSpacing: clamp(s.lineSpacing, 1, 3),
    spaceBeforePt: clamp(s.spaceBeforePt, LIMITS.spacingPt.min, LIMITS.spacingPt.max),
    spaceAfterPt: clamp(s.spaceAfterPt, LIMITS.spacingPt.min, LIMITS.spacingPt.max),
    firstLineIndentCm: clamp(s.firstLineIndentCm, LIMITS.indentCm.min, LIMITS.indentCm.max),
    margins: {
      top: clamp(s.margins.top, LIMITS.marginCm.min, LIMITS.marginCm.max),
      bottom: clamp(s.margins.bottom, LIMITS.marginCm.min, LIMITS.marginCm.max),
      left: clamp(s.margins.left, LIMITS.marginCm.min, LIMITS.marginCm.max),
      right: clamp(s.margins.right, LIMITS.marginCm.min, LIMITS.marginCm.max),
    },
  };
}

export function settingsEqual(a: FormattingSettings, b: FormattingSettings): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}
