import type { FormattingSettings } from "./presets";

/** A4 page in centimetres. */
export const A4 = { widthCm: 21, heightCm: 29.7 } as const;
const CM_PER_PT = 2.54 / 72;
/** Word's "single" line height is roughly 1.15 × the font size for common fonts. */
const SINGLE_LINE = 1.15;

export interface PreviewMetrics {
  pageWidth: number;
  pageHeight: number;
  margins: { top: number; right: number; bottom: number; left: number };
  fontSize: number;
  lineHeight: number;
  indent: number;
  spaceBefore: number;
  spaceAfter: number;
}

/** Scale real page settings to pixels for a page drawn `pageWidth` px wide. */
export function previewMetrics(s: FormattingSettings, pageWidth: number): PreviewMetrics {
  const pxPerCm = pageWidth / A4.widthCm;
  const pt = (v: number) => v * CM_PER_PT * pxPerCm;
  return {
    pageWidth,
    pageHeight: A4.heightCm * pxPerCm,
    margins: {
      top: s.margins.top * pxPerCm,
      right: s.margins.right * pxPerCm,
      bottom: s.margins.bottom * pxPerCm,
      left: s.margins.left * pxPerCm,
    },
    fontSize: pt(s.fontSizePt),
    lineHeight: pt(s.fontSizePt) * s.lineSpacing * SINGLE_LINE,
    indent: s.firstLineIndentCm * pxPerCm,
    spaceBefore: pt(s.spaceBeforePt),
    spaceAfter: pt(s.spaceAfterPt),
  };
}
