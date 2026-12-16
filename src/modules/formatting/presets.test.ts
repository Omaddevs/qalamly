import { describe, expect, it } from "vitest";
import { BUSINESS_PRESET, OFFICIAL_PRESET, normalizeSettings, settingsEqual } from "./presets";

describe("presets", () => {
  it("official papers: Times New Roman 14, justified, 3 cm left margin", () => {
    expect(OFFICIAL_PRESET).toMatchObject({ fontName: "Times New Roman", fontSizePt: 14, alignment: "justify" });
    expect(OFFICIAL_PRESET.margins.left).toBe(3);
  });
  it("both presets are valid as they are", () => {
    for (const p of [OFFICIAL_PRESET, BUSINESS_PRESET]) expect(settingsEqual(normalizeSettings(p), p)).toBe(true);
  });
});

describe("normalizeSettings", () => {
  it("keeps valid settings unchanged", () => {
    expect(settingsEqual(normalizeSettings(OFFICIAL_PRESET), OFFICIAL_PRESET)).toBe(true);
  });
  it("clamps out-of-range and non-numeric values", () => {
    const n = normalizeSettings({
      ...OFFICIAL_PRESET,
      fontName: "  ",
      fontSizePt: 500,
      lineSpacing: Number.NaN,
      spaceBeforePt: -4,
      margins: { top: -1, bottom: 99, left: 3, right: 1.5 },
    });
    expect(n.fontName).toBe("Times New Roman");
    expect(n.fontSizePt).toBe(72);
    expect(n.lineSpacing).toBe(1);
    expect(n.spaceBeforePt).toBe(0);
    expect(n.margins).toEqual({ top: 0, bottom: 10, left: 3, right: 1.5 });
  });
});
