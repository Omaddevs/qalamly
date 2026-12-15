import { describe, expect, it } from "vitest";
import { ACADEMIC_PRESET, normalizeSettings, settingsEqual } from "./presets";

describe("academic preset", () => {
  it("matches the requested defaults", () => {
    expect(ACADEMIC_PRESET).toMatchObject({
      fontName: "Times New Roman", fontSizePt: 14, lineSpacing: 1.5, alignment: "justify",
    });
  });
});

describe("normalizeSettings", () => {
  it("keeps valid settings unchanged", () => {
    expect(settingsEqual(normalizeSettings(ACADEMIC_PRESET), ACADEMIC_PRESET)).toBe(true);
  });
  it("clamps out-of-range and non-numeric values", () => {
    const n = normalizeSettings({
      ...ACADEMIC_PRESET,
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
