import { describe, expect, it } from "vitest";
import { OFFICIAL_PRESET } from "./presets";
import { previewMetrics } from "./preview";

describe("formatting preview metrics", () => {
  const m = previewMetrics({ ...OFFICIAL_PRESET, lineSpacing: 1.5 }, 210);

  it("keeps the A4 proportions", () => {
    expect(m.pageHeight).toBeCloseTo(297);
  });
  it("scales margins and indent from centimetres", () => {
    expect(m.margins).toEqual({ top: 20, right: 15, bottom: 20, left: 30 });
    expect(m.indent).toBeCloseTo(12.5);
  });
  it("scales point sizes (14 pt ≈ 4.94 mm)", () => {
    expect(m.fontSize).toBeCloseTo(4.939, 2);
    expect(m.lineHeight).toBeCloseTo(4.939 * 1.5 * 1.15, 2);
  });
});
