import { describe, expect, it } from "vitest";
import { toScript } from "./ExcelTranslitView";

describe("toScript", () => {
  it("converts each word from its own script, keeping numbers and punctuation", () => {
    expect(toScript("Тошкент shahri, 2025 йил", "old")).toBe("Toshkent shahri, 2025 yil");
    expect(toScript("Oʻzbekiston", "new")).toBe("Özbekiston");
    expect(toScript("Choʻl", "cyr")).toBe("Чўл");
  });
});
