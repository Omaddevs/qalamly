import { describe, expect, it } from "vitest";
import { LOCALES, translate } from "./index";

describe("i18n", () => {
  const uzKeys = Object.keys(LOCALES.uz).sort();

  for (const [locale, messages] of Object.entries(LOCALES)) {
    it(`${locale} has exactly the same keys as uz`, () => {
      expect(Object.keys(messages).sort()).toEqual(uzKeys);
    });
    it(`${locale} has no empty messages`, () => {
      for (const [key, value] of Object.entries(messages)) {
        expect(value.trim(), `${locale}:${key}`).not.toBe("");
      }
    });
  }

  it("translates per locale", () => {
    expect(translate("uz", "app.tagline")).toBe("Aqlli ofis yordamchingiz");
    expect(translate("en", "app.tagline")).toBe("Your Intelligent Office Assistant");
  });
});
