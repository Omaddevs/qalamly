import { describe, expect, it } from "vitest";
import { LOCALES, pickLocale, translate } from "./index";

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
    expect(translate("uz", "app.tagline")).toBe("Aqlli ofis yordamçingiz");
    expect(translate("en", "app.tagline")).toBe("Your Intelligent Office Assistant");
  });
});

describe("translate params", () => {
  it("substitutes {placeholders}", () => {
    expect(translate("uz", "common.comingInStage", { stage: 4 })).toBe("Bu amal 4-bosqiçda işga tuşiriladi.");
    expect(translate("en", "tpl.count", { count: 3 })).toBe("3 templates");
  });
  it("leaves unknown placeholders untouched", () => {
    expect(translate("en", "tpl.count", {})).toBe("{count} templates");
  });
  it("every locale uses the same placeholders as uz", () => {
    const names = (s: string) => (s.match(/\{\w+\}/g) ?? []).sort();
    for (const [locale, messages] of Object.entries(LOCALES)) {
      for (const [key, value] of Object.entries(messages)) {
        expect(names(value), `${locale}:${key}`).toEqual(names(LOCALES.uz[key as keyof typeof LOCALES.uz]));
      }
    }
  });
});

describe("pickLocale", () => {
  it("follows an Uzbek or Russian Office / system language", () => {
    expect(pickLocale(["uz-Latn-UZ"])).toBe("uz");
    expect(pickLocale(["en-US", "ru-RU"])).toBe("ru");
    expect(pickLocale([undefined, "uz"])).toBe("uz");
  });
  it("opens in Uzbek in Uzbekistan even when Word is in English", () => {
    expect(pickLocale(["en-US"], "Asia/Tashkent")).toBe("uz");
    expect(pickLocale(["en-GB"], "Asia/Samarkand")).toBe("uz");
  });
  it("falls back to English elsewhere", () => {
    expect(pickLocale(["en-US"], "America/Los_Angeles")).toBe("en");
    expect(pickLocale(["de-DE"])).toBe("en");
    expect(pickLocale([])).toBe("en");
  });
});
