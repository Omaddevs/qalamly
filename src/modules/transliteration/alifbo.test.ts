import { describe, expect, it } from "vitest";
import { convert, detectScript, wordRegex } from "./alifbo";

describe("alifbo: joriy lotin → yangi lotin", () => {
  it("maps oʻ gʻ sh ch to ö ğ ş ç", () => {
    expect(convert("Oʻzbekiston", "old", "new")).toBe("Özbekiston");
    expect(convert("togʻ", "old", "new")).toBe("toğ");
    expect(convert("shahar choy", "old", "new")).toBe("şahar çoy");
  });
  it("accepts every apostrophe variant people type", () => {
    for (const a of ["ʻ", "‘", "'", "`", "’"]) expect(convert(`o${a}g${a}il`, "old", "new")).toBe("öğil");
  });
  it("keeps case", () => {
    expect(convert("TOSHKENT", "old", "new")).toBe("TOŞKENT");
    expect(convert("Chorsu", "old", "new")).toBe("Çorsu");
  });
});

describe("alifbo: yangi lotin → joriy lotin", () => {
  it("is the inverse for the four letters", () => {
    expect(convert("Özbekiston, Ğijduvon, şahar, çoy", "new", "old")).toBe("Oʻzbekiston, Gʻijduvon, shahar, choy");
  });
});

describe("alifbo: lotin → kirill", () => {
  it("converts ordinary words", () => {
    expect(convert("Oʻzbekiston", "old", "cyr")).toBe("Ўзбекистон");
    expect(convert("shahar", "old", "cyr")).toBe("шаҳар");
    expect(convert("qishloq", "old", "cyr")).toBe("қишлоқ");
  });
  it("writes э at word start and after a vowel, е otherwise", () => {
    expect(convert("ekran", "old", "cyr")).toBe("экран");
    expect(convert("shoir eshik", "old", "cyr")).toBe("шоир эшик");
    expect(convert("bek", "old", "cyr")).toBe("бек");
  });
  it("joins ye yo yu ya into one letter", () => {
    expect(convert("Yer yoz yulduz yaxshi", "old", "cyr")).toBe("Ер ёз юлдуз яхши");
  });
  it("turns the tutuq belgisi into ъ", () => {
    expect(convert("maʼno", "old", "cyr")).toBe("маъно");
  });
  it("uppercases whole words", () => {
    expect(convert("TOSHKENT", "old", "cyr")).toBe("ТОШКЕНТ");
  });
});

describe("alifbo: kirill → lotin", () => {
  it("converts to both Latin forms", () => {
    expect(convert("Ўзбекистон", "cyr", "old")).toBe("Oʻzbekiston");
    expect(convert("Ўзбекистон", "cyr", "new")).toBe("Özbekiston");
    expect(convert("шаҳар чой", "cyr", "new")).toBe("şahar çoy");
  });
  it("reads е as ye at word start and after vowels", () => {
    expect(convert("Ер", "cyr", "old")).toBe("Yer");
    expect(convert("поезд", "cyr", "old")).toBe("poyezd");
    expect(convert("бек", "cyr", "old")).toBe("bek");
  });
  it("handles ё ю я ц ь ъ", () => {
    expect(convert("ёз юлдуз яхши", "cyr", "old")).toBe("yoz yulduz yaxshi");
    expect(convert("цирк", "cyr", "old")).toBe("tsirk");
    expect(convert("маъно", "cyr", "new")).toBe("maʼno");
    expect(convert("компьютер", "cyr", "old")).toBe("kompyuter");
  });
});

describe("alifbo: general", () => {
  it("leaves digits, punctuation and spacing untouched", () => {
    expect(convert("2024-йил, 15 %!\n— Ҳа.", "cyr", "old")).toBe("2024-yil, 15 %!\n— Ha.");
  });
  it("returns the text as is for the same script or empty text", () => {
    expect(convert("Salom", "old", "old")).toBe("Salom");
    expect(convert("", "old", "cyr")).toBe("");
  });
  it("round-trips Latin → Cyrillic → Latin", () => {
    const text = "Oʻzbekiston Respublikasi poytaxti — Toshkent shahri.";
    expect(convert(convert(text, "old", "cyr"), "cyr", "old")).toBe(text);
  });
  it("detects the script", () => {
    expect(detectScript("Салом дунё")).toBe("cyr");
    expect(detectScript("Özbekiston")).toBe("new");
    expect(detectScript("Oʻzbekiston")).toBe("old");
    expect(detectScript("")).toBe("old");
  });
});

describe("wordRegex fallback (Internet Explorer 11, no \\p{L})", () => {
  it("finds the same words as the Unicode version in Uzbek, Russian and mixed text", () => {
    const samples = [
      "Oʻzbekiston Respublikasi, gʻalaba va maʼno — 2026-yil!",
      "Ўзбекистон Республикаси Вазирлар Маҳкамаси қарори № 15",
      "Öğrençi, şahar va çiroq. O'qituvçi `g'oya` va Ёқубов, Élan, Straße.",
      "ҚЎҒҲ қўғҳ ЁЮЯ ёюя ЪЬ 'quote' ‘single’ ʻokina",
    ];
    for (const s of samples) {
      expect(s.match(wordRegex(false))).toEqual(s.match(wordRegex(true)));
    }
  });
});
