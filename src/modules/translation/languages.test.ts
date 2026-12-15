import { describe, expect, it } from "vitest";
import { swapLanguages, TRANSLATION_LANGUAGES } from "./languages";

describe("translation languages", () => {
  it("includes the required languages without duplicates", () => {
    expect([...TRANSLATION_LANGUAGES].sort()).toEqual(["de", "en", "fr", "it", "ru", "tr", "uz"]);
  });
  it("swaps source and target", () => {
    expect(swapLanguages("uz", "en")).toEqual({ source: "en", target: "uz" });
  });
  it("does not swap when the source is auto-detected", () => {
    expect(swapLanguages("auto", "en")).toEqual({ source: "auto", target: "en" });
  });
});
