import { describe, expect, it } from "vitest";
import { planReplacements } from "./plan";

describe("planReplacements", () => {
  it("replaces only the pieces that change", () => {
    expect(planReplacements(["Салом ", "2024 ", "дунё!"], "cyr", "old")).toEqual([
      { index: 0, text: "Salom " },
      { index: 2, text: "dunyo!" },
    ]);
  });
  it("detects the script of each piece with auto, so mixed text converts fully", () => {
    expect(planReplacements(["Oʻzbekiston ", "ва ", "Özbekiston"], "auto", "cyr")).toEqual([
      { index: 0, text: "Ўзбекистон " },
      { index: 2, text: "Ўзбекистон" },
    ]);
  });
  it("skips empty, letterless and already-converted pieces", () => {
    expect(planReplacements(["", " ", "— ", "12.5", "Ўзбек"], "auto", "cyr")).toEqual([]);
  });
});
