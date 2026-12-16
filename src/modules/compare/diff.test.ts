import { describe, expect, it } from "vitest";
import { compareTexts, diff, paragraphsOf, wordDiff } from "./diff";

describe("diff", () => {
  it("finds the shortest edit", () => {
    const ops = diff(["a", "b", "c"], ["a", "x", "c"]);
    expect(ops).toEqual([
      { type: "same", items: ["a"] }, { type: "removed", items: ["b"] }, { type: "added", items: ["x"] }, { type: "same", items: ["c"] },
    ]);
    expect(diff([], ["a"])).toEqual([{ type: "added", items: ["a"] }]);
    expect(diff(["a"], [])).toEqual([{ type: "removed", items: ["a"] }]);
    expect(diff(["a", "b"], ["a", "b"])).toEqual([{ type: "same", items: ["a", "b"] }]);
  });

  it("rebuilds both sides", () => {
    const a = [..."the quick brown fox jumps"];
    const b = [..."a quick red fox jumped over"];
    const ops = diff(a, b);
    expect(ops.filter((o) => o.type !== "added").flatMap((o) => o.items).join("")).toBe(a.join(""));
    expect(ops.filter((o) => o.type !== "removed").flatMap((o) => o.items).join("")).toBe(b.join(""));
  });
});

describe("compareTexts", () => {
  it("shows changed, added and removed paragraphs with their numbers", () => {
    const a = paragraphsOf("Shartnoma\nNarxi 100 soʻm.\nMuddat 10 kun.\nOxiri");
    const b = paragraphsOf("Shartnoma\nNarxi 200 soʻm.\nYangi band.\nOxiri");
    const ch = compareTexts(a, b);
    expect(ch.map((c) => c.type)).toEqual(["changed", "removed", "added"]);
    expect(ch[0]).toMatchObject({ aIndex: 1, bIndex: 1 });
    expect(ch[1]).toMatchObject({ a: "Muddat 10 kun.", aIndex: 2 });
    expect(ch[2]).toMatchObject({ b: "Yangi band.", bIndex: 2 });
  });

  it("marks the words that changed", () => {
    expect(wordDiff("Narxi 100 soʻm", "Narxi 200 soʻm")).toEqual([
      { type: "same", text: "Narxi " }, { type: "removed", text: "100" }, { type: "added", text: "200" }, { type: "same", text: " soʻm" },
    ]);
  });

  it("reports nothing for the same text laid out differently", () => {
    expect(compareTexts(paragraphsOf("a  b\n\nc"), paragraphsOf("a b\nc\n"))).toEqual([]);
  });
});
