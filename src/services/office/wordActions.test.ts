import { describe, expect, it } from "vitest";
import { mapParagraphs } from "./wordActions";

describe("mapParagraphs", () => {
  it("keeps numbers when nothing changed", () => {
    expect(mapParagraphs(["a", "b", "c"], ["a", "b", "c"])).toEqual([0, 1, 2]);
  });

  it("moves paragraphs after an inserted one", () => {
    expect(mapParagraphs(["a", "b", "c"], ["a", "new", "b", "c"])).toEqual([0, 2, 3]);
  });

  it("moves paragraphs after a deleted one, and loses the deleted one", () => {
    expect(mapParagraphs(["a", "b", "c", "d"], ["a", "c", "d"])).toEqual([0, -1, 1, 2]);
  });

  it("keeps an edited paragraph in place when the length is the same", () => {
    expect(mapParagraphs(["a", "b", "c"], ["a", "B!", "c"])).toEqual([0, 1, 2]);
  });

  it("finds a paragraph in the changed stretch by its text when it is there once", () => {
    expect(mapParagraphs(["x", "a", "y"], ["x", "n1", "a", "n2", "y"])).toEqual([0, 2, 4]);
  });

  it("gives up on empty or repeated texts in the changed stretch", () => {
    expect(mapParagraphs(["x", "", "a", "y"], ["x", "n", "", "a", "a", "z", "y"])).toEqual([0, -1, -1, 6]);
  });
});
