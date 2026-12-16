import { describe, expect, it } from "vitest";
import { columnName, startOf } from "./excelReview";

describe("cell addresses", () => {
  it("names columns and finds where a range starts", () => {
    expect([0, 25, 26, 27, 701, 702].map(columnName)).toEqual(["A", "Z", "AA", "AB", "ZZ", "AAA"]);
    expect(startOf("'Oylik hisobot'!$C$7:D9")).toEqual({ row: 6, col: 2 });
    expect(startOf("AB12")).toEqual({ row: 11, col: 27 });
  });
});
