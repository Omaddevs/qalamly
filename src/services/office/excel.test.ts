import { describe, expect, it } from "vitest";
import { EXCEL_TOOL_NAMES, isAddress, readExcelActions, splitRef } from "./excelActions";
import { cellText, columnFormats, columnIndex, columnLetter, isDateFormat, serialToIso } from "./excelWorkbook";

describe("excel references", () => {
  it("splits a sheet from an address", () => {
    expect(splitRef("A1:B2")).toEqual([null, "A1:B2"]);
    expect(splitRef("Sotuv!C3")).toEqual(["Sotuv", "C3"]);
    expect(splitRef("'Oylik hisobot'!A:C")).toEqual(["Oylik hisobot", "A:C"]);
    expect(splitRef("'Ali''s'!A1")).toEqual(["Ali's", "A1"]);
  });

  it("tells addresses from table and defined names", () => {
    for (const a of ["A1", "$B$2:D9", "C:D", "5:7", "xfd1048576"]) expect(isAddress(a), a).toBe(true);
    for (const a of ["Table1", "Soliq", "Table1[Narx]", "A1:"]) expect(isAddress(a), a).toBe(false);
  });

  it("keeps only known actions", () => {
    expect(readExcelActions([{ tool: "write_cells", range: "A1", values: [[1]] }, { tool: "format_disk" }, null])).toEqual([
      { tool: "write_cells", range: "A1", values: [[1]] },
    ]);
    expect(readExcelActions("x")).toEqual([]);
    expect(EXCEL_TOOL_NAMES).toHaveLength(35);
  });
});

describe("excel workbook snapshot", () => {
  it("names columns", () => {
    expect([0, 25, 26, 701].map(columnLetter)).toEqual(["A", "Z", "AA", "ZZ"]);
    expect(columnIndex("AB")).toBe(27);
  });

  it("shows dates and formulas readably", () => {
    expect(isDateFormat("dd.mm.yyyy")).toBe(true);
    expect(isDateFormat("#,##0.00")).toBe(false);
    expect(isDateFormat('# ##0 "soʻm"')).toBe(false);
    expect(isDateFormat("General")).toBe(false);
    expect(serialToIso(45731)).toBe("2025-03-15");
    expect(serialToIso(45731.5)).toBe("2025-03-15 12:00");
    expect(cellText("=SUM(B2:B9)", 1200, "General")).toBe("=SUM(B2:B9) ⇒ 1200");
    expect(cellText(45731, 45731, "dd.mm.yyyy")).toBe("2025-03-15");
    expect(cellText(true, true, "General")).toBe("TRUE");
  });

  it("finds each column's shared number format", () => {
    const formats = [["General", "#,##0"], ["General", "#,##0"], ["General", "0%"]];
    const values = [["a", 1], ["b", 2], ["c", 0.5]];
    expect(columnFormats(formats, values, 2)).toEqual({ D: "#,##0" });
  });
});
