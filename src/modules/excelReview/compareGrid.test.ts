import { describe, expect, it } from "vitest";
import { diffGrids, gridText, sameCell } from "./compareGrid";
import { delimitedRows } from "../merge/table";
import { xlsxRows } from "../merge/xlsx";

describe("diffGrids", () => {
  it("lists the cells that differ, by address", () => {
    expect(diffGrids([["Ism", "Narx"], ["Ali", "100"]], [["Ism", "Narx"], ["Ali", "120"], ["Vali"]])).toEqual([
      { address: "B2", a: "100", b: "120" }, { address: "A3", a: "", b: "Vali" },
    ]);
  });

  it("treats a number written differently as the same", () => {
    expect(sameCell("1 500,50", "1500.5")).toBe(true);
    expect(sameCell("15%", "0.15")).toBe(true);
    expect(sameCell("100", "101")).toBe(false);
    expect(sameCell(" a ", "a")).toBe(true);
  });

  it("writes a grid as tab-separated text", () => {
    expect(gridText([["a", "b"], ["c", ""]])).toBe("a\tb\nc");
  });
});

describe("raw rows", () => {
  it("keeps empty rows of CSV and xlsx in place", async () => {
    expect(delimitedRows("a,b\n\nc,d")).toEqual([["a", "b"], [""], ["c", "d"]]);
    const { zip } = await import("../templates/docx/zip");
    const bytes = zip([
      { name: "xl/worksheets/sheet1.xml", data: '<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row><row r="3"><c r="B3"><v>2</v></c></row></sheetData></worksheet>' },
    ]);
    expect(await xlsxRows(bytes)).toEqual([["x"], [], ["", "2"]]);
  });
});
