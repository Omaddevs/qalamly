import { describe, expect, it } from "vitest";
import { argText, buildFormula, byName, CATEGORIES, FUNCTIONS, inCategory, isReference, missingArgs, POPULAR, searchFunctions, syntax } from "./formulaCatalog";
import { cleanValue, fillDownGrid, parseNumber, properCase, tidySpaces } from "./cleanup";
import { freeSheetName, templateActions, TEMPLATE_IDS, TEMPLATES } from "./excelTemplates";
import { EXCEL_TOOL_NAMES, needsApostrophe, textSafe } from "../../services/office/excelActions";
import { cellPos, quoteSheet, refFor } from "../../services/office/excelCells";
import { EXCEL_VIEWS, isFeatureView, viewsFor } from "../../types/navigation";

describe("formula catalog", () => {
  it("has unique, well-formed functions in every category", () => {
    const names = FUNCTIONS.map((f) => f.name);
    expect(new Set(names).size).toBe(names.length);
    expect(FUNCTIONS.length).toBeGreaterThanOrEqual(90);
    for (const f of FUNCTIONS) {
      expect(f.example.startsWith(`=`)).toBe(true);
      expect(f.desc.every((d) => d.length > 3)).toBe(true);
    }
    for (const c of CATEGORIES) expect(inCategory(c).length).toBeGreaterThan(2);
    expect(POPULAR.every((n) => byName(n))).toBe(true);
  });

  it("finds functions by name first, then by description in any language", () => {
    expect(searchFunctions("sumif")[0]?.name).toBe("SUMIF");
    expect(searchFunctions("кредит").map((f) => f.name)).toContain("PMT");
    expect(searchFunctions("ştaj").length + searchFunctions("stav").length).toBeGreaterThan(0);
    expect(searchFunctions("  ")).toEqual([]);
  });

  it("shows the syntax in the interface language", () => {
    expect(syntax(byName("SUMIF")!, "en")).toBe("SUMIF(range, criteria, [sum_range])");
    expect(syntax(byName("SUM")!, "uz")).toBe("SUM(son1, …)");
  });

  it("quotes plain words in text arguments and keeps references, numbers and formulas", () => {
    expect(argText("Toşkent", "criteria")).toBe('"Toşkent"');
    expect(argText(">1000", "criteria")).toBe('">1000"');
    expect(argText('say "hi"', "text")).toBe('"say ""hi"""');
    expect(argText("B2:B100", "criteria")).toBe("B2:B100");
    expect(argText("'Savdo 2026'!A:A", "text")).toBe("'Savdo 2026'!A:A");
    expect(argText("12,5", "number")).toBe("12.5");
    expect(argText("=TODAY()-30", "criteria")).toBe("TODAY()-30");
    expect(argText("TODAY()", "text")).toBe("TODAY()");
    expect(argText("yöq", "bool")).toBe("FALSE");
    expect(argText("A2*2", "value")).toBe("A2*2");
    expect(isReference("Sheet1!$A$1:$B$9")).toBe(true);
    expect(isReference("Toşkent")).toBe(false);
  });

  it("builds the formula without trailing empty optional arguments", () => {
    const f = byName("VLOOKUP")!;
    expect(buildFormula("VLOOKUP", [
      { raw: "A2", kind: "value" }, { raw: "Narxlar!A:C", kind: "range" }, { raw: "3", kind: "number" }, { raw: "", kind: "bool" },
    ])).toBe("=VLOOKUP(A2,Narxlar!A:C,3)");
    expect(buildFormula("TODAY", [])).toBe("=TODAY()");
    expect(missingArgs(f, ["A2", "", "3", ""])).toEqual([1]);
  });
});

describe("cleaning", () => {
  it("reads numbers written as text", () => {
    expect(parseNumber("1 250 000")).toBe(1250000);
    expect(parseNumber("1 250 000 soʻm")).toBe(1250000);
    expect(parseNumber("1,250.50")).toBe(1250.5);
    expect(parseNumber("1.250,50")).toBe(1250.5);
    expect(parseNumber("12,5")).toBe(12.5);
    expect(parseNumber("1,250,000")).toBe(1250000);
    expect(parseNumber("1.250.000")).toBe(1250000);
    expect(parseNumber("15%")).toBe(0.15);
    expect(parseNumber("$1,200")).toBe(1200);
    expect(parseNumber("(500)")).toBe(-500);
    expect(parseNumber("Toshkent")).toBeNull();
    expect(parseNumber("12-05-2026")).toBeNull();
    expect(parseNumber("")).toBeNull();
  });

  it("changes only text, and only when something changes", () => {
    expect(tidySpaces("  Ali   Valiyev ")).toBe("Ali Valiyev");
    expect(properCase("oʻzbekiston RESPUBLIKASI")).toBe("Oʻzbekiston Respublikasi");
    expect(properCase("abdulla-xoja")).toBe("Abdulla-Xoja");
    expect(cleanValue("trim", "Ali")).toBeUndefined();
    expect(cleanValue("trim", 5)).toBeUndefined();
    expect(cleanValue("toNumber", "1 000")).toBe(1000);
    expect(cleanValue("lineBreaks", "a\nb")).toBe("a b");
    expect(cleanValue("upper", "ali")).toBe("ALI");
  });

  it("fills blanks from above, never over formulas", () => {
    const values = [["Toşkent", 1], ["", 2], ["", ""], ["Buxoro", 4]];
    const formulas = [["Toşkent", 1], ["", 2], ["", "=A1"], ["Buxoro", 4]];
    expect(fillDownGrid(values, formulas)).toEqual([[undefined, undefined], ["Toşkent", undefined], ["Toşkent", undefined], [undefined, undefined]]);
  });

  it("keeps text that Excel would turn into numbers", () => {
    expect(needsApostrophe("00123")).toBe(true);
    expect(needsApostrophe("+998 90 123 45 67")).toBe(true);
    expect(needsApostrophe("TRUE")).toBe(true);
    expect(needsApostrophe("Ali")).toBe(false);
    expect(textSafe([["00123", "=A1", "Ali", 5]], [["String", "String", "String", "Double"]])).toEqual([["'00123", "=A1", "Ali", 5]]);
  });
});

describe("excel templates", () => {
  it("build every template with known actions on its own sheet, in every language", () => {
    for (const id of TEMPLATE_IDS) {
      for (const lang of ["uz", "ru", "en"]) {
        const actions = templateActions(id, lang, "Savdo 2026");
        expect(actions[0]).toEqual({ tool: "manage_sheet", action: "add", sheet: "Savdo 2026" });
        for (const a of actions) {
          expect(EXCEL_TOOL_NAMES).toContain(a.tool);
          const range = "range" in a ? a.range : "source" in a ? a.source : null;
          if (typeof range === "string") expect(range.startsWith("'Savdo 2026'!")).toBe(true);
          if (a.tool === "write_cells") {
            for (const row of a.values) for (const v of row) if (typeof v === "string" && v.startsWith("=")) expect(v).not.toMatch(/;/);
          }
        }
      }
    }
    expect(TEMPLATES.map((t) => t.id)).toEqual([...TEMPLATE_IDS]);
  });

  it("picks a free sheet name", () => {
    expect(freeSheetName("Budjet", ["Sheet1"])).toBe("Budjet");
    expect(freeSheetName("Budjet", ["budjet", "Budjet (2)"])).toBe("Budjet (3)");
  });
});

describe("cells and navigation", () => {
  it("writes references the way formulas need them", () => {
    expect(quoteSheet("Savdo")).toBe("Savdo");
    expect(quoteSheet("Savdo 2026")).toBe("'Savdo 2026'");
    expect(quoteSheet("A1")).toBe("'A1'");
    expect(quoteSheet("Ali's")).toBe("'Ali''s'");
    expect(refFor("Savdo", "B2:B9", "Savdo")).toBe("B2:B9");
    expect(refFor("Narx lar", "A:C", "Savdo")).toBe("'Narx lar'!A:C");
    expect(cellPos("$AB$12")).toEqual({ row: 11, col: 27 });
  });

  it("gives Excel its own tabs", () => {
    expect(viewsFor("excel")).toEqual(EXCEL_VIEWS);
    expect(viewsFor("word")).not.toContain("formulas");
    expect(isFeatureView("formulas")).toBe(true);
  });
});
