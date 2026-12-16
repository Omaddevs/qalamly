import { describe, expect, it } from "vitest";
import { fieldsInText, fillMarks, key, markFields, mergeDocumentXml } from "./merge";
import { excelDate, parseDelimited, toTable } from "./table";

const p = (...runs: string[]) => `<w:p>${runs.map((r) => `<w:r><w:t>${r}</w:t></w:r>`).join("")}</w:p>`;
const text = (xml: string) => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join("");

describe("fields", () => {
  it("finds field names once each, matching loosely", () => {
    expect(fieldsInText("Hurmatli {{Ism}}! {{ ism }} {{Sana}}")).toEqual(["Ism", "Sana"]);
    expect(key("Oʻqituvchi  Ismi")).toBe(key("o'qituvchi ismi"));
  });

  it("joins a field split over runs and fills it", () => {
    const xml = p("Hurmatli {", "{Is", "m}}, salom {{Sana}}!");
    const marked = markFields(xml);
    const filled = fillMarks(marked, (f) => ({ Ism: "Ali & Vali", Sana: "1.1" } as Record<string, string>)[f]);
    expect(text(filled)).toBe("Hurmatli Ali &amp; Vali, salom 1.1!");
  });

  it("leaves unknown fields as they were and never joins across paragraphs", () => {
    expect(text(fillMarks(markFields(p("{{X}}")), () => undefined))).toBe("{{X}}");
    const two = p("{{A") + p("}}");
    expect(markFields(two)).toBe(two);
  });

  it("turns line breaks in a value into breaks", () => {
    expect(fillMarks(markFields(p("{{Manzil}}")), () => "a\nb")).toContain("a</w:t><w:br/><w:t");
  });
});

describe("mergeDocumentXml", () => {
  const doc = (body: string) => `<?xml version="1.0"?><w:document><w:body>${body}<w:sectPr><w:pgSz w:w="11906"/></w:sectPr></w:body></w:document>`;

  it("repeats the body per row, each copy in a new section, keeping the last section", () => {
    const out = mergeDocumentXml(doc(p("Salom {{Ism}}") + '<wp:docPr id="1" name="x"/>'), [
      (f) => (f === "Ism" ? "Ali" : undefined),
      (f) => (f === "Ism" ? "Vali" : undefined),
    ]);
    expect(text(out)).toBe("Salom AliSalom Vali");
    expect(out.match(/<w:sectPr>/g)).toHaveLength(2);
    expect(out).toContain('<w:type w:val="nextPage"/>');
    expect(out).toContain('<wp:docPr id="100001"');
    expect(out.endsWith('<w:sectPr><w:pgSz w:w="11906"/></w:sectPr></w:body></w:document>')).toBe(true);
  });
});

describe("tables", () => {
  it("reads CSV with quotes and semicolons, and tab-separated text", () => {
    expect(parseDelimited('Ism;Manzil\n"Ali";"Toshkent; Chilonzor"\n\n"Va""li";Buxoro\n')).toEqual({
      columns: ["Ism", "Manzil"], rows: [["Ali", "Toshkent; Chilonzor"], ['Va"li', "Buxoro"]],
    });
    expect(parseDelimited("A\tB\r\n1\t2")).toEqual({ columns: ["A", "B"], rows: [["1", "2"]] });
  });

  it("names empty and repeated columns", () => {
    expect(toTable([["Ism", "", "Ism"], ["a", "b", "c", "d"]]).columns).toEqual(["Ism", "2", "Ism 2", "4"]);
  });

  it("writes Excel dates as dd.mm.yyyy", () => {
    expect(excelDate(45658)).toBe("01.01.2025");
    expect(excelDate(45658.5)).toBe("01.01.2025 12:00");
  });
});

describe("parseXlsx", () => {
  it("reads the first sheet: shared and inline strings, numbers, dates, gaps", async () => {
    const { zip } = await import("../templates/docx/zip");
    const { parseXlsx } = await import("./table");
    const bytes = zip([
      { name: "xl/workbook.xml", data: '<workbook><sheets><sheet name="Ro\'yxat" sheetId="1" r:id="rId1"/></sheets></workbook>' },
      { name: "xl/_rels/workbook.xml.rels", data: '<Relationships><Relationship Id="rId1" Type="x" Target="worksheets/sheet1.xml"/></Relationships>' },
      { name: "xl/sharedStrings.xml", data: "<sst><si><t>Ism</t></si><si><t>Sana</t></si><si><r><t>Ali </t></r><r><t>Valiyev</t></r></si></sst>" },
      { name: "xl/styles.xml", data: '<styleSheet><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>' },
      { name: "xl/worksheets/sheet1.xml", data:
        '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="inlineStr"><is><t>Summa</t></is></c></row>' +
        '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" s="1"><v>45658</v></c><c r="C2"><v>1500.5</v></c></row>' +
        '<row r="3"><c r="C3"><v>7</v></c></row></sheetData></worksheet>' },
    ]);
    expect(await parseXlsx(bytes)).toEqual({
      columns: ["Ism", "Sana", "Summa"],
      rows: [["Ali Valiyev", "01.01.2025", "1500.5"], ["", "", "7"]],
    });
  });
});
