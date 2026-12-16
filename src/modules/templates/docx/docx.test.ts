import { describe, expect, it } from "vitest";
import { dropRepeatedHeading, parseTemplateMarkdown } from "./blocks";
import { buildDocx, documentXml, docxFileName } from "./build";
import { crc32, zip } from "./zip";

describe("template markdown", () => {
  it("reads alignment marks, tables and headings", () => {
    const blocks = parseTemplateMarkdown([
      "# SARLAVHA",
      "^^ **1-jadval. Natijalar**",
      "| Koʻrsatkich | Qiymat |",
      "| --- | ---: |",
      "| A | 1 |",
      "| B |",
      "",
      ">> Direktor A.A. Aliyev",
      "## Bob",
      "Matn **qalin**.",
      "- bir",
      "- ikki",
    ].join("\n"));
    expect(blocks.map((b) => b.type)).toEqual(["heading", "paragraph", "table", "paragraph", "heading", "paragraph", "list"]);
    expect(blocks[0]).toMatchObject({ level: 0 });
    expect(blocks[1]).toMatchObject({ align: "center" });
    expect(blocks[2]).toMatchObject({ rows: [[[{ text: "Koʻrsatkich" }], [{ text: "Qiymat" }]], [[{ text: "A" }], [{ text: "1" }]], [[{ text: "B" }], []]] });
    expect(blocks[3]).toMatchObject({ align: "right" });
    expect(blocks[4]).toMatchObject({ level: 1 });
  });

  it("keeps fill-in lines instead of reading them as emphasis", () => {
    const blocks = parseTemplateMarkdown("«__» ______ 20__-yil\n>> __________ (imzo)");
    expect(blocks).toMatchObject([
      { type: "paragraph", spans: [{ text: "«__» ______ 20__-yil" }] },
      { type: "paragraph", align: "right", spans: [{ text: "__________ (imzo)" }] },
    ]);
  });

  it("puts section subheadings under Heading 1", () => {
    const blocks = parseTemplateMarkdown("## 1.1. Tuzilishi\nMatn\n### Qism", 1);
    expect(blocks).toMatchObject([{ level: 2 }, { type: "paragraph" }, { level: 3 }]);
  });

  it("drops a repeated section heading", () => {
    const blocks = parseTemplateMarkdown("## I BOB. Nazariya\nMatn", 1);
    expect(dropRepeatedHeading(blocks, "I BOB. NAZARIYA")).toHaveLength(1);
  });
});

describe("docx", () => {
  const sections = [
    { heading: "KIRISH", blocks: parseTemplateMarkdown("**Mavzuning dolzarbligi.** Matn & <belgi>.", 1) },
    { heading: "I BOB. Nazariya", blocks: parseTemplateMarkdown("## 1.1. Tuzilishi\nMatn\n1. bir\n2. ikki\n\n- a\n\n1. yana", 1) },
  ];
  const input = { templateId: "business-plan", lang: "uz" as const, title: "Nonvoyxona", info: { year: 2026, author: "Ali" }, sections };

  it("lays out cover page, contents and chapters with styles", () => {
    const xml = documentXml(input);
    expect(xml).toContain("BIZNES-REJA");
    expect(xml).toContain("Nonvoyxona");
    expect(xml).toContain("Tayyorladi:");
    expect(xml).toContain('<w:vAlign w:val="both"/>');
    expect(xml).toContain('TOC \\o "1-2"');
    expect(xml).toContain('<w:pStyle w:val="Heading1"/>');
    expect(xml).toContain('<w:pStyle w:val="Heading2"/>');
    expect(xml).toContain("Matn &amp; &lt;belgi&gt;.");
    // Two numbered lists, each restarting: numIds 2 and 3.
    expect(xml).toContain('<w:numId w:val="2"/>');
    expect(xml).toContain('<w:numId w:val="3"/>');
  });

  it("packs a zip with every part", () => {
    const bytes = buildDocx(input);
    const text = new TextDecoder().decode(bytes);
    for (const part of ["[Content_Types].xml", "word/document.xml", "word/styles.xml", "word/numbering.xml", "word/footer1.xml", "docProps/core.xml"]) {
      expect(text).toContain(part);
    }
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);
  });

  it("makes short documents without title page", () => {
    const xml = documentXml({ templateId: "application", lang: "ru", title: "Заявление", info: { year: 2026 }, blocks: parseTemplateMarkdown("^^ **ЗАЯВЛЕНИЕ**\nТекст") });
    expect(xml).not.toContain("vAlign");
    expect(xml).toContain("<w:titlePg/>");
  });

  it("names files safely", () => {
    expect(docxFileName('a/b: "c"')).toBe("a b c .docx".replace(" .", "."));
  });
});

describe("zip", () => {
  it("computes CRC-32", () => {
    expect(crc32(new TextEncoder().encode("123456789"))).toBe(0xcbf43926);
  });
  it("ends with the central directory record", () => {
    const out = zip([{ name: "a.txt", data: "hi" }]);
    const view = new DataView(out.buffer);
    expect(view.getUint32(out.length - 22, true)).toBe(0x06054b50);
  });
});
