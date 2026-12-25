import { describe, expect, it } from "vitest";
import {
  coverCrop, creditLine, estimateRoom, flattenLevels, joinParagraphs, kindOfPlaceholder, kindOfPlaceholderName, overflows,
  parseSlotText, tableAsText, tableFont,
} from "./text";

describe("parseSlotText", () => {
  it("reads bullets, sub-bullets, plain lines and bold terms", () => {
    expect(parseSlotText("Yurak — markaziy aʼzo\n\n- **Miokard** — muskul qavati\n  - qisqaradi\n* Endokard", "body")).toEqual([
      { text: "Yurak — markaziy aʼzo", level: 0, bullet: false, bold: [] },
      { text: "Miokard — muskul qavati", level: 0, bullet: true, bold: [[0, 7]] },
      { text: "qisqaradi", level: 1, bullet: true, bold: [] },
      { text: "Endokard", level: 0, bullet: true, bold: [] },
    ]);
  });

  it("keeps titles plain and drops unpaired or italic marks", () => {
    expect(parseSlotText("- **Yurak** tuzilishi", "title")).toEqual([{ text: "Yurak tuzilishi", level: 0, bullet: false, bold: [[0, 5]] }]);
    expect(parseSlotText("- a **b** c **d", "body")[0]).toEqual({ text: "a b c d", level: 0, bullet: true, bold: [[2, 1]] });
    expect(parseSlotText("*kursiv* soʻz", "text")[0]?.text).toBe("kursiv soʻz");
  });

  it("keeps numbered lines as written", () => {
    expect(parseSlotText("1. Kirish\n2. Asosiy qism", "body").map((p) => [p.text, p.bullet])).toEqual([["1. Kirish", false], ["2. Asosiy qism", false]]);
  });
});

describe("joinParagraphs", () => {
  it("joins with one character between paragraphs and moves bold parts with them", () => {
    const j = joinParagraphs(parseSlotText("- **A** b\n  - c **d**", "body"));
    expect(j.text).toBe("A b\nc d");
    expect(j.paragraphs).toEqual([{ start: 0, length: 3, level: 0, bullet: true }, { start: 4, length: 3, level: 1, bullet: true }]);
    expect(j.bold).toEqual([[0, 1], [6, 1]]);
  });

  it("writes sub-bullets with a dash where indent levels are missing", () => {
    expect(flattenLevels(parseSlotText("  - **x** y", "body"))).toEqual([{ text: "– x y", level: 0, bullet: true, bold: [[2, 1]] }]);
  });
});

describe("boxes", () => {
  it("estimates the room of a box from its size and font", () => {
    expect(estimateRoom("title", 860, 80, 40)).toEqual({ chars: 42, lines: 1 });
    expect(estimateRoom("body", 860, 360, 20)).toEqual({ chars: 1148, lines: 14 });
    expect(estimateRoom("picture", 500, 400)).toEqual({ chars: 0, lines: 0 });
  });

  it("knows placeholders by type and by name in three languages", () => {
    expect(kindOfPlaceholder("CenterTitle")).toBe("title");
    expect(kindOfPlaceholder("Content")).toBe("body");
    expect(kindOfPlaceholder("Picture")).toBe("picture");
    expect(kindOfPlaceholder("SlideNumber")).toBeNull();
    expect(kindOfPlaceholderName("Title 1")).toBe("title");
    expect(kindOfPlaceholderName("Подзаголовок 2")).toBe("subtitle");
    expect(kindOfPlaceholderName("Объект 2")).toBe("body");
    expect(kindOfPlaceholderName("Рисунок 3")).toBe("picture");
    expect(kindOfPlaceholderName("Date Placeholder 3")).toBeNull();
    expect(kindOfPlaceholderName("Oval 7")).toBeUndefined();
  });

  it("sees text that would overflow", () => {
    const room = { chars: 100, lines: 4 };
    expect(overflows(parseSlotText("- qisqa\n- qisqa", "body"), room)).toBe(false);
    expect(overflows(parseSlotText("- a\n- b\n- c\n- d\n- e", "body"), room)).toBe(true);
    expect(overflows(parseSlotText("x".repeat(95), "body"), room)).toBe(true);
  });
});

describe("tables and pictures", () => {
  it("writes a table as lines where tables cannot be added", () => {
    expect(tableAsText({ header: ["Bosqich", "Yil", "Natija"], rows: [["Birinchi", "1991", "Mustaqillik"]] }))
      .toBe("- **Birinchi** — Yil: 1991; Natija: Mustaqillik");
  });

  it("sizes a table's font to its rows", () => {
    expect(tableFont(3, 300)).toBe(18);
    expect(tableFont(9, 300)).toBe(14);
    expect(tableFont(20, 200)).toBe(10);
  });

  it("cuts a picture to the box without stretching it", () => {
    expect(coverCrop(1600, 900, 400, 400)).toEqual({ sx: 350, sy: 0, sw: 900, sh: 900 });
    expect(coverCrop(1000, 1500, 400, 200)).toEqual({ sx: 0, sy: 400, sw: 1000, sh: 500 });
    expect(coverCrop(800, 400, 0, 100)).toEqual({ sx: 0, sy: 0, sw: 800, sh: 400 });
  });

  it("credits a picture", () => {
    expect(creditLine({ title: "Registon", author: "Ali", license: "CC BY-SA 4.0" })).toBe("Registon · Ali · CC BY-SA 4.0 · Wikimedia Commons");
  });
});
