import { describe, expect, it } from "vitest";
import { convert } from "../../modules/transliteration/alifbo";
import { edges, fitEdges, formatKey, markSegments, readSegments, splitConverted, stripTags, taggedCount } from "./wordSegments";

const cyr2old = (s: string) => convert(s, "cyr", "old");
const old2cyr = (s: string) => convert(s, "old", "cyr");

describe("formatKey", () => {
  it("is null for mixed formatting", () => {
    expect(formatKey({ name: "Arial", bold: null })).toBeNull();
    expect(formatKey({ name: "Arial", underline: "Mixed" })).toBeNull();
    expect(formatKey({ name: "" })).toBeNull();
  });
  it("tells formattings and links apart", () => {
    const a = formatKey({ name: "Arial", size: 12, bold: true });
    expect(a).toBe(formatKey({ name: "Arial", size: 12, bold: true }));
    expect(a).not.toBe(formatKey({ name: "Arial", size: 12, bold: false }));
    expect(a).not.toBe(formatKey({ name: "Arial", size: 12, bold: true }, "https://x.uz"));
  });
});

describe("splitConverted", () => {
  it("keeps each part's share of a conversion", () => {
    // A bold "Ш" then "аҳар": "Sh" stays bold, "ahar" not.
    expect(splitConverted(["Ш", "аҳар"], cyr2old)).toEqual(["Sh", "ahar"]);
    expect(splitConverted(["ШАҲ", "АР"], cyr2old)).toEqual(["SHAH", "AR"]);
    expect(splitConverted(["Ис", "м:\t", "Али"], cyr2old)).toEqual(["Is", "m:\t", "Ali"]);
  });
  it("gives a part's text to the next one when a letter spans the cut", () => {
    const parts = splitConverted(["s", "hahar"], old2cyr);
    expect(parts.join("")).toBe(old2cyr("shahar"));
    expect(parts[0]).toBe("");
  });
  it("always adds up to the whole conversion", () => {
    const words = ["Ўзбекистон", "ЕЛКА", "ёзув", "Oʻzbekiston", "Chorshanba"];
    for (const w of words) {
      for (let cut = 1; cut < w.length; cut++) {
        const conv = /[А-Яа-яЎўҚқҒғҲҳЁё]/.test(w) ? cyr2old : old2cyr;
        expect(splitConverted([w.slice(0, cut), w.slice(cut)], conv).join("")).toBe(conv(w));
      }
    }
  });
});

describe("edges and fitEdges", () => {
  it("splits spaces off", () => {
    expect(edges("  Ism:\t")).toEqual({ lead: "  ", core: "Ism:", trail: "\t" });
    expect(edges("\t ")).toEqual({ lead: "\t ", core: "", trail: "" });
  });
  it("keeps the old part's spaces and tabs", () => {
    expect(fitEdges("Ism:\t", " Name: ")).toBe("Name:\t");
    expect(fitEdges("Salom ", "Hello")).toBe("Hello ");
    expect(fitEdges("a", "two\nlines")).toBe("two lines");
  });
});

describe("markSegments / readSegments", () => {
  const segs = [{ text: "Ism:" }, { text: "\t" }, { text: "Ali Valiyev " }, { text: "2024" }];
  it("tags the parts with letters only", () => {
    expect(markSegments(segs)).toBe("<t1>Ism:</t1>\t<t2>Ali Valiyev</t2> 2024");
    expect(taggedCount(segs)).toBe(2);
    expect(markSegments([{ text: "Salom dunyo" }])).toBe("Salom dunyo");
  });
  it("reads tags back in order", () => {
    expect(readSegments("<t1>Name:</t1>\t<t2>Ali Valiyev</t2> 2024", 2)).toEqual(["Name:", "Ali Valiyev"]);
    expect(readSegments("<t2>B</t2> and <t1>A</t1>", 2)).toEqual(["A", "B"]);
  });
  it("refuses broken tags", () => {
    expect(readSegments("<t1>Name:</t1> Ali", 2)).toBeNull();
    expect(readSegments("<t1>a</t1><t1>b</t1><t2>c</t2>", 2)).toBeNull();
    expect(readSegments("<t1>a<t2>b</t2></t1>", 2)).toBeNull();
    expect(readSegments("<t1>a</t1><t2>b</t2><t3>c</t3>", 2)).toBeNull();
    expect(stripTags("<t1>a</t1> <t2>b</t2>")).toBe("a b");
  });
});
