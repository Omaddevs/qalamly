import { describe, expect, it } from "vitest";
import { parseInline, parseMarkdown, toHtml, toPlainText } from "./markdown";

const ANSWER = `## Kirish

Biroq zamonaviy turmush tarzi omillari hamon dolzarbligicha qolmoqda.

**Tadqiqotning maqsadi**: qon tomirlar salomatligini saqlash.

**Tadqiqotning vazifalari:**
- inson tanasining tuzilish darajalarini oʻrganish;
- qon tomirlar turlarini *tavsiflash*;

1. Birinchi
2. Ikkinchi`;

describe("parseInline", () => {
  it("reads bold, italic and code, and leaves unclosed marks as text", () => {
    expect(parseInline("**Maqsad**: *muhim* `x` 2*3")).toEqual([
      { text: "Maqsad", bold: true }, { text: ": " }, { text: "muhim", italic: true }, { text: " " },
      { text: "x", code: true }, { text: " 2*3" },
    ]);
    expect(parseInline("**a *b* c**")).toEqual([
      { text: "a ", bold: true }, { text: "b", bold: true, italic: true }, { text: " c", bold: true },
    ]);
  });
});

describe("parseMarkdown", () => {
  it("splits an answer into headings, paragraphs and lists", () => {
    const blocks = parseMarkdown(ANSWER);
    expect(blocks.map((b) => b.type)).toEqual(["heading", "paragraph", "paragraph", "paragraph", "list", "list"]);
    expect(blocks[4]).toMatchObject({ type: "list", ordered: false });
    expect(blocks[5]).toMatchObject({ type: "list", ordered: true, items: [[{ text: "Birinchi" }], [{ text: "Ikkinchi" }]] });
  });

  it("gives clean text without any Markdown symbols", () => {
    const text = toPlainText(parseMarkdown(ANSWER));
    expect(text).not.toMatch(/\*|##/);
    expect(text).toContain("Tadqiqotning maqsadi: qon tomirlar");
    expect(text).toContain("• inson tanasining");
    expect(text).toContain("1. Birinchi");
  });

  it("makes escaped HTML for the clipboard", () => {
    expect(toHtml(parseMarkdown("**<b>x</b>** & y"))).toBe("<p><strong>&lt;b&gt;x&lt;/b&gt;</strong> &amp; y</p>");
    expect(toHtml(parseMarkdown("- a\n- b"))).toBe("<ul><li>a</li><li>b</li></ul>");
  });
});
