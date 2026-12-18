import { afterEach, describe, expect, it, vi } from "vitest";
import { formatOutline as mainOutline } from "../services/office/document";
import { mapParagraphs as mainMap } from "../services/office/wordActions";
import { applyActions, formatOutline, mapParagraphs, readActions } from "./wordchat";
import { mdToWordHtml } from "./md";

const paras = [
  { text: "Hisobot", style: "Title", list: false, table: false, format: { font: "Arial", size: 20, bold: true, alignment: "Centered" } },
  { text: "Kirish", style: "Heading1", list: false, table: false, format: { font: "Arial", size: 16, bold: true } },
  { text: "Birinchi xatboshi.", style: "Normal", list: false, table: false, format: { font: "Times New Roman", size: 14, bold: false, alignment: "Justified", lineSpacing: 18, firstLineIndent: 35.4 } },
  { text: "Ikkinchi xatboshi.", style: "Normal", list: false, table: false, format: { font: "Times New Roman", size: 14, bold: false, alignment: "Justified", lineSpacing: 18, firstLineIndent: 35.4 } },
  { text: "Olma", style: "Normal", list: true, table: false, format: { font: "Arial", size: 12, bold: null } },
  { text: "a", style: "Normal", list: false, table: true },
  { text: "b", style: "Normal", list: false, table: true },
  { text: "Yakun.", style: "Normal", list: false, table: false, format: { font: "Times New Roman", size: 14, bold: false, color: "#FF0000" } },
];

describe("the IE11 pane's Word outline", () => {
  it("is the same text as the main app's", () => {
    const tables = [{ values: [["a", "b"]], style: "TableGrid", headerRows: 1 }];
    const extras = { header: "Yuqori", footer: "Past" };
    expect(formatOutline(paras, 100000, tables, extras)).toBe(mainOutline(paras, 100000, tables, extras).text);
    expect(formatOutline(paras, 100000, [], {})).toBe(mainOutline(paras, 100000, [], {}).text);
    expect(formatOutline(paras, 120, tables, extras)).toBe(mainOutline(paras, 120, tables, extras).text);
  });

  it("maps paragraphs like the main app", () => {
    const before = ["a", "b", "c", "d", "e"];
    for (const now of [before, ["a", "x", "b", "c", "d", "e"], ["a", "c", "d", "e"], ["z", "a", "b", "c"], ["a", "b", "q", "d", "e"]]) {
      expect(mapParagraphs(before, now)).toEqual(mainMap(before, now));
    }
  });
});

describe("mdToWordHtml", () => {
  it("writes headings, lists, tables and alignment", () => {
    const html = mdToWordHtml("# Sarlavha\n\nMatn **qalin**.\n\n- bir\n- ikki\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n^^ Markaz");
    expect(html).toContain("<h1>Sarlavha</h1>");
    expect(html).toContain("<p>Matn <b>qalin</b>.</p>");
    expect(html).toContain("<ul><li>bir</li><li>ikki</li></ul>");
    expect(html).toContain("<td style=\"border:1px solid #000\"><b>A</b></td>");
    expect(html).toContain('<p style="text-align:center">Markaz</p>');
  });
});

// A tiny stand-in for Word's object model: enough to see the actions run in order and report.
function fakeWord(texts: string[], opts: { api13?: boolean; found?: number } = {}) {
  const log: string[] = [];
  const mkPara = (text: string, i: number) => ({
    text, tableNestingLevel: 0, styleBuiltIn: "Normal", font: {} as Record<string, unknown>, isListItem: false,
    delete: () => log.push(`delete ${i}`),
    insertText: (t: string, loc: string) => log.push(`text ${i} ${loc} ${t}`),
    insertParagraph: (_t: string, loc: string) => ({ insertHtml: (h: string, l: string) => log.push(`html ${loc} ${i} ${l} ${h}`) }),
    getRange: () => ({ expandTo: () => ({ search: () => ({ load: () => undefined, items: [] }) }) }),
    set alignment(v: string) { log.push(`align ${i} ${v}`); },
  });
  const items = texts.map(mkPara);
  const ranges = Array.from({ length: opts.found ?? 0 }, (_, k) => ({
    font: {}, insertText: (t: string, loc: string) => log.push(`replace#${k} ${loc} ${t}`),
    paragraphs: { getFirst: () => items[0] },
  }));
  const body = {
    paragraphs: { items, load: () => undefined, getLast: () => items[items.length - 1] },
    tables: { items: [], load: () => undefined },
    search: () => ({ load: () => undefined, items: ranges }),
    insertHtml: (h: string, loc: string) => log.push(`body ${loc} ${h}`),
    getRange: () => ({ font: {} }),
  };
  const ctx = { document: { body, sections: { items: [], load: () => undefined }, getSelection: () => ({}) }, sync: () => Promise.resolve() };
  vi.stubGlobal("Word", { run: (fn: (c: unknown) => Promise<unknown>) => fn(ctx) });
  vi.stubGlobal("Office", { context: { requirements: { isSetSupported: (_s: string, v: string) => (opts.api13 ?? true) || v === "1.1" } } });
  return log;
}

describe("applyActions in Word 2016/2019", () => {
  afterEach(() => vi.unstubAllGlobals());
  const run = (actions: unknown[], extra: Record<string, unknown> = {}) => new Promise<unknown>((done) =>
    applyActions(readActions(actions), { images: {}, tocPlaceholder: "toc", ...extra }, done));

  it("runs each action in order and reports each result", async () => {
    const log = fakeWord(["Bir", "Ikki", "Uch"], { found: 2 });
    const results = await run([
      { tool: "replace_text", find: "x", replace: "y" },
      { tool: "delete_paragraphs", from: 1, to: 1 },
      { tool: "add_comment", find: "Bir", comment: "?" },
      { tool: "insert_content", markdown: "## Yangi", position: "end" },
      { tool: "delete_paragraphs", from: 7, to: 9 },
    ], { outlineParagraphs: 3, outlineTexts: ["Bir", "Ikki", "Uch"] });
    expect(results).toEqual([
      { ok: true, count: 2 },
      { ok: true, count: 1 },
      { ok: false, error: "unsupported" },
      { ok: true },
      { ok: false, error: "notFound" },
    ]);
    expect(log).toEqual(["replace#0 Replace y", "replace#1 Replace y", "delete 1", "body End <h2>Yangi</h2>"]);
  });

  it("finds paragraphs again after the document changed, and refuses when it can't tell", async () => {
    const log = fakeWord(["Yangi", "Bir", "Ikki", "Uch"]);
    const results = await run([{ tool: "insert_content", markdown: "Matn", position: "after_paragraph", paragraph: 2 }],
      { outlineParagraphs: 3, outlineTexts: ["Bir", "Ikki", "Uch"] });
    expect(results).toEqual([{ ok: true }]);
    expect(log).toEqual(["html After 3 Replace <p>Matn</p>"]);
  });

  it("says unsupported for tables in Word 2016 without WordApi 1.3", async () => {
    fakeWord(["Bir"], { api13: false });
    expect(await run([{ tool: "delete_table", table: 1 }, { tool: "apply_style", target: { type: "paragraphs", from: 0, to: 0 }, style: "Heading1" }]))
      .toEqual([{ ok: false, error: "unsupported" }, { ok: false, error: "unsupported" }]);
  });
});
