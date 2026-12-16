import { describe, expect, it } from "vitest";
import { formatOutline } from "./document";
import { readActions } from "./wordActions";

describe("formatOutline", () => {
  const p = (text: string, style = "Normal", extra: { list?: boolean; table?: boolean } = {}) =>
    ({ text, style, list: !!extra.list, table: !!extra.table });

  it("numbers paragraphs and marks headings, lists and tables", () => {
    const out = formatOutline([
      p("Hisobot", "Title"), p("Kirish", "Heading1"), p("Matn\vdavomi"), p("band", "Normal", { list: true }),
      p("katak", "Normal", { table: true }), p(""),
    ], 1000);
    expect(out.text).toBe("[0] Title: Hisobot\n[1] H1: Kirish\n[2] Matn davomi\n[3] • band\n[4] (table) katak\n[5] ");
    expect(out.truncated).toBe(false);
  });

  it("stops at whole lines when the limit is reached", () => {
    const out = formatOutline([p("a".repeat(20)), p("b".repeat(20))], 30);
    expect(out).toEqual({ text: `[0] ${"a".repeat(20)}`, truncated: true });
  });
});

describe("formatOutline with formatting and tables", () => {
  const body = { font: "Times New Roman", size: 14, bold: false, alignment: "Justified", lineSpacing: 18, firstLineIndent: 1.25 * 72 / 2.54 };
  const p = (text: string, style = "Normal", format: object = body, table = false) =>
    ({ text, style, list: false, table, format: { ...body, ...format } });

  it("states the body format once and marks paragraphs that differ", () => {
    const out = formatOutline([
      p("Kirish", "Heading1", { size: 16, bold: true, alignment: "Centered", firstLineIndent: 0 }),
      p("Birinchi xatboşi"), p("Ikkinchi xatboşi"), p("Qisman qalin", "Normal", { bold: null }), p(""),
    ], 10_000, [], { page: "A4 · portrait", footer: "Toşkent" });
    expect(out.text.split("\n")).toEqual([
      "Page: A4 · portrait",
      "Footer: Toşkent",
      "Body text: Times New Roman · 14pt · not bold · justify · line 1.5 · first-line 1.25cm",
      "Paragraph formatting in {…} is given where it differs from the body text.",
      "[0] H1: Kirish {16pt · bold · center · first-line 0cm}",
      "[1] Birinchi xatboşi",
      "[2] Ikkinchi xatboşi",
      "[3] Qisman qalin {partly bold}",
      "[4] ",
    ]);
  });

  it("shows each top-level table as numbered rows", () => {
    const out = formatOutline([
      p("Jadval:"), p("№", "Normal", {}, true), p("Ism", "Normal", {}, true), p("1", "Normal", {}, true), p("Ali\rVali", "Normal", {}, true), p("Oxiri"),
    ], 10_000, [{ values: [["№", "Ism"], ["1", "Ali\rVali"]], style: "TableGrid", headerRows: 1 }]);
    expect(out.text.split("\n").slice(-5)).toEqual([
      "[0] Jadval:",
      "[1-4] T1 table, 2×2, Table Grid, 1 header row",
      "  r1: № | Ism",
      "  r2: 1 | Ali / Vali",
      "[5] Oxiri",
    ]);
  });

  it("lists review comments at the top", () => {
    const out = formatOutline([p("Matn")], 10_000, [], {
      comments: [{ author: "Ali", text: "Manba kerak", on: "2020-yil", resolved: false }, { author: "Vali", text: "OK", on: "x", resolved: true }],
    });
    expect(out.text.split("\n").slice(0, 3)).toEqual([
      "Comments (2):", "C1 by Ali on «2020-yil»: Manba kerak", "C2 (resolved) by Vali on «x»: OK",
    ]);
  });

  it("falls back to table paragraphs when tables don't match", () => {
    const out = formatOutline([p("a", "Normal", {}, true)], 1000, []);
    expect(out.text.split("\n").pop()).toBe("[0] (table) a");
  });
});

describe("readActions", () => {
  it("keeps known actions only", () => {
    expect(readActions([{ tool: "insert_toc", position: "start" }, { tool: "rm" }, null, "x"])).toEqual([{ tool: "insert_toc", position: "start" }]);
    expect(readActions(undefined)).toEqual([]);
  });
});
