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

describe("readActions", () => {
  it("keeps known actions only", () => {
    expect(readActions([{ tool: "insert_toc", position: "start" }, { tool: "rm" }, null, "x"])).toEqual([{ tool: "insert_toc", position: "start" }]);
    expect(readActions(undefined)).toEqual([]);
  });
});
