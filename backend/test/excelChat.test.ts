import type Anthropic from "@anthropic-ai/sdk";
import { describe, expect, it } from "vitest";
import { ClaudeAi } from "../src/ai/service.js";
import { EXCEL_TOOLS, ExcelAction, parseExcelToolCall } from "../src/ai/excelTools.js";
import { columnIndex, columnLetter, findInWorkbook, formatWorkbook, parseRef, readRange, Workbook, workbookForPrompt } from "../src/ai/workbook.js";

type Msg = Partial<Anthropic.Beta.BetaMessage> & { content: Anthropic.Beta.BetaContentBlock[] };

function fakeClient(replies: Msg[]) {
  const requests: Anthropic.Beta.MessageCreateParams[] = [];
  const client = {
    beta: {
      messages: {
        stream(params: Anthropic.Beta.MessageCreateParams) {
          requests.push({ ...params, messages: [...params.messages] });
          const reply = replies.shift();
          if (!reply) throw new Error("no more replies");
          return {
            on() {},
            async finalMessage() {
              return { stop_reason: "end_turn", usage: { input_tokens: 100, output_tokens: 20 }, ...reply };
            },
          };
        },
      },
    },
  };
  return { client: client as unknown as Anthropic, requests };
}

const toolUse = (id: string, name: string, input: unknown) => ({ type: "tool_use", id, name, input }) as Anthropic.Beta.BetaToolUseBlock;
const text = (t: string) => ({ type: "text", text: t }) as Anthropic.Beta.BetaTextBlock;

const sheet = (name: string, cells: string[][], extra: Partial<Workbook["sheets"][number]> = {}): Workbook["sheets"][number] => ({
  name, visible: true, used: cells.length ? `A1:${columnLetter((cells[0]?.length ?? 1) - 1)}${cells.length}` : undefined,
  top: 0, left: 0, rows: cells.length, columns: cells[0]?.length ?? 0, cells, ...extra,
});

const book: Workbook = {
  activeSheet: "Sotuv",
  selection: "Sotuv!B2",
  sheets: [
    sheet("Sotuv", [["Mahsulot", "Soni", "Narx", "Jami"], ["Olma", "12", "5000", "=B2*C2 ⇒ 60000"], ["", "", "", ""], ["Nok", "3", "7000", "=B4*C4 ⇒ 21000"]], {
      formats: { C: "#,##0" }, tables: [{ name: "Sotuvlar", range: "A1:D4", headers: ["Mahsulot", "Soni", "Narx", "Jami"] }],
    }),
    sheet("Oylik hisobot", []),
  ],
};

describe("excel tools", () => {
  it("every tool has a matching action schema", () => {
    expect(EXCEL_TOOLS.map((t) => t.name).sort()).toEqual(ExcelAction.options.map((o) => o.shape.tool.value).sort());
  });

  it("accepts good calls and explains bad ones", () => {
    const ok = (name: string, input: object) => expect(parseExcelToolCall(name, input).ok, `${name} ${JSON.stringify(input)}`).toBe(true);
    const bad = (name: string, input: object) => expect(parseExcelToolCall(name, input).ok, `${name} ${JSON.stringify(input)}`).toBe(false);
    ok("write_cells", { range: "A1", values: [["Sana", 12, true, null, "=SUM(B2:B9)"]] });
    bad("write_cells", { range: "A1", values: [] });
    ok("fill_formula", { range: "E2:E50", formula: "=C2*D2" });
    bad("fill_formula", { range: "E2:E50", formula: "C2*D2" });
    ok("sort_range", { range: "Sotuvlar", by: [{ column: "Narx", ascending: false }] });
    ok("filter_range", { range: "A1:D9", column: "B", condition: { operator: ">", value: 10 } });
    bad("filter_range", { range: "A1:D9", column: "B", values: ["a"], top: { count: 3 } });
    ok("filter_range", { range: "A1:D9", clear: true });
    ok("format_cells", { range: "A1:D1", font: { bold: true, color: "#FFFFFF" }, fill: "#1F4E78", align: "center" });
    bad("format_cells", { range: "A1:D1" });
    bad("format_cells", { range: "A1", fill: "blue" });
    ok("conditional_format", { range: "D2:D9", type: "color_scale", colors: ["#F8696B", "#63BE7B"] });
    bad("conditional_format", { range: "D2:D9", type: "cell_value", operator: "greater", value: 5 });
    ok("conditional_format", { range: "D2:D9", type: "cell_value", operator: "between", value: 1, value2: 5, style: { fill: "#FFC7CE" } });
    ok("data_validation", { range: "B2:B100", type: "list", list: ["Ha", "Yöq"] });
    bad("data_validation", { range: "B2:B100", type: "list" });
    ok("create_table", { range: "A1:D4", has_headers: true, name: "Sotuvlar", style: "TableStyleMedium2" });
    bad("create_table", { range: "A1:D4", has_headers: true, name: "Sotuv lar" });
    bad("create_table", { range: "A1:D4", has_headers: true, style: "TableStyleMedium99" });
    ok("create_chart", { source: "A1:B9", type: "column", title: "Savdo" });
    bad("create_chart", { source: "A1:B9", type: "pie3d" });
    ok("create_pivot", { source: "Sotuvlar", new_sheet: "Svodka", rows: ["Mahsulot"], values: [{ field: "Jami" }] });
    bad("create_pivot", { source: "Sotuvlar", rows: ["Mahsulot"], values: [{ field: "Jami" }] });
    ok("manage_sheet", { action: "add", sheet: "Hisobot" });
    bad("manage_sheet", { action: "rename", sheet: "Hisobot" });
    bad("manage_sheet", { action: "add", sheet: "a/b" });
    ok("set_hyperlink", { cell: "A1", url: "https://qalamly.uz" });
    bad("set_hyperlink", { cell: "A1", url: "javascript:alert(1)" });
    ok("transliterate", { range: "A:A", to: "latin" });
    bad("delete_everything", {});
  });
});

describe("workbook text", () => {
  it("shows sheets, tables and rows with cell addresses", () => {
    const t = formatWorkbook(book);
    expect(t).toContain("Active sheet: Sotuv.");
    expect(t).toContain("Selection: Sotuv!B2");
    expect(t).toContain("Table Sotuvlar A1:D4");
    expect(t).toContain("Number formats: C: #,##0");
    expect(t).toContain("2: A=Olma | B=12 | C=5000 | D==B2*C2 ⇒ 60000");
    expect(t).not.toContain("\n3:");
    expect(t).toContain("## Sheet 'Oylik hisobot': empty");
  });

  it("parses references and reads ranges", () => {
    expect(columnLetter(0)).toBe("A");
    expect(columnLetter(27)).toBe("AB");
    expect(columnIndex("AB")).toBe(27);
    expect(parseRef("'Oylik hisobot'!$B$2:C9", "X")).toEqual({ sheet: "Oylik hisobot", r1: 1, c1: 1, r2: 8, c2: 2 });
    expect(parseRef("4:4", "Sotuv")).toMatchObject({ sheet: "Sotuv", r1: 3, r2: 3, c1: 0 });
    expect(parseRef("hello world", "Sotuv")).toBeNull();
    expect(readRange(book, "A4:B4").content).toBe("4: A=Nok | B=3");
    expect(readRange(book, "Yoq!A1").ok).toBe(false);
    expect(findInWorkbook(book, "nok")).toBe("Sotuv!A4: Nok");
  });

  it("condenses a big workbook", () => {
    const rows = Array.from({ length: 5000 }, (_, i) => [`Mijoz ${i}`, String(i * 10), "Toshkent shahri, Chilonzor tumani"]);
    rows[4000] = ["Maxsus mijoz", "1", "Samarqand"];
    const big: Workbook = { activeSheet: "Data", sheets: [sheet("Data", rows)] };
    const shown = workbookForPrompt(big);
    expect(shown.long).toBe(true);
    expect(shown.text.length).toBeLessThan(85_000);
    expect(shown.text).toContain("not shown");
    expect(shown.text).not.toContain("Maxsus");
    expect(findInWorkbook(big, "maxsus")).toBe("Data!A4001: Maxsus mijoz");
  });
});

describe("chat in Excel", () => {
  const input = { messages: [{ role: "user" as const, text: "Jami qatorini qöş" }], workbook: book };

  it("sends the workbook, uses Excel tools and returns the actions", async () => {
    const { client, requests } = fakeClient([
      { stop_reason: "tool_use", content: [toolUse("t1", "write_cells", { range: "A5", values: [["Jami", "=SUM(B2:B4)"]] }), toolUse("t2", "page_setup", {})] },
      { content: [text("5-qatorga jami qöşdim.")] },
    ]);
    const out = await new ClaudeAi("key", "m", client).chat(input);
    expect(out.actions).toEqual([{ tool: "write_cells", range: "A5", values: [["Jami", "=SUM(B2:B4)"]] }]);
    expect(requests[0]?.tools?.length).toBe(EXCEL_TOOLS.length);
    expect(requests[0]?.system).toMatchObject([{ text: expect.stringContaining("Excel"), cache_control: { type: "ephemeral" } }]);
    expect(requests[0]?.messages[0]?.content).toContain("<workbook>\nWorkbook: 2 sheets");
    expect(requests[1]?.messages.at(-1)?.content).toMatchObject([
      { tool_use_id: "t1", content: expect.stringContaining("workbook") },
      { tool_use_id: "t2", is_error: true },
    ]);
  });

  it("answers reading tools for a big workbook on the server", async () => {
    const rows = Array.from({ length: 5000 }, (_, i) => [`Mijoz ${i}`, String(i), "Toshkent shahri, Chilonzor tumani"]);
    const big = { ...input, workbook: { activeSheet: "Data", sheets: [sheet("Data", rows)] } };
    const { client, requests } = fakeClient([
      { stop_reason: "tool_use", content: [toolUse("r1", "read_range", { range: "Data!A4000:B4001" })] },
      { content: [text("Körib çiqdim.")] },
    ]);
    const out = await new ClaudeAi("key", "m", client).chat(big);
    expect(out.actions).toEqual([]);
    expect(requests[0]?.tools?.map((t) => (t as { name: string }).name)).toContain("read_range");
    expect(requests[1]?.messages.at(-1)?.content).toMatchObject([{ content: "4000: A=Mijoz 3999 | B=3999\n4001: A=Mijoz 4000 | B=4000" }]);
  });
});
