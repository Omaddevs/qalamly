import type Anthropic from "@anthropic-ai/sdk";
import { describe, expect, it } from "vitest";
import { ClaudeAi } from "../src/ai/service.js";
import { parseToolCall, WORD_TOOLS, WordAction } from "../src/ai/wordTools.js";

type Msg = Partial<Anthropic.Beta.BetaMessage> & { content: Anthropic.Beta.BetaContentBlock[] };

/** A client whose stream() answers with the given messages, one per call, and records each request. */
function fakeClient(replies: Msg[]) {
  const requests: Anthropic.Beta.MessageCreateParams[] = [];
  const client = {
    beta: {
      messages: {
        stream(params: Anthropic.Beta.MessageCreateParams) {
          // A copy: the service keeps appending to the same messages array.
          requests.push({ ...params, messages: [...params.messages] });
          const reply = replies.shift();
          if (!reply) throw new Error("no more replies");
          const handlers: ((t: string) => void)[] = [];
          return {
            on(_event: "text", fn: (t: string) => void) {
              handlers.push(fn);
            },
            async finalMessage() {
              for (const b of reply.content) if (b.type === "text") handlers.forEach((h) => h(b.text));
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

describe("word tools", () => {
  it("every tool has a matching action schema", () => {
    const names = WORD_TOOLS.map((t) => t.name).sort();
    const actionNames = WordAction.options.map((o) => o.shape.tool.value).sort();
    expect(names).toEqual(actionNames);
  });

  it("accepts good calls and explains bad ones", () => {
    expect(parseToolCall("replace_text", { find: "eski", replace: "yangi" })).toEqual({
      ok: true, action: { tool: "replace_text", find: "eski", replace: "yangi" },
    });
    const bad = parseToolCall("format_text", { target: { type: "paragraphs", from: 5, to: 2 }, font: { bold: true } });
    expect(bad.ok).toBe(false);
    expect(parseToolCall("format_text", { target: { type: "document" } }).ok).toBe(false);
    expect(parseToolCall("format_text", { target: { type: "document" }, font: { color: "red" } }).ok).toBe(false);
    expect(parseToolCall("delete_everything", {}).ok).toBe(false);
  });

  it("checks table actions", () => {
    expect(parseToolCall("edit_table_cells", { table: 1, cells: [{ row: 2, column: 3, text: "5" }] }).ok).toBe(true);
    expect(parseToolCall("edit_table_cells", { table: 1, cells: [{ row: 2, column: 3 }] }).ok).toBe(false);
    expect(parseToolCall("edit_table_cells", { table: 0, cells: [{ row: 1, column: 1, bold: true }] }).ok).toBe(false);
    expect(parseToolCall("edit_table_rows", { table: 2, action: "insert", row: 1, values: [["a", "b"]] }).ok).toBe(true);
    expect(parseToolCall("merge_table_cells", { table: 1, from_row: 2, from_column: 1, to_row: 1, to_column: 2 }).ok).toBe(false);
    expect(parseToolCall("format_tables", { which: "table" }).ok).toBe(false);
    expect(parseToolCall("format_tables", { which: "table", table: 3, style: "TableGrid" }).ok).toBe(true);
  });
});

describe("chat in Word", () => {
  const input = { messages: [{ role: "user" as const, text: "Sarlavhalarni qalin qil" }], document: "[0] H1: Kirish", word: true };

  it("queues tool calls, tells Claude, and returns its final answer with the actions", async () => {
    const { client, requests } = fakeClient([
      { stop_reason: "tool_use", content: [toolUse("t1", "format_text", { target: { type: "style", style: "Heading1" }, font: { bold: true } })] },
      { content: [text("Sarlavhalarni qalin qilaman.")] },
    ]);
    const ai = new ClaudeAi("key", "claude-opus-5-5", client);
    const deltas: string[] = [];
    const out = await ai.chat(input, { onText: (d) => deltas.push(d) });

    expect(out.text).toBe("Sarlavhalarni qalin qilaman.");
    expect(deltas.join("")).toBe(out.text);
    expect(out.actions).toEqual([{ tool: "format_text", target: { type: "style", style: "Heading1" }, font: { bold: true } }]);
    expect(out.usage).toEqual({ input: 200, output: 40 });

    expect(requests[0]?.tools?.length).toBe(WORD_TOOLS.length);
    expect(requests[0]?.messages[0]?.content).toContain("<document>\n[0] H1: Kirish\n</document>");
    const second = requests[1]?.messages ?? [];
    expect(second).toHaveLength(3);
    expect(second[1]?.role).toBe("assistant");
    expect(second[2]?.content).toMatchObject([{ type: "tool_result", tool_use_id: "t1" }]);
  });

  it("sends invalid calls back as errors and does not queue them", async () => {
    const { client, requests } = fakeClient([
      { stop_reason: "tool_use", content: [toolUse("t1", "page_setup", {})] },
      { content: [text("Bajarib bölmadi.")] },
    ]);
    const out = await new ClaudeAi("key", "m", client).chat(input);
    expect(out.actions).toEqual([]);
    expect(requests[1]?.messages[2]?.content).toMatchObject([{ type: "tool_result", is_error: true }]);
  });

  it("stops after the last round even if Claude keeps calling tools", async () => {
    const call = { stop_reason: "tool_use" as const, content: [toolUse("t", "track_changes", { on: true })] };
    const { client, requests } = fakeClient(Array.from({ length: 10 }, () => ({ ...call })));
    const out = await new ClaudeAi("key", "m", client).chat(input);
    expect(requests).toHaveLength(9);
    expect(out.actions).toHaveLength(8);
  });

  it("shows a long document condensed and answers reading tools on the server", async () => {
    const lines = Array.from({ length: 3000 }, (_, i) => i % 500 === 0 ? `[${i}] H1: Bob ${i / 500 + 1}` : `[${i}] ${"matn ".repeat(10)}${i}`);
    lines[2400] = "[2400] Shartnoma muddati 2025-yil";
    const long = { ...input, document: ["Body text: Times New Roman · 14pt", ...lines].join("\n") };
    const { client, requests } = fakeClient([
      { stop_reason: "tool_use", content: [toolUse("r1", "find_in_document", { text: "shartnoma MUDDATI" })] },
      { stop_reason: "tool_use", content: [toolUse("r2", "read_document", { from: 2399, to: 2401 })] },
      { stop_reason: "tool_use", content: [toolUse("t1", "replace_text", { find: "2025-yil", replace: "2026-yil" })] },
      { content: [text("Muddatni yangilayman.")] },
    ]);
    const out = await new ClaudeAi("key", "m", client).chat(long);

    const first = String(requests[0]?.messages[0]?.content);
    expect(first.length).toBeLessThan(85_000);
    expect(first).toContain("Long document: 3000 paragraphs");
    expect(first).toContain("[2000] H1: Bob 5");
    expect(first).not.toContain("[2400]");
    expect(requests[0]?.tools?.map((t) => t.name)).toContain("read_document");
    expect(requests[1]?.messages.at(-1)?.content).toMatchObject([{ type: "tool_result", content: "[2400] Shartnoma muddati 2025-yil" }]);
    const read = (requests[2]?.messages.at(-1)?.content as { content: string }[])[0]?.content ?? "";
    expect(read.split("\n").map((l) => l.slice(0, 7))).toEqual(["[2399] ", "[2400] ", "[2401] "]);
    expect(out.actions).toEqual([{ tool: "replace_text", find: "2025-yil", replace: "2026-yil" }]);
  });

  it("a short document goes whole, without reading tools", async () => {
    const { client, requests } = fakeClient([{ content: [text("Javob")] }]);
    await new ClaudeAi("key", "m", client).chat(input);
    expect(requests[0]?.tools?.map((t) => t.name)).not.toContain("read_document");
  });

  it("outside Word sends no tools", async () => {
    const { client, requests } = fakeClient([{ content: [text("Javob")] }]);
    const out = await new ClaudeAi("key", "m", client).chat({ messages: input.messages, selection: "tanlangan" });
    expect(out).toMatchObject({ text: "Javob", actions: [] });
    expect(requests[0]?.tools).toBeUndefined();
    expect(requests[0]?.messages[0]?.content).toContain("<selection>\ntanlangan\n</selection>");
  });
});
