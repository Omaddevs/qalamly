import { describe, expect, it, vi } from "vitest";
import { AiRequestError, streamChat } from "./chatApi";
import { authService } from "../auth/authService";

vi.mock("../api/config", () => ({ getApiConfig: () => ({ ok: true, baseUrl: "https://api.test" }) }));

/** A response whose body arrives in the given chunks (split anywhere, like the network does). */
function sse(chunks: string[], status = 200) {
  const enc = new TextEncoder();
  const body = new ReadableStream<Uint8Array>({
    start(c) {
      for (const ch of chunks) c.enqueue(enc.encode(ch));
      c.close();
    },
  });
  return new Response(body, { status, headers: { "content-type": "text/event-stream" } });
}

const msgs = [{ role: "user" as const, text: "Salom" }];

describe("streamChat", () => {
  it("reads deltas split across chunks, then the final message", async () => {
    const seen: string[] = [];
    const fetchImpl = vi.fn(async () => sse([
      'event: delta\ndata: {"text":"Sa',
      'lom"}\n\nevent: delta\ndata: {"text":"!"}\n\n',
      'event: done\ndata: {"message":{"role":"assistant","text":"Salom!"},"truncated":false}\n\n',
    ]));
    const out = await streamChat({ messages: msgs, lang: "uz", onDelta: (t) => seen.push(t) }, fetchImpl as typeof fetch);
    expect(out).toEqual({ text: "Salom!", truncated: false, actions: [], excelActions: [] });
    expect(seen).toEqual(["Salom", "Salom!"]);
    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe("https://api.test/ai/chat/stream");
    expect(JSON.parse(String(init.body))).toEqual({ messages: msgs });
  });

  it("skips the server's keep-alive comments", async () => {
    const fetchImpl = vi.fn(async () => sse([
      ": open\n\n",
      ": ping\n\nevent: delta\ndata: {\"text\":\"Hi\"}\n\n: ping\n\n",
      'event: done\ndata: {"message":{"role":"assistant","text":"Hi"},"truncated":false}\n\n',
    ]));
    const out = await streamChat({ messages: msgs, lang: "uz" }, fetchImpl as typeof fetch);
    expect(out.text).toBe("Hi");
  });

  it("a connection dropped mid-answer is a network error", async () => {
    const enc = new TextEncoder();
    const body = new ReadableStream<Uint8Array>({
      start(c) {
        c.enqueue(enc.encode('event: delta\ndata: {"text":"Sa"}\n\n'));
        c.error(new TypeError("network error"));
      },
    });
    const fetchImpl = vi.fn(async () => new Response(body, { status: 200 }));
    await expect(streamChat({ messages: msgs, lang: "uz" }, fetchImpl as typeof fetch)).rejects.toMatchObject({ code: "NETWORK" });
  });

  it("in Word, sends the context and returns the proposed actions", async () => {
    const fetchImpl = vi.fn(async () => sse([
      'event: done\ndata: {"message":{"role":"assistant","text":"OK"},"truncated":false,' +
        '"actions":[{"tool":"track_changes","on":true},{"tool":"format_disk"}]}\n\n',
    ]));
    const out = await streamChat({ messages: msgs, document: "[0] H1: A", selection: "A", word: true, lang: "uz" }, fetchImpl as typeof fetch);
    expect(out.actions).toEqual([{ tool: "track_changes", on: true }]);
    const [, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(JSON.parse(String(init.body))).toEqual({ messages: msgs, document: "[0] H1: A", selection: "A", word: true });
  });

  it("in Excel, sends the workbook and returns workbook actions", async () => {
    const fetchImpl = vi.fn(async () => sse([
      'event: done\ndata: {"message":{"role":"assistant","text":"OK"},"truncated":false,' +
        '"actions":[{"tool":"write_cells","range":"A1","values":[["x"]]},{"tool":"track_changes","on":true}]}\n\n',
    ]));
    const workbook = { activeSheet: "S", sheets: [{ name: "S", visible: true, top: 0, left: 0, rows: 0, columns: 0, cells: [] }] };
    const out = await streamChat({ messages: msgs, workbook, lang: "uz" }, fetchImpl as typeof fetch);
    expect(out.excelActions).toEqual([{ tool: "write_cells", range: "A1", values: [["x"]] }]);
    expect(out.actions).toEqual([]);
    const [, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(JSON.parse(String(init.body))).toEqual({ messages: msgs, workbook });
  });

  it("turns an error event into the server's message", async () => {
    const fetchImpl = async () => sse(['event: error\ndata: {"error":{"code":"AI_BUSY","message":"Band"}}\n\n']);
    await expect(streamChat({ messages: msgs, lang: "uz" }, fetchImpl as typeof fetch))
      .rejects.toMatchObject({ code: "AI_BUSY", serverMessage: "Band" });
  });

  it("reports quota and other HTTP errors with their code", async () => {
    const fetchImpl = async () => new Response(JSON.stringify({ error: { code: "QUOTA_EXCEEDED", message: "Limit" } }), { status: 429 });
    await expect(streamChat({ messages: msgs, lang: "uz" }, fetchImpl as typeof fetch)).rejects.toMatchObject({ code: "QUOTA_EXCEEDED" });
  });

  it("refreshes an expired token once, then asks to sign in", async () => {
    const restore = vi.spyOn(authService, "restore").mockResolvedValue(null);
    const fetchImpl = vi.fn(async () => new Response("{}", { status: 401 }));
    const err = await streamChat({ messages: msgs, lang: "uz" }, fetchImpl as typeof fetch).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(AiRequestError);
    expect((err as AiRequestError).code).toBe("UNAUTHORIZED");
    expect(restore).toHaveBeenCalledOnce();
    expect(fetchImpl).toHaveBeenCalledOnce();
    restore.mockRestore();
  });

  it("calls a dropped connection a network error", async () => {
    const fetchImpl = async () => {
      throw new TypeError("Load failed");
    };
    await expect(streamChat({ messages: msgs, lang: "uz" }, fetchImpl as typeof fetch)).rejects.toMatchObject({ code: "NETWORK" });
  });
});
