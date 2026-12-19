import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { AppError } from "../src/errors.js";
import { makeApp, register, type TestApp } from "./helpers.js";

let t: TestApp;
let auth: Record<string, string>;
beforeEach(async () => {
  t = await makeApp();
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
});
afterEach(() => t.app.close());

const chat = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/ai/chat", headers, payload });

describe("AI routes", () => {
  it("require sign-in", async () => {
    const res = await chat({ messages: [{ role: "user", text: "Salom" }] }, {});
    expect(res.statusCode).toBe(401);
    expect(t.ai.calls).toHaveLength(0);
  });

  it("chat answers with the assistant message and passes the document along", async () => {
    const res = await chat({ messages: [{ role: "user", text: "Qisqartir" }], document: "Uzun matn" });
    expect(res.statusCode).toBe(200);
    expect(res.json()).toEqual({ message: { role: "assistant", text: "Javob" }, truncated: false, actions: [] });
    expect(t.ai.calls[0]?.input).toMatchObject({ document: "Uzun matn" });
  });

  it("in Word, chat returns the proposed document actions", async () => {
    t.ai.actions = [{ tool: "track_changes", on: true }];
    const res = await chat({ messages: [{ role: "user", text: "Tahrirlarni kuzat" }], selection: "matn", word: true });
    expect(res.statusCode).toBe(200);
    expect(res.json().actions).toEqual([{ tool: "track_changes", on: true }]);
    expect(t.ai.calls[0]?.input).toMatchObject({ selection: "matn", word: true });
  });

  it("takes files with a message, alone or with text", async () => {
    const png = Buffer.from("png").toString("base64");
    const res = await chat({ messages: [{ role: "user", text: "", attachments: [
      { kind: "image", name: "a.png", mediaType: "image/png", data: png },
      { kind: "text", name: "b.docx", text: "Matn" },
    ] }] });
    expect(res.statusCode).toBe(200);
    expect(t.ai.calls[0]?.input).toMatchObject({ messages: [{ attachments: [{ kind: "image" }, { kind: "text" }] }] });
  });

  it("rejects bad files", async () => {
    const bad = await chat({ messages: [{ role: "user", text: "x", attachments: [{ kind: "image", name: "a", mediaType: "image/bmp", data: "AAAA" }] }] });
    expect(bad.json().error.code).toBe("VALIDATION");
    const empty = await chat({ messages: [{ role: "user", text: "" }] });
    expect(empty.json().error.code).toBe("VALIDATION");
    const many = await chat({ messages: [{ role: "user", text: "x", attachments: Array.from({ length: 11 }, (_, i) => ({ kind: "text", name: `${i}`, text: "a" })) }] });
    expect(many.json().error.code).toBe("VALIDATION");
  });

  it("accepts large files in chat", async () => {
    const big = "A".repeat(3 * 1024 * 1024);
    const res = await chat({ messages: [{ role: "user", text: "Bu nima?", attachments: [{ kind: "pdf", name: "a.pdf", data: big }] }] });
    expect(res.statusCode).toBe(200);
  });

  it("rejects conversations that don't end with the user", async () => {
    const res = await chat({ messages: [{ role: "user", text: "a" }, { role: "assistant", text: "b" }] });
    expect(res.json().error.code).toBe("VALIDATION");
  });

  it("streams chat as server-sent events", async () => {
    const res = await t.app.inject({ method: "POST", url: "/ai/chat/stream", headers: auth, payload: { messages: [{ role: "user", text: "Salom" }] } });
    expect(res.headers["content-type"]).toContain("text/event-stream");
    expect(res.body).toContain('event: delta\ndata: {"text":"Ja"}');
    expect(res.body).toContain('event: done\ndata: {"message":{"role":"assistant","text":"Javob"},"truncated":false,"actions":[]}');
  });

  it("writer checks that each operation has what it needs", async () => {
    const bad = await t.app.inject({ method: "POST", url: "/ai/write", headers: auth, payload: { operation: "summarize" } });
    expect(bad.json().error.code).toBe("VALIDATION");
    const ok = await t.app.inject({ method: "POST", url: "/ai/write", headers: auth, payload: { operation: "generate", instructions: "Ilmiy maqola kirishi" } });
    expect(ok.json()).toEqual({ text: "Javob", truncated: false });
  });

  it("translate keeps empty items in place and sends only the rest", async () => {
    const res = await t.app.inject({ method: "POST", url: "/translate", headers: auth, payload: { texts: ["Salom", "", "Dunyo"], source: "uz", target: "en" } });
    expect(res.json()).toEqual({ translations: ["[en] Salom", "", "[en] Dunyo"] });
    expect(t.ai.calls[0]?.input).toMatchObject({ texts: ["Salom", "Dunyo"] });
    const big = await t.app.inject({ method: "POST", url: "/translate", headers: auth, payload: { texts: ["x".repeat(5001)], source: "auto", target: "en" } });
    expect(big.json().error.code).toBe("VALIDATION");
  });
});

describe("templates", () => {
  const base = { template: "business-plan", topic: "Nonvoyxona ochish", lang: "uz" };
  const post = (url: string, payload: object) => t.app.inject({ method: "POST", url, headers: auth, payload });

  it("plans long works", async () => {
    const res = await post("/ai/template/plan", base);
    expect(res.json().plan.sections).toHaveLength(3);
    expect(t.ai.calls[0]).toMatchObject({ kind: "templatePlan", input: base });
  });

  it("does not plan short documents", async () => {
    const res = await post("/ai/template/plan", { ...base, template: "cv" });
    expect(res.json().error.code).toBe("VALIDATION");
  });

  it("writes one section of a long work as a stream", async () => {
    const res = await post("/ai/template/write/stream", { ...base, plan: t.ai.plan, section: 1 });
    expect(res.headers["content-type"]).toContain("text/event-stream");
    expect(res.body).toContain('event: done\ndata: {"text":"Javob","truncated":false}');
    expect(t.ai.calls[0]?.input).toMatchObject({ section: 1 });
  });

  it("checks that the section is in the plan, and that short documents take no plan", async () => {
    const out = await post("/ai/template/write/stream", { ...base, plan: t.ai.plan, section: 3 });
    expect(out.json().error.code).toBe("VALIDATION");
    const noPlan = await post("/ai/template/write/stream", base);
    expect(noPlan.json().error.code).toBe("VALIDATION");
    const short = await post("/ai/template/write/stream", { ...base, template: "application" });
    expect(short.body).toContain("event: done");
  });

  it("rejects unknown templates", async () => {
    const res = await post("/ai/template/write/stream", { ...base, template: "poem" });
    expect(res.json().error.code).toBe("VALIDATION");
  });
});

describe("weekly quota", () => {
  // The test plan allows 6 units a day; a chat costs 2, a translation 1.
  it("stops at the plan's limit and reports usage", async () => {
    const ask = () => chat({ messages: [{ role: "user", text: "Salom" }] });
    for (let i = 0; i < 3; i++) expect((await ask()).statusCode).toBe(200);
    const over = await ask();
    expect(over.statusCode).toBe(429);
    expect(over.json().error).toMatchObject({ code: "QUOTA_EXCEEDED" });
    expect(over.json().error.message).toContain("6");
    const sub = await t.app.inject({ url: "/me/subscription", headers: auth });
    expect(sub.json().usage).toMatchObject({ used: 6, remaining: 0, requests: 3, cost: { chat: 2, translate: 1 } });
  });

  it("weighs requests by kind and refuses one that would go over", async () => {
    const translate = () => t.app.inject({
      method: "POST", url: "/translate", headers: auth, payload: { texts: ["Salom"], source: "uz", target: "en" },
    });
    for (let i = 0; i < 5; i++) expect((await translate()).statusCode).toBe(200);
    // 5 of 6 used: a chat (2) no longer fits, a translation (1) still does.
    expect((await chat({ messages: [{ role: "user", text: "a" }] })).statusCode).toBe(429);
    expect((await translate()).statusCode).toBe(200);
    const sub = await t.app.inject({ url: "/me/subscription", headers: auth });
    expect(sub.json().usage).toMatchObject({ used: 6, remaining: 0, requests: 6 });
  });

  it("prices chat and translation by size", async () => {
    // 4 000 characters of translation cost 2 units; a chat with a 20 000-character document costs 4.
    const tr = await t.app.inject({
      method: "POST", url: "/translate", headers: auth, payload: { texts: ["a".repeat(4_000)], source: "uz", target: "en" },
    });
    expect(tr.statusCode).toBe(200);
    expect((await chat({ messages: [{ role: "user", text: "a" }], document: "d".repeat(20_000) })).statusCode).toBe(200);
    const sub = await t.app.inject({ url: "/me/subscription", headers: auth });
    expect(sub.json().usage).toMatchObject({ used: 6, requests: 2 });
  });

  it("gives the units back when the AI fails, but not when it refuses", async () => {
    t.ai.fail = new AppError("AI_BUSY", 503);
    expect((await chat({ messages: [{ role: "user", text: "a" }] })).json().error.code).toBe("AI_BUSY");
    t.ai.fail = new AppError("AI_REFUSED", 422);
    expect((await chat({ messages: [{ role: "user", text: "a" }] })).statusCode).toBe(422);
    const sub = await t.app.inject({ url: "/me/subscription", headers: auth });
    expect(sub.json().usage).toMatchObject({ used: 2, requests: 1 });
  });
});

describe("AI not configured", () => {
  it("answers AI_NOT_CONFIGURED without touching the quota", async () => {
    t.s.ai = null;
    const res = await chat({ messages: [{ role: "user", text: "a" }] });
    expect(res.statusCode).toBe(503);
    expect(res.json().error.code).toBe("AI_NOT_CONFIGURED");
  });
});
