import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { compareCost } from "../src/me/quota.js";
import { makeApp, register, type TestApp } from "./helpers.js";

describe("POST /ai/compare/stream", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  beforeEach(async () => {
    t = await makeApp();
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
  });
  afterEach(() => t.app.close());
  const compare = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/ai/compare/stream", headers, payload });
  const a = { kind: "text", name: "A", text: "Narxi 100 soʻm" };
  const b = { kind: "text", name: "B", text: "Narxi 200 soʻm" };

  it("streams the explanation of the differences", async () => {
    t.ai.reply = "Narx oʻzgargan.";
    const res = await compare({ a, b, lang: "uz" });
    expect(res.statusCode).toBe(200);
    expect(res.body).toContain(JSON.stringify({ text: "Narx oʻzgargan.", truncated: false }));
    expect(t.ai.calls[0]).toMatchObject({ kind: "compare", input: { a, b, lang: "uz" } });
  });

  it("needs sign-in and both versions", async () => {
    expect((await compare({ a, b, lang: "uz" }, {})).statusCode).toBe(401);
    expect((await compare({ a, lang: "uz" })).statusCode).toBe(400);
    expect(t.ai.calls).toHaveLength(0);
  });

  it("costs like chat", () => {
    expect(compareCost([{ kind: "text", text: "x" }, { kind: "text", text: "y".repeat(25_000) }])).toBe(4);
    expect(compareCost([{ kind: "image", data: "x" }, { kind: "text", text: "y" }])).toBe(3);
  });
});
