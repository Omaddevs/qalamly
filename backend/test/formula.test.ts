import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, register, type TestApp } from "./helpers.js";

describe("POST /ai/formula", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  beforeEach(async () => {
    t = await makeApp();
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
  });
  afterEach(() => t.app.close());
  const post = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/ai/formula", headers, payload });

  it("writes a formula from a description", async () => {
    t.ai.reply = "B ustunini qoʻshadi.";
    const res = await post({ mode: "write", request: "B ustunini qoʻsh", cell: "Sheet1!B11", context: "1: A=Nom | B=Summa", lang: "uz" });
    expect(res.statusCode).toBe(200);
    expect(res.json()).toEqual({ formula: "=SUM(B2:B10)", explanation: "B ustunini qoʻshadi." });
    expect(t.ai.calls[0]).toMatchObject({ kind: "formula", input: { mode: "write", cell: "Sheet1!B11" } });
  });

  it("explains a formula", async () => {
    t.ai.formulaReply = "";
    const res = await post({ mode: "explain", formula: "=VLOOKUP(A2,D:E,2,0)", lang: "ru" });
    expect(res.statusCode).toBe(200);
    expect(res.json().formula).toBe("");
  });

  it("needs sign-in and the right fields", async () => {
    expect((await post({ mode: "write", request: "x", lang: "uz" }, {})).statusCode).toBe(401);
    expect((await post({ mode: "write", lang: "uz" })).statusCode).toBe(400);
    expect((await post({ mode: "explain", request: "x", lang: "uz" })).statusCode).toBe(400);
    expect((await post({ mode: "write", request: "x", lang: "uz", context: "a".repeat(30_001) })).statusCode).toBe(400);
    expect(t.ai.calls).toHaveLength(0);
  });
});
