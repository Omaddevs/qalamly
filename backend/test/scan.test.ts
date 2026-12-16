import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { scanCost } from "../src/me/quota.js";
import { makeApp, register, type TestApp } from "./helpers.js";

describe("POST /ai/scan/stream", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  beforeEach(async () => {
    t = await makeApp();
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
  });
  afterEach(() => t.app.close());
  const png = Buffer.from("png").toString("base64");
  const scan = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/ai/scan/stream", headers, payload });

  it("streams the document made from the pictures", async () => {
    t.ai.reply = "# Ariza\n\nMatn";
    const res = await scan({ files: [{ kind: "image", name: "a.png", mediaType: "image/png", data: png }] });
    expect(res.statusCode).toBe(200);
    expect(res.body).toContain("event: done");
    expect(res.body).toContain(JSON.stringify({ text: "# Ariza\n\nMatn", truncated: false }));
    expect(t.ai.calls[0]).toMatchObject({ kind: "scan", input: { files: [{ kind: "image", name: "a.png" }] } });
  });

  it("needs sign-in and takes only images and PDFs", async () => {
    expect((await scan({ files: [{ kind: "image", name: "a.png", mediaType: "image/png", data: png }] }, {})).statusCode).toBe(401);
    expect((await scan({ files: [{ kind: "text", name: "a.txt", text: "x" }] })).statusCode).toBe(400);
    expect((await scan({ files: [] })).statusCode).toBe(400);
    expect(t.ai.calls).toHaveLength(0);
  });

  it("costs 2 units plus one per picture", () => {
    expect(scanCost([{ kind: "image", data: "x" }, { kind: "image", data: "x" }])).toBe(4);
    expect(scanCost([{ kind: "pdf", data: "x".repeat(1_500_000) }])).toBe(4);
  });
});
