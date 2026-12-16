import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { keepIssues, wholeWordPlaces } from "../src/ai/spellcheck.js";
import { spellcheckCost } from "../src/me/quota.js";
import { makeApp, register, type TestApp } from "./helpers.js";

describe("keepIssues", () => {
  const ps = ["Men kitob oqidim, kitob yaxshi.", "Toshkentda yashayman"];

  it("keeps a mistake that is there as whole words, with how often it occurs", () => {
    expect(keepIssues(ps, [{ paragraph: 0, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "oʻ harfi" }]))
      .toEqual([{ paragraph: 0, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "oʻ harfi", count: 1 }]);
    expect(keepIssues(ps, [{ paragraph: 0, find: "kitob", replace: "kitobni", kind: "grammar", note: "" }])[0]?.count).toBe(2);
  });

  it("drops text that is not there, part of a longer word, unchanged, out of range or repeated", () => {
    expect(keepIssues(ps, [
      { paragraph: 0, find: "kitab", replace: "kitob", kind: "spelling", note: "" },
      { paragraph: 1, find: "Toshkent", replace: "Toshkent", kind: "spelling", note: "" },
      { paragraph: 1, find: "yasha", replace: "yashа", kind: "spelling", note: "" },
      { paragraph: 5, find: "Men", replace: "Biz", kind: "spelling", note: "" },
      { paragraph: 0, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "" },
      { paragraph: 0, find: "oqidim", replace: "o'qidim", kind: "spelling", note: "" },
    ])).toHaveLength(1);
  });

  it("treats apostrophes as part of a word", () => {
    expect(wholeWordPlaces("oʻqidim", "qidim")).toBeNull();
    expect(wholeWordPlaces("bir, ikki", "bir,")).toEqual([0]);
  });
});

describe("POST /ai/spellcheck", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  beforeEach(async () => {
    t = await makeApp();
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
  });
  afterEach(() => t.app.close());
  const check = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/ai/spellcheck", headers, payload });

  it("returns the checked mistakes", async () => {
    t.ai.spellIssues = [
      { paragraph: 1, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "oʻ" },
      { paragraph: 1, find: "yoq", replace: "yoʻq", kind: "spelling", note: "" },
    ];
    const res = await check({ paragraphs: ["", "Men oqidim"] });
    expect(res.statusCode).toBe(200);
    expect(res.json()).toEqual({ issues: [{ paragraph: 1, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "oʻ", count: 1 }] });
  });

  it("needs sign-in, skips the AI when there is nothing to read, and caps the size", async () => {
    expect((await check({ paragraphs: ["Salom"] }, {})).statusCode).toBe(401);
    const empty = await check({ paragraphs: ["", "12 345"] });
    expect(empty.json()).toEqual({ issues: [] });
    expect(t.ai.calls).toHaveLength(0);
    expect((await check({ paragraphs: ["a".repeat(8_001)] })).statusCode).toBe(400);
  });

  it("costs a unit per started 4000 characters", () => {
    expect(spellcheckCost(["abc"])).toBe(1);
    expect(spellcheckCost(["a".repeat(8_000)])).toBe(2);
  });
});
