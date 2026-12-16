import { describe, expect, it } from "vitest";
import { checkParagraphs } from "./spellApi";

describe("checkParagraphs", () => {
  it("sends only paragraphs with letters and gives back document paragraph numbers", async () => {
    const sent: string[][] = [];
    const fetchImpl = (async (_url: string, init: RequestInit) => {
      const { paragraphs } = JSON.parse(String(init.body)) as { paragraphs: string[] };
      sent.push(paragraphs);
      return new Response(JSON.stringify({
        issues: [{ paragraph: 1, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "", count: 1 }, { paragraph: 9, find: "x", replace: "y" }],
      }), { status: 200 });
    }) as unknown as typeof fetch;
    const got: unknown[] = [];
    await checkParagraphs(["Salom", "", "123", "Men oqidim"], { lang: "uz", onBatch: (i, done, total) => got.push({ i, done, total }) }, fetchImpl);
    expect(sent).toEqual([["Salom", "Men oqidim"]]);
    expect(got).toEqual([{ i: [{ paragraph: 3, find: "oqidim", replace: "oʻqidim", kind: "spelling", note: "", count: 1 }], done: 1, total: 1 }]);
  });
});
