import { describe, expect, it } from "vitest";
import { batchItems, translateTexts, writeText } from "./textApi";

describe("batchItems", () => {
  it("splits by count and by characters", () => {
    expect(batchItems(["aa", "bb", "cc"], (s) => s.length, 2, 100)).toEqual([["aa", "bb"], ["cc"]]);
    expect(batchItems(["aaa", "bbb", "c"], (s) => s.length, 10, 4)).toEqual([["aaa"], ["bbb", "c"]]);
    expect(batchItems([], (s: string) => s.length)).toEqual([]);
  });
});

describe("text API", () => {
  const ok = (body: unknown) => (async () => new Response(JSON.stringify(body), { status: 200 })) as unknown as typeof fetch;

  it("checks translation answers line up with the input", async () => {
    await expect(translateTexts({ texts: ["a", "b"], source: "auto", target: "en", lang: "uz" }, ok({ translations: ["x"] }))).rejects.toMatchObject({ code: "AI_BAD_OUTPUT" });
    expect(await translateTexts({ texts: ["a"], source: "auto", target: "en", lang: "uz" }, ok({ translations: ["x"] }))).toEqual(["x"]);
  });

  it("returns written text", async () => {
    expect(await writeText({ operation: "generate", instructions: "Mavzu", lang: "uz" }, ok({ text: "Matn", truncated: false }))).toEqual({ text: "Matn", truncated: false });
  });
});
