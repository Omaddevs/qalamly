import { describe, expect, it } from "vitest";
import { chatCost, SIZE, translateCost } from "../src/me/quota.js";

describe("chatCost", () => {
  it("is 2 for a short conversation", () => {
    expect(chatCost({ messages: [{ role: "user", text: "Salom" } as never] })).toBe(2);
  });

  it("adds a unit for each full 10 000 characters of text, files and document", () => {
    const text = "a".repeat(8_000);
    expect(chatCost({
      messages: [{ text, attachments: [{ kind: "text", text: "b".repeat(9_000) }] }, { text }],
      document: "c".repeat(5_000),
    })).toBe(2 + 3); // 30 000 characters
  });

  it("adds a unit for each image and for each started megabyte of PDF data", () => {
    expect(chatCost({ messages: [{ text: "x", attachments: [
      { kind: "image", data: "AAAA" },
      { kind: "image", data: "AAAA" },
      { kind: "pdf", data: "A".repeat(SIZE.pdfDataChars + 1) },
    ] }] })).toBe(2 + 2 + 2);
  });

  it("never goes past the per-request cap", () => {
    expect(chatCost({ messages: [{ text: "x", attachments: [{ kind: "pdf", data: "A".repeat(30_000_000) }] }] })).toBe(SIZE.maxUnits);
  });
});

describe("translateCost", () => {
  it("is 1 for short text and 1 per started 2 000 characters", () => {
    expect(translateCost(["Salom", "Dunyo"])).toBe(1);
    expect(translateCost(["a".repeat(2_000)])).toBe(1);
    expect(translateCost(["a".repeat(1_500), "b".repeat(1_500)])).toBe(2);
    expect(translateCost(["a".repeat(5_000)])).toBe(3);
  });
});
