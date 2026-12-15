import { describe, expect, it } from "vitest";
import { operationNeedsInput, WRITER_GROUPS, WRITER_OPERATIONS } from "./operations";

describe("writer operations", () => {
  it("groups every operation exactly once", () => {
    const grouped = WRITER_GROUPS.flatMap((g) => g.ops);
    expect([...grouped].sort()).toEqual([...WRITER_OPERATIONS].sort());
    expect(new Set(grouped).size).toBe(grouped.length);
  });
  it("only text generation works without input text", () => {
    expect(WRITER_OPERATIONS.filter((op) => !operationNeedsInput(op))).toEqual(["generate"]);
  });
});
