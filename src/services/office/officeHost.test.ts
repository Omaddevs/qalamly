import { describe, expect, it } from "vitest";
import { highestContiguousVersion, initOffice, WORD_API_VERSIONS } from "./officeHost";

describe("highestContiguousVersion", () => {
  it("returns the highest version with no gaps below it", () => {
    const supported = new Set(["1.1", "1.2", "1.3", "1.5"]);
    expect(highestContiguousVersion(WORD_API_VERSIONS, (v) => supported.has(v))).toBe("1.3");
  });
  it("returns null when nothing is supported", () => {
    expect(highestContiguousVersion(WORD_API_VERSIONS, () => false)).toBeNull();
  });
  it("returns the last version when everything is supported", () => {
    expect(highestContiguousVersion(WORD_API_VERSIONS, () => true)).toBe("1.9");
  });
});

describe("initOffice", () => {
  it("reports inOffice=false when Office.js is not loaded", async () => {
    await expect(initOffice()).resolves.toMatchObject({ inOffice: false, host: null });
  });
});
