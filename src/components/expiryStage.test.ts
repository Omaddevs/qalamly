import { describe, expect, it } from "vitest";
import { expiryStage } from "../services/billing/expiry";

const DAY = 24 * 3600_000;
const at = (ms: number, now: number) => new Date(now + ms).toISOString();

describe("expiryStage", () => {
  const now = Date.parse("2026-12-17T10:00:00Z");
  it("shows nothing far from the end", () => {
    expect(expiryStage(at(10 * DAY, now), now)).toBeNull();
    expect(expiryStage(at(3 * DAY + 60_000, now), now)).toBeNull();
    expect(expiryStage(at(-3 * DAY - 60_000, now), now)).toBeNull();
    expect(expiryStage("bad", now)).toBeNull();
  });
  it("warns 3 days before, on the last day and just after", () => {
    expect(expiryStage(at(2.5 * DAY, now), now)).toBe("soon");
    expect(expiryStage(at(DAY - 1, now), now)).toBe("last");
    expect(expiryStage(at(-DAY, now), now)).toBe("ended");
  });
});
