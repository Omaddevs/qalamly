import { describe, expect, it } from "vitest";
import { payTail, tailSecret } from "../src/billing/payments.js";
import { loadConfig } from "../src/config.js";

const JWT = "j".repeat(40);
const TAIL = "t".repeat(40);
const base = { NODE_ENV: "test", JWT_SECRET: JWT, DATABASE_PATH: ":memory:" };

describe("payment tail secret", () => {
  it("uses PAY_TAIL_SECRET, else JWT_SECRET (an empty value counts as unset)", () => {
    expect(tailSecret(loadConfig({ ...base, PAY_TAIL_SECRET: TAIL }))).toBe(TAIL);
    expect(tailSecret(loadConfig(base))).toBe(JWT);
    expect(tailSecret(loadConfig({ ...base, PAY_TAIL_SECRET: "" }))).toBe(JWT);
    expect(() => loadConfig({ ...base, PAY_TAIL_SECRET: "short" })).toThrow(/PAY_TAIL_SECRET/);
  });

  it("set to JWT_SECRET's value, it keeps every tail; rotating JWT_SECRET then changes none", () => {
    const ids = ["usr_a", "usr_b", "usr_c"];
    const before = ids.map((id) => payTail(id, tailSecret(loadConfig(base))));
    const after = ids.map((id) => payTail(id, tailSecret(loadConfig({ ...base, JWT_SECRET: "n".repeat(40), PAY_TAIL_SECRET: JWT }))));
    expect(after).toEqual(before);
  });
});
