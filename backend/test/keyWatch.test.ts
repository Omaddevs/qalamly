import { describe, expect, it, vi } from "vitest";
import { AiKeyWatch, KEY_ALARM_TEXT } from "../src/ai/keyWatch.js";

describe("AiKeyWatch", () => {
  it("tells the team once, reminds after three hours, and says when the key works again", () => {
    let now = 1_000;
    const notify = vi.fn();
    const w = new AiKeyWatch(notify, () => now);
    w.rejected();
    w.rejected();
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify).toHaveBeenLastCalledWith(KEY_ALARM_TEXT);
    expect(w.refused).toBe(true);
    now += 3 * 3600_000;
    w.rejected();
    expect(notify).toHaveBeenCalledTimes(2);
    w.accepted();
    expect(w.refused).toBe(false);
    expect(notify).toHaveBeenCalledTimes(3);
    w.accepted();
    expect(notify).toHaveBeenCalledTimes(3);
  });

  it("checks the key: only 401/403 count as refused", async () => {
    const w = new AiKeyWatch(vi.fn());
    const res = (status: number) => vi.fn(async () => new Response("{}", { status })) as unknown as typeof fetch;
    await expect(w.check("k", res(401))).resolves.toBe("refused");
    await expect(w.check("k", res(200))).resolves.toBe("ok");
    await expect(w.check("k", res(500))).resolves.toBe("unknown");
    const broken = vi.fn(async () => { throw new TypeError("fetch failed"); }) as unknown as typeof fetch;
    await expect(w.check("k", broken)).resolves.toBe("unknown");
    expect(w.refused).toBe(false);
  });
});
