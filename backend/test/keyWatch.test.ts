import { describe, expect, it, vi } from "vitest";
import { AiKeyWatch, KEY_ALARM_TEXT, type KeyState } from "../src/ai/keyWatch.js";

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

  it("remembers a refused key across a restart: says it works again, and does not re-alarm at once", async () => {
    let saved: KeyState | null = null;
    const store = { load: () => saved, save: (st: KeyState) => { saved = st; } };
    let now = 10_000;
    const before = new AiKeyWatch(vi.fn(), () => now);
    before.setStore(store);
    before.rejected();
    expect(saved).toEqual({ refused: true, alarmedAt: 10_000 });

    // Restarted with the same bad key, an hour later: no second alarm yet.
    now += 3600_000;
    const notify = vi.fn();
    const again = new AiKeyWatch(notify, () => now);
    again.setStore(store);
    again.rejected();
    expect(notify).not.toHaveBeenCalled();

    // Restarted with a new key: the team hears that the AI works again, once.
    const fresh = vi.fn();
    const after = new AiKeyWatch(fresh, () => now);
    after.setStore(store);
    const ok = vi.fn(async () => new Response("{}", { status: 200 })) as unknown as typeof fetch;
    await expect(after.check("k", ok)).resolves.toBe("ok");
    expect(fresh).toHaveBeenCalledTimes(1);
    expect(fresh.mock.calls[0]?.[0]).toContain("AI yana ishlayapti");
    expect(saved).toEqual({ refused: false, alarmedAt: 0 });

    // A normal restart with a working key says nothing.
    const quiet = vi.fn();
    const next = new AiKeyWatch(quiet, () => now);
    next.setStore(store);
    await next.check("k", ok);
    expect(quiet).not.toHaveBeenCalled();
  });
});
