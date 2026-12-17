import { beforeEach, describe, expect, it, vi } from "vitest";
import type { Payment } from "./billingApi";
import { notePayments, onPaymentDecided, takeDecision } from "./paymentWatch";

const pay = (id: string, status: Payment["status"], reviewedAt: string | null = null): Payment => ({
  id, product: "excel", tier: "pro", amount: 199_000, payAmount: 199_123, units: 360, days: 30, method: "humo",
  status, reason: null, createdAt: new Date().toISOString(), reviewedAt,
});

// The tests run in node: a small localStorage and window for the module.
const store = new Map<string, string>();
vi.stubGlobal("localStorage", {
  getItem: (k: string) => store.get(k) ?? null,
  setItem: (k: string, v: string) => void store.set(k, v),
  clear: () => store.clear(),
});
vi.stubGlobal("window", new EventTarget());

beforeEach(() => {
  store.clear();
  takeDecision();
});

describe("payment decisions", () => {
  it("announces a payment seen waiting once it is approved, only once", () => {
    let events = 0;
    const off = onPaymentDecided(() => events++);
    notePayments([pay("a", "pending")]);
    expect(takeDecision()).toBeNull();
    notePayments([pay("a", "approved", new Date().toISOString())]);
    expect(events).toBe(1);
    expect(takeDecision()?.id).toBe("a");
    notePayments([pay("a", "approved", new Date().toISOString())]);
    expect(events).toBe(1);
    off();
  });

  it("announces a fresh decision this device never saw waiting, but not an old one", () => {
    notePayments([pay("old", "approved", new Date(Date.now() - 5 * 86_400_000).toISOString())]);
    expect(takeDecision()).toBeNull();
    notePayments([pay("new", "rejected", new Date().toISOString())]);
    expect(takeDecision()?.status).toBe("rejected");
  });
});
