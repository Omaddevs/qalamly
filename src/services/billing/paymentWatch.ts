// Tells the pane when the team decided on a payment: approved (the subscription is on) or
// rejected. Every /billing answer goes through notePayments; a payment this device saw waiting
// that is now decided (or one decided in the last two days that it never saw) is announced once.
// What was announced is kept in localStorage, so a reload does not announce it again.

import type { Payment } from "./billingApi";

const KEY = "qalamly.payments.seen";
const FRESH_MS = 48 * 3600_000;

type Seen = Record<string, Payment["status"]>;

function load(): Seen {
  try {
    const v = JSON.parse(localStorage.getItem(KEY) ?? "{}") as unknown;
    return v && typeof v === "object" ? (v as Seen) : {};
  } catch {
    return {};
  }
}

function save(seen: Seen): void {
  try {
    localStorage.setItem(KEY, JSON.stringify(seen));
  } catch {
    // storage off in this host: announcements may repeat after a reload
  }
}

let latest: Payment | null = null;
// Plain callbacks, not a window event: Internet Explorer 11 (Office 2016/2019) has no Event constructor.
let listeners: Array<() => void> = [];

/** Compare the latest payments with what this device saw; announce the newly decided ones. */
export function notePayments(payments: Payment[]): void {
  const seen = load();
  const now = Date.now();
  const decided: Payment[] = [];
  for (const p of payments) {
    const before = seen[p.id];
    if (p.status !== "pending" && before !== p.status) {
      const fresh = p.reviewedAt ? now - Date.parse(p.reviewedAt) < FRESH_MS : false;
      if (before === "pending" || (before === undefined && fresh)) decided.push(p);
    }
    seen[p.id] = p.status;
  }
  save(seen);
  // The newest decision is the one shown.
  const last = decided.sort((a, b) => Date.parse(b.reviewedAt ?? "") - Date.parse(a.reviewedAt ?? ""))[0];
  if (last) {
    latest = last;
    listeners.slice().forEach((cb) => cb());
  }
}

/** The decision waiting to be shown, cleared once taken. */
export function takeDecision(): Payment | null {
  const p = latest;
  latest = null;
  return p;
}

export function onPaymentDecided(cb: () => void): () => void {
  listeners.push(cb);
  return () => {
    listeners = listeners.filter((x) => x !== cb);
  };
}
