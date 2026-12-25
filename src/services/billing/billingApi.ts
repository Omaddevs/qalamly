// Subscriptions and payments (backend/src/billing/payments.ts). Each app (Word, Excel) is paid
// for separately, by card transfer: the buyer sends the receipt, the team checks it and the
// app's month and AI units are added.

import { ApiClient, ApiError } from "../api/client";
import { authService, getAccessToken, type AuthUser } from "../auth/authService";

export type Product = "word" | "excel" | "powerpoint";

/** The three plans each app is sold at. */
export type Tier = "basic" | "standard" | "pro";

export interface TierPlan {
  id: Tier;
  /** Söm a month. */
  price: number;
  monthlyUnits: number;
  /** What a month, three months and a year cost (periods.ts reads them). */
  periods?: PeriodPlan[];
}

export interface PeriodPlan {
  months: number;
  days: number;
  /** For the whole period. */
  price: number;
  /** All of them, given at once. */
  units: number;
  /** % cheaper than paying monthly. */
  save: number;
}

export interface ProductPlan {
  id: Product;
  label: string;
  /** Cheapest first. */
  tiers: TierPlan[];
  freeWeekly: number;
  periodDays: number;
}

export interface PayCard {
  id: "humo" | "uzcard" | "visa";
  number: string;
  holder: string;
}

export interface Subscription {
  product: Product;
  active: boolean;
  startedAt: string;
  expiresAt: string;
  unitsLeft: number;
}

export interface ProductQuota {
  /** The free units of this week (they start again on Monday, `resetsAt`). */
  free: { used: number; limit: number; remaining: number; resetsAt?: string };
  subscription: Subscription | null;
  available: number;
}

export type PaymentStatus = "pending" | "approved" | "rejected";

export interface Payment {
  id: string;
  product: Product;
  tier: Tier;
  amount: number;
  payAmount: number;
  units: number;
  days: number;
  method: string;
  status: PaymentStatus;
  reason: string | null;
  createdAt: string;
  reviewedAt: string | null;
}

export interface Billing {
  products: ProductPlan[];
  cards: PayCard[];
  /** The buyer's own last söm, added to the price. */
  tail: number;
  receiptMaxMb: number;
  usage: { resetsAt: string; products: Record<Product, ProductQuota> };
  payments: Payment[];
}

const client = new ApiClient();

/** A request with the access token; an expired one is refreshed once and the request retried. */
async function authed<T>(path: string, lang: string, init: { method?: "GET" | "POST"; body?: unknown; timeoutMs?: number } = {}): Promise<T> {
  const send = () => client.request<T>(path, { ...init, accessToken: getAccessToken() ?? undefined, lang });
  try {
    return await send();
  } catch (err) {
    if (!(err instanceof ApiError && err.status === 401)) throw err;
    if (!(await authService.restore(lang))) throw err;
    return send();
  }
}

export const getBilling = (lang: string) => authed<Billing>("billing", lang);

/** The signed-in account again (its plan changes when a payment is approved). */
export const getMe = (lang: string) => authed<{ user: AuthUser }>("me", lang);

export function sendPayment(
  req: { product: Product; tier: Tier; months: number; method: PayCard["id"]; receipt: string; note?: string },
  lang: string,
): Promise<{ payment: Payment; checking?: boolean }> {
  return authed("billing/payments", lang, {
    method: "POST",
    body: { product: req.product, tier: req.tier, months: req.months, method: req.method, receipt: { data: req.receipt }, ...(req.note ? { note: req.note } : {}) },
    timeoutMs: 60_000,
  });
}

/** A file's bytes as base64 (no data: prefix). */
export function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onerror = () => reject(r.error ?? new Error("read failed"));
    r.onload = () => resolve(String(r.result).replace(/^data:[^,]*,/, ""));
    r.readAsDataURL(file);
  });
}

/** 49000 → "49 000". */
export const formatSom = (n: number) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ");

/** 9860123456789012 → "9860 1234 5678 9012". */
export const formatCard = (n: string) => n.replace(/(\d{4})(?=\d)/g, "$1 ");
