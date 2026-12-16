// The products sold separately: each Office app has its own monthly subscription and its own free
// daily allowance. PowerPoint joins the list when its add-in is ready.

import type { FastifyRequest } from "fastify";

export const PRODUCTS = ["word", "excel"] as const;
export type Product = (typeof PRODUCTS)[number];

export const PRODUCT_LABEL: Record<Product, string> = { word: "Word", excel: "Excel" };

/** Days one payment adds. */
export const PERIOD_DAYS = 30;

export const isProduct = (v: unknown): v is Product => typeof v === "string" && (PRODUCTS as readonly string[]).includes(v);

/** The app the add-in runs in, from its X-Qalam-App header; Word when the header is missing. */
export function productOf(req: Pick<FastifyRequest, "headers">): Product {
  const raw = String(req.headers["x-qalam-app"] ?? "").toLowerCase();
  return isProduct(raw) ? raw : "word";
}

/**
 * Prices and allowances. What the AI costs us (2026-12): Claude Opus 5.5 at $4 in / $20 out per
 * 1M tokens; measured on real requests ≈ 900 input + 2 100 output tokens a unit (thinking
 * included) ≈ $0.028 ≈ 360 söm a unit at 12 800 söm per $. A subscriber who uses the whole month
 * (150 units) costs ≈ 54 000 söm, one who uses a third ≈ 18 000; the price covers the average
 * user with a good margin. The admin changes these in Sozlamalar (settings.ts).
 */
export interface ProductPlan {
  /** Söm a month. */
  price: number;
  /** AI units one payment adds for the month. */
  monthlyUnits: number;
  /** AI units a day without a subscription. */
  freeDaily: number;
}

export const DEFAULT_PLAN: Record<Product, Omit<ProductPlan, "freeDaily">> = {
  word: { price: 49_000, monthlyUnits: 150 },
  excel: { price: 49_000, monthlyUnits: 150 },
};
