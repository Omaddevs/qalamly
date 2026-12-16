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

/** The three monthly plans each app is sold at; a bigger one gives each unit a little cheaper. */
export const TIERS = ["basic", "standard", "pro"] as const;
export type Tier = (typeof TIERS)[number];

export const TIER_LABEL: Record<Tier, string> = { basic: "Boshlangʻich", standard: "Standart", pro: "Pro" };

export const isTier = (v: unknown): v is Tier => typeof v === "string" && (TIERS as readonly string[]).includes(v);

/** One plan: what a payment costs and the AI units it adds for the month. */
export interface TierPlan {
  /** Söm a month. */
  price: number;
  /** AI units one payment adds for the month. */
  monthlyUnits: number;
}

/**
 * Prices and allowances. What a unit costs us (2026-12): Claude Opus 5.5 at $4 in / $20 out per
 * 1M tokens; measured on real requests ≈ 900 input + 2 100 output tokens a unit (thinking
 * included) ≈ $0.028 ≈ 360 söm at 12 800 söm per $. With a 10% reserve (long chats, retries, the
 * dollar rate) and the bank's fee for paying Anthropic in dollars, ≈ 415 söm a unit.
 *
 * The units are set so that a subscriber who uses the whole month still leaves a profit after 4%
 * turnover tax, and the average one (about half) leaves ≈ 60%:
 *   basic     49 000 /  80 units → full use ≈ 33 200 (profit 28%), half ≈ 16 600 (62%)
 *   standard  99 000 / 170 units → full use ≈ 70 550 (profit 25%), half ≈ 35 300 (60%)
 *   pro      199 000 / 360 units → full use ≈ 149 400 (profit 21%), half ≈ 74 700 (58%)
 * The admin changes these in Sozlamalar (settings.ts).
 */
export interface ProductPlan {
  tiers: Record<Tier, TierPlan>;
  /** AI units a day without a subscription. */
  freeDaily: number;
}

export const DEFAULT_TIERS: Record<Tier, TierPlan> = {
  basic: { price: 49_000, monthlyUnits: 80 },
  standard: { price: 99_000, monthlyUnits: 170 },
  pro: { price: 199_000, monthlyUnits: 360 },
};

export const DEFAULT_PLAN: Record<Product, Omit<ProductPlan, "freeDaily">> = {
  word: { tiers: DEFAULT_TIERS },
  excel: { tiers: DEFAULT_TIERS },
};
