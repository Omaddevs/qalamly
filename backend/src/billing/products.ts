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
 * Söm one AI unit may cost us at most. Measured 2026-12-18 on Claude Sonnet 5.5 (me/quota.ts COST):
 * ≈ 190 söm a unit over mixed work, 240 in Word chat, 360 in Excel chat, 400 for a heavy Excel
 * report; with a 10% reserve, 440. A request that costs more takes more units (Quota.settle), so
 * this holds whatever the request.
 */
export const UNIT_COST_SOM = 440;

/**
 * Prices and allowances. The units are set so that a subscriber who uses every one of them, each at
 * UNIT_COST_SOM, still leaves a profit after 4% turnover tax:
 *   basic     49 000 /  90 units → cost at most 39 600, profit ≥  7 400 (typically ≈ 28 000)
 *   standard  99 000 / 185 units → cost at most 81 400, profit ≥ 13 600 (typically ≈ 56 000)
 *   pro      199 000 / 380 units → cost at most 167 200, profit ≥ 23 800 (typically ≈ 111 000)
 * Server and bank costs are not in it. The admin changes these in Sozlamalar (settings.ts).
 */
export interface ProductPlan {
  tiers: Record<Tier, TierPlan>;
  /** AI units a week (from Monday 00:00 UTC) without a subscription. */
  freeWeekly: number;
}

export const DEFAULT_TIERS: Record<Tier, TierPlan> = {
  basic: { price: 49_000, monthlyUnits: 90 },
  standard: { price: 99_000, monthlyUnits: 185 },
  pro: { price: 199_000, monthlyUnits: 380 },
};

export const DEFAULT_PLAN: Record<Product, Omit<ProductPlan, "freeWeekly">> = {
  word: { tiers: DEFAULT_TIERS },
  excel: { tiers: DEFAULT_TIERS },
};
