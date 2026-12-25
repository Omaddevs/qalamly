// The products sold separately: each Office app has its own monthly subscription and its own free
// weekly allowance.

import type { FastifyRequest } from "fastify";

export const PRODUCTS = ["word", "excel", "powerpoint"] as const;
export type Product = (typeof PRODUCTS)[number];

export const PRODUCT_LABEL: Record<Product, string> = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };

/** Days a one-month payment adds. */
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
 * Characters a day (UTC) a running subscription translates and spell-checks in its app without
 * taking units: both run on the small model (LITE_MODEL). A request that does not fit in what is
 * left of the day takes units as before. Measured 2026-12-20 on Claude Haiku 5.5: 3.4–4.9 söm per
 * 1 000 characters; at a ceiling of 6 söm, both limits used fully every day cost at most
 * 2 × 30 000 × 30 × 6 / 1 000 = 10 800 söm a month.
 */
export const DAILY_CHARS = { translate: 30_000, spellcheck: 30_000 } as const;
export type DailyKind = keyof typeof DAILY_CHARS;
/** The most a month of DAILY_CHARS can cost us (see above), kept out of the units. */
export const DAILY_CHARS_MONTH_SOM = 10_800;

/**
 * Prices and allowances. The units are set so that a subscriber who uses every one of them, each at
 * UNIT_COST_SOM, and DAILY_CHARS fully every day, still leaves a profit after 4% turnover tax:
 *   basic     49 000 /  65 units → cost at most 28 600 + 10 800 = 39 400, profit ≥  7 600
 *   standard  99 000 / 160 units → cost at most 70 400 + 10 800 = 81 200, profit ≥ 13 800
 *   pro      199 000 / 355 units → cost at most 156 200 + 10 800 = 167 000, profit ≥ 24 000
 * Server and bank costs are not in it. The admin changes these in Sozlamalar (settings.ts).
 */
export interface ProductPlan {
  tiers: Record<Tier, TierPlan>;
  /** AI units a week (from Monday 00:00 UTC) without a subscription. */
  freeWeekly: number;
}

export const DEFAULT_TIERS: Record<Tier, TierPlan> = {
  basic: { price: 49_000, monthlyUnits: 65 },
  standard: { price: 99_000, monthlyUnits: 160 },
  pro: { price: 199_000, monthlyUnits: 355 },
};

export const DEFAULT_PLAN: Record<Product, Omit<ProductPlan, "freeWeekly">> = {
  word: { tiers: DEFAULT_TIERS },
  excel: { tiers: DEFAULT_TIERS },
  powerpoint: { tiers: DEFAULT_TIERS },
};

/** What one payment may cover: a month, three months or a year, the longer ones with a discount (% off). */
export const PERIODS = [
  { months: 1, days: PERIOD_DAYS, off: 0 },
  { months: 3, days: 90, off: 5 },
  { months: 12, days: 365, off: 12 },
] as const;
export type Months = (typeof PERIODS)[number]["months"];

/** Turnover tax, of the price. */
const TAX = 0.04;
/** The least a discounted payment must leave after tax and the most its AI can cost, söm. */
export const MIN_PERIOD_PROFIT = 5_000;

/** The most the AI of this payment can cost us: every unit, and DAILY_CHARS fully every day. */
export const periodCost = (units: number, days: number) => units * UNIT_COST_SOM + (DAILY_CHARS_MONTH_SOM / PERIOD_DAYS) * days;

export interface PeriodPlan { months: Months; days: number; price: number; units: number; /** % cheaper than paying monthly. */ save: number }

/**
 * A plan's price for each period. The discount shrinks where the full one would lose money, whatever
 * price and units the admin set: it never goes below cost + tax + MIN_PERIOD_PROFIT (and never
 * above the monthly price, where that itself is too low). All the units come at once.
 */
export function periodPlans(plan: TierPlan): PeriodPlan[] {
  return PERIODS.map(({ months, days, off }) => {
    const units = plan.monthlyUnits * months;
    const full = plan.price * months;
    if (months === 1) return { months, days, units, price: full, save: 0 };
    const step = full >= 1_000_000 ? 5_000 : 1_000;
    const wished = Math.round((full * (100 - off)) / 100 / step) * step;
    const floor = Math.ceil((periodCost(units, days) + MIN_PERIOD_PROFIT) / (1 - TAX) / 1_000) * 1_000;
    const price = Math.min(full, Math.max(wished, floor));
    return { months, days, units, price, save: full > 0 ? Math.round((1 - price / full) * 100) : 0 };
  });
}
