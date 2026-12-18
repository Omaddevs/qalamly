// Settings the admin panel changes at run time, kept in app_settings as JSON. A setting that was
// never saved falls back to the environment (config.ts) or the code's defaults.

import { DEFAULT_PLAN, PRODUCTS, TIERS, type Product, type ProductPlan, type TierPlan } from "./billing/products.js";
import type { Config } from "./config.js";
import { nowIso, type Db } from "./db.js";

/** The cards buyers transfer the money to. */
export const PAY_METHODS = ["humo", "uzcard", "visa"] as const;
export type PayMethod = (typeof PAY_METHODS)[number];

export interface PayCard {
  number: string;
  holder: string;
  enabled: boolean;
}

export interface DeviceRules {
  limit: number;
  swaps: number;
}

/** What keeps the AI from costing more than it earns. */
export interface Economics {
  /** Söm a dollar costs us, for turning the AI's price into söm. */
  usdRate: number;
  /** Free units one account may use in one app in a calendar month (UTC). */
  freeMonthly: number;
  /** Söm all free use together may cost in 30 days, whatever the revenue: what trying the add-in is worth to us. */
  freeFloor: number;
  /** …or this percent of the last 30 days' revenue, when that is more. */
  freeShare: number;
}

export const DEFAULT_ECONOMICS: Economics = { usdRate: 12_500, freeMonthly: 20, freeFloor: 50_000, freeShare: 10 };

export type Plans = Record<Product, ProductPlan>;
export type Cards = Partial<Record<PayMethod, PayCard>>;

const num = (v: unknown, fallback: number) => (typeof v === "number" && Number.isFinite(v) && v >= 0 ? Math.round(v) : fallback);
export const digits = (s: unknown) => String(s ?? "").replace(/\D/g, "");

export class AppSettings {
  constructor(private readonly db: Db, private readonly config: Config) {}

  get<T>(key: string): T | null {
    const row = this.db.prepare("SELECT value FROM app_settings WHERE key = ?").get(key) as { value: string } | undefined;
    if (!row) return null;
    try {
      return JSON.parse(row.value) as T;
    } catch {
      return null;
    }
  }

  set(key: string, value: unknown): void {
    this.db.prepare(`
      INSERT INTO app_settings (key, value, updated_at) VALUES (?, ?, ?)
      ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at
    `).run(key, JSON.stringify(value), nowIso());
  }

  /** The defaults when the admin saved nothing: the code's prices, the environment's free allowance. */
  defaultPlans(): Plans {
    return Object.fromEntries(PRODUCTS.map((p) => [p, { ...DEFAULT_PLAN[p], freeDaily: this.config.FREE_DAILY_UNITS }])) as Plans;
  }

  /**
   * Each app's three plans (price, monthly units) and free daily units: the admin's values, else the
   * defaults. Settings saved before the three plans (one price per app) keep only their free units.
   */
  plans(): Plans {
    const saved = this.get<Partial<Record<Product, { tiers?: Partial<Record<string, Partial<TierPlan>>>; freeDaily?: unknown }>>>("plans") ?? {};
    const defaults = this.defaultPlans();
    return Object.fromEntries(PRODUCTS.map((p) => {
      const d = defaults[p];
      const s = saved[p] ?? {};
      const tiers = Object.fromEntries(TIERS.map((t) => {
        const st = s.tiers?.[t] ?? {};
        return [t, { price: num(st.price, d.tiers[t].price), monthlyUnits: num(st.monthlyUnits, d.tiers[t].monthlyUnits) }];
      })) as ProductPlan["tiers"];
      return [p, { tiers, freeDaily: num(s.freeDaily, d.freeDaily) }];
    })) as Plans;
  }

  /**
   * The Telegram chat (a person's id, or a group's -100…) told about new payments and donations:
   * the one set in the admin panel, else PAYMENTS_CHAT_ID from the environment.
   */
  paymentsChat(): { id: string; source: "panel" | "env" } | null {
    const saved = this.get<{ chatId?: string | null }>("payments_chat");
    if (saved && saved.chatId !== undefined) return saved.chatId ? { id: saved.chatId, source: "panel" } : null;
    return this.config.PAYMENTS_CHAT_ID ? { id: this.config.PAYMENTS_CHAT_ID, source: "env" } : null;
  }

  /**
   * Devices a paid app may be open on at once (0: no limit), and how many times in 30 days an account
   * may remove a device to sign in on a new one (0: no limit).
   */
  devices(): DeviceRules {
    const saved = this.get<Partial<DeviceRules>>("devices") ?? {};
    return { limit: Math.min(num(saved.limit, 1), 10), swaps: Math.min(num(saved.swaps, 5), 100) };
  }

  economics(): Economics {
    const saved = this.get<Partial<Economics>>("economics") ?? {};
    const d = DEFAULT_ECONOMICS;
    return {
      usdRate: Math.max(1, num(saved.usdRate, d.usdRate)), freeMonthly: num(saved.freeMonthly, d.freeMonthly),
      freeFloor: num(saved.freeFloor, d.freeFloor), freeShare: Math.min(100, num(saved.freeShare, d.freeShare)),
    };
  }

  cards(): Cards {
    return this.get<Cards>("payment_cards") ?? {};
  }

  /** Only the cards a buyer can pay to now: switched on and with a full number. */
  liveCards(): { id: PayMethod; number: string; holder: string }[] {
    const cards = this.cards();
    return PAY_METHODS.flatMap((id) => {
      const c = cards[id];
      return c && c.enabled !== false && digits(c.number).length >= 16 ? [{ id, number: digits(c.number), holder: c.holder.trim() }] : [];
    });
  }
}
