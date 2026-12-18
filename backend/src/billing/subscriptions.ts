// One subscription per user and app: an end date and the AI units left until then. A payment (or
// the admin) adds a month: while the subscription runs, the month and its units are added on top
// (so a user whose units ran out can buy the next month at once and go on); after it ended, a new
// month starts now with only the new units.

import { nowIso, type Db } from "../db.js";
import { PRODUCTS, type Product } from "./products.js";

const DAY_MS = 24 * 3600_000;

export interface SubscriptionRow {
  user_id: string;
  product: Product;
  started_at: string;
  expires_at: string;
  units_left: number;
  updated_at: string;
}

/** What the add-in and the panel see of one subscription. */
export interface SubscriptionView {
  product: Product;
  active: boolean;
  startedAt: string;
  expiresAt: string;
  unitsLeft: number;
}

export const subView = (r: SubscriptionRow, now = nowIso()): SubscriptionView => ({
  product: r.product,
  active: r.expires_at > now,
  startedAt: r.started_at,
  expiresAt: r.expires_at,
  unitsLeft: r.expires_at > now ? r.units_left : 0,
});

/** Paid and not past its end, for a users row `u`, in SQL. */
export const PAID_SQL = "EXISTS (SELECT 1 FROM subscriptions sb WHERE sb.user_id = u.id AND sb.expires_at > :now)";

export class Subscriptions {
  constructor(private readonly db: Db) {}

  all(userId: string): SubscriptionRow[] {
    return this.db.prepare("SELECT * FROM subscriptions WHERE user_id = ? ORDER BY product").all(userId) as unknown as SubscriptionRow[];
  }

  get(userId: string, product: Product): SubscriptionRow | undefined {
    return this.db.prepare("SELECT * FROM subscriptions WHERE user_id = ? AND product = ?").get(userId, product) as SubscriptionRow | undefined;
  }

  /** Every app, subscribed or not: { word: view | null, excel: view | null }. */
  views(userId: string): Record<Product, SubscriptionView | null> {
    const now = nowIso();
    const rows = new Map(this.all(userId).map((r) => [r.product, r]));
    return Object.fromEntries(PRODUCTS.map((p) => {
      const r = rows.get(p);
      return [p, r ? subView(r, now) : null];
    })) as Record<Product, SubscriptionView | null>;
  }

  /** Subscriptions of many users at once (the panel's account list). */
  forUsers(ids: string[]): Map<string, SubscriptionRow[]> {
    const out = new Map<string, SubscriptionRow[]>();
    if (!ids.length) return out;
    const rows = this.db.prepare(`SELECT * FROM subscriptions WHERE user_id IN (${ids.map(() => "?").join(",")})`)
      .all(...ids) as unknown as SubscriptionRow[];
    for (const r of rows) out.set(r.user_id, [...(out.get(r.user_id) ?? []), r]);
    return out;
  }

  /** Add `days` and `units`: on top of a running subscription, else a new one from now. */
  extend(userId: string, product: Product, days: number, units: number): SubscriptionRow {
    const now = nowIso();
    const cur = this.get(userId, product);
    if (cur && cur.expires_at > now) {
      const expires = new Date(Date.parse(cur.expires_at) + days * DAY_MS).toISOString();
      this.db.prepare("UPDATE subscriptions SET expires_at = ?, units_left = units_left + ?, updated_at = ? WHERE user_id = ? AND product = ?")
        .run(expires, units, now, userId, product);
    } else {
      this.set(userId, product, new Date(Date.now() + days * DAY_MS).toISOString(), units, now);
    }
    return this.get(userId, product) as SubscriptionRow;
  }

  /** Take `days` and `units` back (a payment the admin revoked); units never go below zero. */
  shrink(userId: string, product: Product, days: number, units: number): void {
    const cur = this.get(userId, product);
    if (!cur) return;
    const expires = new Date(Date.parse(cur.expires_at) - days * DAY_MS).toISOString();
    this.db.prepare("UPDATE subscriptions SET expires_at = ?, units_left = MAX(0, units_left - ?), updated_at = ? WHERE user_id = ? AND product = ?")
      .run(expires, units, nowIso(), userId, product);
  }

  /** Set the end and the units as given (admin); a new subscription starts now. */
  set(userId: string, product: Product, expiresAt: string, units: number, startedAt = nowIso()): SubscriptionRow {
    const now = nowIso();
    const cur = this.get(userId, product);
    const started = cur && cur.expires_at > now ? cur.started_at : startedAt;
    this.db.prepare(`
      INSERT INTO subscriptions (user_id, product, started_at, expires_at, units_left, updated_at) VALUES (?, ?, ?, ?, ?, ?)
      ON CONFLICT(user_id, product) DO UPDATE SET started_at = excluded.started_at, expires_at = excluded.expires_at,
        units_left = excluded.units_left, updated_at = excluded.updated_at
    `).run(userId, product, started, expiresAt, units, now);
    return this.get(userId, product) as SubscriptionRow;
  }

  /** End it now (admin). */
  end(userId: string, product: Product): void {
    this.db.prepare("UPDATE subscriptions SET expires_at = ?, units_left = 0, updated_at = ? WHERE user_id = ? AND product = ?")
      .run(nowIso(), nowIso(), userId, product);
  }

  /** Take `units` from a running subscription; false when there is none or too few units are left. */
  take(userId: string, product: Product, units: number): boolean {
    const res = this.db.prepare(
      "UPDATE subscriptions SET units_left = units_left - ? WHERE user_id = ? AND product = ? AND expires_at > ? AND units_left >= ?",
    ).run(units, userId, product, nowIso(), units);
    return Number(res.changes) > 0;
  }

  /** Take `units`, or all that is left when there are fewer (a request that cost more than expected). */
  takeUpTo(userId: string, product: Product, units: number): void {
    this.db.prepare("UPDATE subscriptions SET units_left = MAX(0, units_left - ?) WHERE user_id = ? AND product = ?").run(units, userId, product);
  }

  giveBack(userId: string, product: Product, units: number): void {
    this.db.prepare("UPDATE subscriptions SET units_left = units_left + ? WHERE user_id = ? AND product = ?").run(units, userId, product);
  }
}
