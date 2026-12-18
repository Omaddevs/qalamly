// AI allowance, counted in units: each kind of request costs what it roughly costs us, so one long
// template section weighs more than a short translation. Each app (Word, Excel) has its own: the
// units left of its monthly subscription first (billing/subscriptions.ts), else a small free
// allowance a day (UTC). A request takes its units before the AI is called, atomically, so
// parallel requests can't go over; tokens are added afterwards. The usage table keeps the totals
// of every request, whichever allowance paid for it (statistics).
//
// Three rules keep the AI from costing more than it earns (settings.ts economics):
//   - a request that cost more than its units cover takes the missing units afterwards (settle);
//   - free units have a monthly limit too, and an app with a running subscription gives none;
//   - all free use together has a 30-day budget in söm; once spent, free AI pauses (FREE_PAUSED).

import { costMicros } from "../ai/pricing.js";
import type { Usage } from "../ai/service.js";
import { PRODUCTS, PRODUCT_LABEL, UNIT_COST_SOM, type Product } from "../billing/products.js";
import { subView, type Subscriptions, type SubscriptionView } from "../billing/subscriptions.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import type { UserRow } from "../auth/users.js";
import type { AppSettings } from "../settings.js";

/** What a request is, for pricing it. */
export type AiKind = "translate" | "write" | "chat" | "templatePlan" | "templateWrite" | "spellcheck" | "scan" | "compare" | "formula";

/** Units each kind of request takes from the daily allowance, before size is counted. */
export const COST: Record<AiKind, number> = {
  translate: 1,
  write: 1,
  chat: 2,
  templatePlan: 1,
  templateWrite: 3,
  spellcheck: 1,
  scan: 2,
  compare: 2,
  formula: 1,
};

/** How size adds to the price of chat and translation. */
export const SIZE = {
  /** Chat: +1 unit for each full block of this many characters (messages, text files, document). */
  chatChars: 10_000,
  /** Chat: a long document counts up to this many characters (the AI reads only the parts it needs). */
  documentChars: 100_000,
  /** Chat: +1 unit for each image. */
  image: 1,
  /** Chat: +1 unit for each started block of this many base64 characters of PDF (about 750 KB). */
  pdfDataChars: 1_000_000,
  /** Translation: 1 unit for each started block of this many characters. */
  translateChars: 2_000,
  /** Spelling check: 1 unit for each started block of this many characters. */
  spellcheckChars: 4_000,
  /** No single request costs more than this, so one big request never needs a whole day. */
  maxUnits: 30,
} as const;

interface ChatSize {
  messages: { text: string; attachments?: ({ kind: "image" | "pdf"; data: string } | { kind: "text"; text: string })[] }[];
  document?: string;
  selection?: string;
  /** Characters of an Excel workbook snapshot: counted like a document. */
  workbookChars?: number;
}

/** Units for a chat request. The whole conversation is sent each turn, so long ones cost more. */
export function chatCost(body: ChatSize): number {
  let chars = Math.min((body.document?.length ?? 0) + (body.workbookChars ?? 0), SIZE.documentChars) + (body.selection?.length ?? 0);
  let files = 0;
  for (const m of body.messages) {
    chars += m.text.length;
    for (const a of m.attachments ?? []) {
      if (a.kind === "text") chars += a.text.length;
      else if (a.kind === "image") files += SIZE.image;
      else files += Math.ceil(a.data.length / SIZE.pdfDataChars);
    }
  }
  return Math.min(SIZE.maxUnits, COST.chat + Math.floor(chars / SIZE.chatChars) + files);
}

/** Units for turning these files into a document: like chat, each image and each block of PDF adds. */
export function scanCost(files: { kind: "image" | "pdf"; data: string }[]): number {
  const extra = files.reduce((n, f) => n + (f.kind === "image" ? SIZE.image : Math.ceil(f.data.length / SIZE.pdfDataChars)), 0);
  return Math.min(SIZE.maxUnits, COST.scan + extra);
}

/** Units for comparing two versions: like chat, by their text and files. */
export function compareCost(sides: ({ kind: "image" | "pdf"; data: string } | { kind: "text"; text: string })[]): number {
  let chars = 0;
  let files = 0;
  for (const s of sides) {
    if (s.kind === "text") chars += s.text.length;
    else files += s.kind === "image" ? SIZE.image : Math.ceil(s.data.length / SIZE.pdfDataChars);
  }
  return Math.min(SIZE.maxUnits, COST.compare + Math.floor(chars / SIZE.chatChars) + files);
}

/** Units for checking the spelling of these paragraphs. */
export function spellcheckCost(texts: string[]): number {
  const chars = texts.reduce((n, t) => n + t.length, 0);
  return Math.min(SIZE.maxUnits, Math.max(COST.spellcheck, Math.ceil(chars / SIZE.spellcheckChars)));
}

/** Units for translating these texts. */
export function translateCost(texts: string[]): number {
  const chars = texts.reduce((n, t) => n + t.length, 0);
  return Math.min(SIZE.maxUnits, Math.max(COST.translate, Math.ceil(chars / SIZE.translateChars)));
}

export interface ProductQuota {
  /** Free units today in this app; `month` is null when the account has its own daily limit (admin). */
  free: { used: number; limit: number; remaining: number; month: { used: number; limit: number } | null; resetsAt: string };
  /** The app's subscription, if the user ever had one (active: false once it ended). */
  subscription: SubscriptionView | null;
  /** Units the next requests can use now: the subscription's while it runs, else the free ones. */
  available: number;
}

export interface QuotaState {
  day: string;
  /** The app asked about (X-Qalam-App): its free units today, as before. */
  product: Product;
  used: number;
  limit: number;
  remaining: number;
  /** AI requests made today in every app, whatever their weight. */
  requests: number;
  resetsAt: string;
  cost: Record<AiKind, number>;
  products: Record<Product, ProductQuota>;
}

/** Where a request's units came from, so a failed request can give them back. */
export interface Ticket {
  userId: string;
  product: Product;
  cost: number;
  from: "subscription" | "free";
  day: string;
}

const today = () => new Date().toISOString().slice(0, 10);
const tomorrowIso = () => {
  const d = new Date();
  d.setUTCHours(24, 0, 0, 0);
  return d.toISOString();
};

const nextMonthIso = () => {
  const d = new Date();
  return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 1)).toISOString();
};
const monthStart = () => `${today().slice(0, 7)}-01`;

export class Quota {
  constructor(
    private readonly db: Db, private readonly settings: AppSettings, private readonly subs: Subscriptions,
    /** The model requests run on, for their price. */
    private readonly model: string,
  ) {}

  private monthUsed(userId: string): Map<string, number> {
    return new Map((this.db.prepare("SELECT product, SUM(units) AS units FROM product_usage WHERE user_id = ? AND day >= ? GROUP BY product")
      .all(userId, monthStart()) as { product: string; units: number }[]).map((r) => [r.product, r.units]));
  }

  /** Söm all free use cost in the last 30 days, and what it may cost. */
  freeBudget(): { spent: number; limit: number } {
    const e = this.settings.economics();
    const since = new Date(Date.now() - 30 * 24 * 3600_000).toISOString();
    const { micros } = this.db.prepare("SELECT COALESCE(SUM(micros), 0) AS micros FROM ai_spend WHERE source = 'free' AND day > ?")
      .get(since.slice(0, 10)) as { micros: number };
    const { sum } = this.db.prepare("SELECT COALESCE(SUM(pay_amount), 0) AS sum FROM payments WHERE status = 'approved' AND reviewed_at >= ?")
      .get(since) as { sum: number };
    return { spent: Math.round((micros / 1e6) * e.usdRate), limit: Math.max(e.freeFloor, Math.round((sum * e.freeShare) / 100)) };
  }

  /** Free units a day in this app: the admin's own limit for this account, else the app's. */
  freeLimit(user: Partial<Pick<UserRow, "daily_units">>, product: Product): number {
    if (user.daily_units != null) return user.daily_units;
    return this.settings.plans()[product].freeDaily;
  }

  /** Today's free usage starts again from zero in every app (admin). */
  resetToday(userId: string): void {
    this.db.prepare("UPDATE product_usage SET units = 0 WHERE user_id = ? AND day = ?").run(userId, today());
  }

  state(user: UserRow, product: Product = "word"): QuotaState {
    const day = today();
    const now = nowIso();
    const used = new Map((this.db.prepare("SELECT product, units FROM product_usage WHERE user_id = ? AND day = ?")
      .all(user.id, day) as { product: string; units: number }[]).map((r) => [r.product, r.units]));
    const subs = new Map(this.subs.all(user.id).map((r) => [r.product, r]));
    const monthUsed = this.monthUsed(user.id);
    const monthly = this.settings.economics().freeMonthly;
    const products = Object.fromEntries(PRODUCTS.map((p) => {
      const limit = this.freeLimit(user, p);
      const u = used.get(p) ?? 0;
      const row = subs.get(p);
      const sub = row ? subView(row, now) : null;
      const own = user.daily_units != null;
      const month = own ? null : { used: monthUsed.get(p) ?? 0, limit: monthly };
      const monthLeft = month ? Math.max(0, month.limit - month.used) : Infinity;
      const remaining = sub?.active && !own ? 0 : Math.min(Math.max(0, limit - u), monthLeft);
      const free = { used: u, limit, remaining, month, resetsAt: monthLeft === 0 ? nextMonthIso() : tomorrowIso() };
      return [p, { free, subscription: sub, available: free.remaining + (sub?.unitsLeft ?? 0) }];
    })) as Record<Product, ProductQuota>;
    const totals = this.db.prepare("SELECT requests FROM usage WHERE user_id = ? AND day = ?").get(user.id, day) as { requests: number } | undefined;
    const mine = products[product].free;
    return {
      day, product, used: mine.used, limit: mine.limit, remaining: mine.remaining, requests: totals?.requests ?? 0,
      resetsAt: tomorrowIso(), cost: COST, products,
    };
  }

  /**
   * Take the request's units (COST[kind], or chatCost / translateCost…) in this app: from its
   * subscription, else (without a running one) from the free units, or throw what ran out.
   */
  take(user: UserRow, product: Product, cost: number): Ticket {
    const day = today();
    return tx(this.db, () => {
      let from: Ticket["from"] = "subscription";
      if (!this.subs.take(user.id, product, cost)) {
        from = "free";
        const app = { app: PRODUCT_LABEL[product], product };
        const own = user.daily_units != null;
        const sub = this.subs.get(user.id, product);
        const paid = !!sub && sub.expires_at > nowIso();
        if (paid && !own) throw new AppError("SUB_UNITS_EXCEEDED", 429, app);
        const monthly = this.settings.economics().freeMonthly;
        if (!own && (this.monthUsed(user.id).get(product) ?? 0) + cost > monthly) {
          throw new AppError("FREE_MONTH_EXCEEDED", 429, { limit: monthly, ...app });
        }
        const budget = this.freeBudget();
        if (budget.spent >= budget.limit) throw new AppError("FREE_PAUSED", 429, app);
        const limit = this.freeLimit(user, product);
        this.db.prepare("INSERT OR IGNORE INTO product_usage (user_id, day, product) VALUES (?, ?, ?)").run(user.id, day, product);
        const res = this.db.prepare(
          "UPDATE product_usage SET requests = requests + 1, units = units + ? WHERE user_id = ? AND day = ? AND product = ? AND units + ? <= ?",
        ).run(cost, user.id, day, product, cost, limit);
        if (Number(res.changes) === 0) {
          throw new AppError(paid ? "SUB_UNITS_EXCEEDED" : "QUOTA_EXCEEDED", 429, { limit, ...app });
        }
      }
      this.db.prepare("INSERT OR IGNORE INTO usage (user_id, day) VALUES (?, ?)").run(user.id, day);
      this.db.prepare("UPDATE usage SET requests = requests + 1, units = units + ? WHERE user_id = ? AND day = ?").run(cost, user.id, day);
      return { userId: user.id, product, cost, from, day };
    });
  }

  /** Give the units back when the AI call failed through no fault of the user. */
  refund(t: Ticket): void {
    tx(this.db, () => {
      if (t.from === "subscription") this.subs.giveBack(t.userId, t.product, t.cost);
      else {
        this.db.prepare(
          "UPDATE product_usage SET requests = MAX(0, requests - 1), units = MAX(0, units - ?) WHERE user_id = ? AND day = ? AND product = ?",
        ).run(t.cost, t.userId, t.day, t.product);
      }
      this.db.prepare(
        "UPDATE usage SET requests = MAX(0, requests - 1), units = MAX(0, units - ?) WHERE user_id = ? AND day = ?",
      ).run(t.cost, t.userId, t.day);
    });
  }

  /** The request is done: record its tokens and cost; if it cost more than its units cover, take the rest. */
  settle(t: Ticket, usage: Usage): void {
    const micros = costMicros(usage, this.model);
    const som = (micros / 1e6) * this.settings.economics().usdRate;
    const extra = Math.max(0, Math.ceil(som / UNIT_COST_SOM) - t.cost);
    tx(this.db, () => {
      if (extra) {
        // What is left may be less than the request needed: it ends at zero, never below.
        if (t.from === "subscription") this.subs.takeUpTo(t.userId, t.product, extra);
        else {
          this.db.prepare("UPDATE product_usage SET units = units + ? WHERE user_id = ? AND day = ? AND product = ?")
            .run(extra, t.userId, t.day, t.product);
        }
      }
      const input = usage.input + (usage.cacheWrite ?? 0) + (usage.cacheRead ?? 0);
      this.db.prepare("UPDATE usage SET input_tokens = input_tokens + ?, output_tokens = output_tokens + ?, units = units + ? WHERE user_id = ? AND day = ?")
        .run(input, usage.output, extra, t.userId, t.day);
      this.record(t, t.cost + extra, micros);
    });
  }

  /** A request that ended without its token counts (stopped, declined): its cost, taken as its units' worth. */
  recordEstimate(t: Ticket): void {
    this.record(t, t.cost, Math.round(((t.cost * UNIT_COST_SOM) / this.settings.economics().usdRate) * 1e6));
  }

  private record(t: Ticket, units: number, micros: number): void {
    this.db.prepare(`
      INSERT INTO ai_spend (day, product, source, requests, units, micros) VALUES (?, ?, ?, 1, ?, ?)
      ON CONFLICT(day, product, source) DO UPDATE SET requests = requests + 1, units = units + excluded.units, micros = micros + excluded.micros
    `).run(t.day, t.product, t.from, units, micros);
  }
}
