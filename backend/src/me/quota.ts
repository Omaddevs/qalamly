// AI allowance, counted in units: each kind of request costs what it roughly costs us, so one long
// template section weighs more than a short translation. Each app (Word, Excel) has its own: the
// units left of its monthly subscription first (billing/subscriptions.ts), else a small free
// allowance a week (it starts again each Monday 00:00 UTC; usage is kept by day and summed). A request takes its units before the AI is called, atomically, so
// parallel requests can't go over; tokens are added afterwards. The usage table keeps the totals
// of every request, whichever allowance paid for it (statistics).
//
// Three rules keep the AI from costing more than it earns (settings.ts economics):
//   - a request that cost more than its units cover takes the missing units afterwards (settle);
//   - free units come by the week, not the day, and an app with a running subscription gives none;
//   - all free use together has a 30-day budget in söm; once spent, free AI pauses (FREE_PAUSED).
//
// A running subscription also translates and spell-checks DAILY_CHARS characters a day without units
// (they run on the small model); a request that does not fit in what is left of the day takes units.

import { costMicros } from "../ai/pricing.js";
import type { Usage } from "../ai/service.js";
import { DAILY_CHARS, PRODUCTS, PRODUCT_LABEL, UNIT_COST_SOM, type DailyKind, type Product } from "../billing/products.js";
import { subView, type Subscriptions, type SubscriptionView } from "../billing/subscriptions.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import type { UserRow } from "../auth/users.js";
import type { AppSettings } from "../settings.js";

/** What a request is, for pricing it. */
export type AiKind = "translate" | "write" | "chat" | "templatePlan" | "templateWrite" | "spellcheck" | "scan" | "compare" | "formula" | "slides";

/** Units each kind of request takes from the allowance, before size is counted. */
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
  slides: 4,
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
  /** No single request costs more than this. */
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

/**
 * Units for a presentation: a bigger deck is a longer answer (+1 for each full 12 slides), and the
 * material it is written from counts like a chat's files.
 */
export function slidesCost(slides: number, sources: ({ kind: "image" | "pdf"; data: string } | { kind: "text"; text: string })[] = []): number {
  let chars = 0;
  let files = 0;
  for (const s of sources) {
    if (s.kind === "text") chars += s.text.length;
    else files += s.kind === "image" ? SIZE.image : Math.ceil(s.data.length / SIZE.pdfDataChars);
  }
  return Math.min(SIZE.maxUnits, COST.slides + Math.floor(slides / 12) + Math.floor(chars / SIZE.chatChars) + files);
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
  /** Free units this week in this app (from Monday 00:00 UTC); resetsAt is next Monday. */
  free: { used: number; limit: number; remaining: number; resetsAt: string };
  /** The app's subscription, if the user ever had one (active: false once it ended). */
  subscription: SubscriptionView | null;
  /** Units the next requests can use now: the subscription's while it runs, else the free ones. */
  available: number;
  /** Characters translated and spell-checked today without units; null without a running subscription. */
  daily: Record<DailyKind, { used: number; limit: number }> | null;
}

export interface QuotaState {
  day: string;
  /** The app asked about (X-Qalam-App): its free units this week. */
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
  /** Paid from the subscription's characters of the day (cost is then 0). */
  daily?: { kind: DailyKind; chars: number };
}

const today = () => new Date().toISOString().slice(0, 10);
/** This week's Monday (UTC), as a day key: free units count from it. */
export function weekStart(now = new Date()): string {
  const d = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate()));
  d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
  return d.toISOString().slice(0, 10);
}

/** Next Monday 00:00 UTC: when the free units start again. */
export function nextWeekIso(now = new Date()): string {
  const d = new Date(`${weekStart(now)}T00:00:00.000Z`);
  d.setUTCDate(d.getUTCDate() + 7);
  return d.toISOString();
}

export class Quota {
  constructor(
    private readonly db: Db, private readonly settings: AppSettings, private readonly subs: Subscriptions,
    /** The model requests run on, for their price. */
    private readonly model: string,
  ) {}

  /** Characters used today without units, by app and kind. */
  private dailyUsed(userId: string, day = today()): Map<string, number> {
    return new Map((this.db.prepare("SELECT product, kind, chars FROM daily_chars WHERE user_id = ? AND day = ?")
      .all(userId, day) as { product: string; kind: string; chars: number }[]).map((r) => [`${r.product}:${r.kind}`, r.chars]));
  }

  /** Free units used this week, by app. */
  private weekUsed(userId: string): Map<string, number> {
    return new Map((this.db.prepare("SELECT product, SUM(units) AS units FROM product_usage WHERE user_id = ? AND day >= ? GROUP BY product")
      .all(userId, weekStart()) as { product: string; units: number }[]).map((r) => [r.product, r.units]));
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

  /** Free units a week in this app: the admin's own limit for this account (users.daily_units, a weekly limit despite its name), else the app's. */
  freeLimit(user: Partial<Pick<UserRow, "daily_units">>, product: Product): number {
    if (user.daily_units != null) return user.daily_units;
    return this.settings.plans()[product].freeWeekly;
  }

  /** This week's free usage starts again from zero in every app (admin). */
  resetWeek(userId: string): void {
    this.db.prepare("UPDATE product_usage SET units = 0 WHERE user_id = ? AND day >= ?").run(userId, weekStart());
  }

  state(user: UserRow, product: Product = "word"): QuotaState {
    const day = today();
    const now = nowIso();
    const used = this.weekUsed(user.id);
    const subs = new Map(this.subs.all(user.id).map((r) => [r.product, r]));
    const resetsAt = nextWeekIso();
    const daily = this.dailyUsed(user.id, day);
    const products = Object.fromEntries(PRODUCTS.map((p) => {
      const limit = this.freeLimit(user, p);
      const u = used.get(p) ?? 0;
      const row = subs.get(p);
      const sub = row ? subView(row, now) : null;
      const own = user.daily_units != null;
      const remaining = sub?.active && !own ? 0 : Math.max(0, limit - u);
      const free = { used: u, limit, remaining, resetsAt };
      const chars = sub?.active
        ? Object.fromEntries((Object.keys(DAILY_CHARS) as DailyKind[]).map((k) => [k, { used: daily.get(`${p}:${k}`) ?? 0, limit: DAILY_CHARS[k] }])) as ProductQuota["daily"]
        : null;
      return [p, { free, subscription: sub, available: free.remaining + (sub?.unitsLeft ?? 0), daily: chars }];
    })) as Record<Product, ProductQuota>;
    const totals = this.db.prepare("SELECT requests FROM usage WHERE user_id = ? AND day = ?").get(user.id, day) as { requests: number } | undefined;
    const mine = products[product].free;
    return {
      day, product, used: mine.used, limit: mine.limit, remaining: mine.remaining, requests: totals?.requests ?? 0,
      resetsAt, cost: COST, products,
    };
  }

  /**
   * Take the request's units (COST[kind], or chatCost / translateCost…) in this app: from its
   * subscription, else (without a running one) from the free units, or throw what ran out.
   * A translation or spelling check (daily) is first paid from the running subscription's
   * characters of the day, when it fits in what is left of them.
   */
  take(user: UserRow, product: Product, cost: number, daily?: { kind: DailyKind; chars: number }): Ticket {
    const day = today();
    return tx(this.db, () => {
      if (daily) {
        const sub = this.subs.get(user.id, product);
        const used = this.dailyUsed(user.id, day).get(`${product}:${daily.kind}`) ?? 0;
        if (sub && sub.expires_at > nowIso() && used + daily.chars <= DAILY_CHARS[daily.kind]) {
          this.db.prepare(`
            INSERT INTO daily_chars (user_id, day, product, kind, chars) VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(user_id, day, product, kind) DO UPDATE SET chars = chars + excluded.chars
          `).run(user.id, day, product, daily.kind, daily.chars);
          this.db.prepare("INSERT OR IGNORE INTO usage (user_id, day) VALUES (?, ?)").run(user.id, day);
          this.db.prepare("UPDATE usage SET requests = requests + 1 WHERE user_id = ? AND day = ?").run(user.id, day);
          return { userId: user.id, product, cost: 0, from: "subscription" as const, day, daily };
        }
      }
      let from: Ticket["from"] = "subscription";
      if (!this.subs.take(user.id, product, cost)) {
        from = "free";
        const app = { app: PRODUCT_LABEL[product], product };
        const own = user.daily_units != null;
        const sub = this.subs.get(user.id, product);
        const paid = !!sub && sub.expires_at > nowIso();
        if (paid && !own) throw new AppError("SUB_UNITS_EXCEEDED", 429, app);
        const budget = this.freeBudget();
        if (budget.spent >= budget.limit) throw new AppError("FREE_PAUSED", 429, app);
        const limit = this.freeLimit(user, product);
        // Inside the transaction, so parallel requests can't both fit in what is left.
        if ((this.weekUsed(user.id).get(product) ?? 0) + cost > limit) {
          throw new AppError(paid ? "SUB_UNITS_EXCEEDED" : "QUOTA_EXCEEDED", 429, { limit, ...app });
        }
        this.db.prepare("INSERT OR IGNORE INTO product_usage (user_id, day, product) VALUES (?, ?, ?)").run(user.id, day, product);
        this.db.prepare("UPDATE product_usage SET requests = requests + 1, units = units + ? WHERE user_id = ? AND day = ? AND product = ?")
          .run(cost, user.id, day, product);
      }
      this.db.prepare("INSERT OR IGNORE INTO usage (user_id, day) VALUES (?, ?)").run(user.id, day);
      this.db.prepare("UPDATE usage SET requests = requests + 1, units = units + ? WHERE user_id = ? AND day = ?").run(cost, user.id, day);
      return { userId: user.id, product, cost, from, day };
    });
  }

  /** Give the units back when the AI call failed through no fault of the user. */
  refund(t: Ticket): void {
    tx(this.db, () => {
      if (t.daily) {
        this.db.prepare("UPDATE daily_chars SET chars = MAX(0, chars - ?) WHERE user_id = ? AND day = ? AND product = ? AND kind = ?")
          .run(t.daily.chars, t.userId, t.day, t.product, t.daily.kind);
      } else if (t.from === "subscription") this.subs.giveBack(t.userId, t.product, t.cost);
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
    const micros = costMicros(usage, usage.model ?? this.model);
    const som = (micros / 1e6) * this.settings.economics().usdRate;
    // The day's characters are priced in DAILY_CHARS_MONTH_SOM, not in units.
    const extra = t.daily ? 0 : Math.max(0, Math.ceil(som / UNIT_COST_SOM) - t.cost);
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
