// Paying for an app by card transfer (until Click / Payme are connected), the way QalamAI does it:
//   1. The buyer picks one of the app's three plans; the add-in shows the cards (Sozlamalar in the
//      panel) and the sum to send: the plan's price plus the buyer's own last söm (tail), so a
//      receipt points to its account.
//   2. The buyer sends the receipt (photo or PDF) → a pending payment; the team is told in Telegram.
//   3. The admin checks it in the panel: approve → a month and its units are added to that app's
//      subscription (on top of a running one); reject → with a reason the buyer sees.
//
//   GET  /billing           prices, cards, the buyer's tail, subscriptions, usage, last payments
//   POST /billing/payments  { product, tier, method, receipt: { data (base64) }, note? } → { payment }

import { createHash, createHmac } from "node:crypto";
import type { FastifyBaseLogger, FastifyInstance } from "fastify";
import { z } from "zod";
import { requireUser } from "../auth/guard.js";
import type { UserRow } from "../auth/users.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { randomId } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import { PAY_METHODS } from "../settings.js";
import { PERIOD_DAYS, PRODUCTS, PRODUCT_LABEL, TIERS, TIER_LABEL, productOf, type Product, type Tier } from "./products.js";
import type { Subscriptions } from "./subscriptions.js";
import type { CheckResult } from "./check.js";

export const RECEIPT_MAX_MB = 5;
export const MAX_PENDING = 3;
/** Base64 of RECEIPT_MAX_MB, with room for the JSON around it. */
const BILLING_BODY_LIMIT = Math.ceil((RECEIPT_MAX_MB * 1024 * 1024 * 4) / 3) + 64 * 1024;

export type PaymentStatus = "pending" | "approved" | "rejected";

export interface PaymentRow {
  id: string;
  user_id: string;
  product: Product;
  tier: Tier;
  amount: number;
  pay_amount: number;
  units: number;
  days: number;
  method: string;
  card: string;
  receipt_mime: string;
  receipt_size: number;
  receipt_hash: string;
  note: string | null;
  status: PaymentStatus;
  reason: string | null;
  created_at: string;
  reviewed_at: string | null;
  /** The AI receipt check's result (check.ts CheckResult), as JSON; null before it ran. */
  check_result: string | null;
  /** The transaction number the receipt shows, normalised: one transfer pays once. */
  receipt_tx: string | null;
  /** Who approved it: the admin, or the AI check by itself. */
  decided_by: "admin" | "auto" | null;
}

/** The secret the tails come from: PAY_TAIL_SECRET, else (older installs) JWT_SECRET. */
export const tailSecret = (c: { PAY_TAIL_SECRET?: string; JWT_SECRET: string }) => c.PAY_TAIL_SECRET ?? c.JWT_SECRET;

/** The buyer's own last söm (1–999), the same every time, from the server's secret. */
export function payTail(userId: string, secret: string): number {
  const h = createHmac("sha256", secret).update(`tail:${userId}`).digest();
  return (h.readUInt32BE(0) % 999) + 1;
}

/** The receipt's type from its first bytes: only images and PDFs. */
export function receiptType(bytes: Buffer): { mime: string; ext: string } | null {
  const head = (n: number) => bytes.subarray(0, n);
  if (head(4).toString("latin1") === "%PDF") return { mime: "application/pdf", ext: "pdf" };
  if (bytes[0] === 0x89 && head(4).toString("latin1").slice(1) === "PNG") return { mime: "image/png", ext: "png" };
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return { mime: "image/jpeg", ext: "jpg" };
  if (head(4).toString("latin1") === "RIFF" && bytes.subarray(8, 12).toString("latin1") === "WEBP") return { mime: "image/webp", ext: "webp" };
  const brand = bytes.subarray(4, 12).toString("latin1");
  if (/^ftyp(heic|heix|mif1|msf1|hevc)/.test(brand)) return { mime: "image/heic", ext: "heic" };
  return null;
}

export const paymentOut = (p: PaymentRow) => ({
  id: p.id,
  product: p.product,
  tier: p.tier,
  amount: p.amount,
  payAmount: p.pay_amount,
  units: p.units,
  days: p.days,
  method: p.method,
  card: JSON.parse(p.card) as { number: string; holder: string },
  note: p.note,
  status: p.status,
  reason: p.reason,
  createdAt: p.created_at,
  reviewedAt: p.reviewed_at,
  decidedBy: p.decided_by,
});

/** The check's result for the admin panel. */
export const checkOut = (p: PaymentRow): CheckResult | null => {
  if (!p.check_result) return null;
  try {
    return JSON.parse(p.check_result) as CheckResult;
  } catch {
    return null;
  }
};

const esc = (s: unknown) => String(s ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c] as string);
export const fmtSom = (n: number) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ");

export class Payments {
  constructor(
    private readonly s: Pick<Services, "db" | "config" | "telegram" | "settings">,
    private readonly subs: Subscriptions,
    private readonly log?: FastifyBaseLogger,
  ) {}

  private get db(): Db {
    return this.s.db;
  }

  /** For the receipt check. */
  get database(): Db {
    return this.s.db;
  }

  byId(id: string): PaymentRow | undefined {
    return this.db.prepare("SELECT * FROM payments WHERE id = ?").get(id) as PaymentRow | undefined;
  }

  mine(userId: string, limit = 10): PaymentRow[] {
    return this.db.prepare("SELECT * FROM payments WHERE user_id = ? ORDER BY created_at DESC LIMIT ?").all(userId, limit) as unknown as PaymentRow[];
  }

  receipt(id: string): { data: Buffer; mime: string } | null {
    const row = this.db.prepare("SELECT r.data, p.receipt_mime AS mime FROM payment_receipts r JOIN payments p ON p.id = r.payment_id WHERE r.payment_id = ?")
      .get(id) as { data: Uint8Array; mime: string } | undefined;
    return row ? { data: Buffer.from(row.data), mime: row.mime } : null;
  }

  create(user: UserRow, input: {
    product: Product; tier: Tier; method: string; card: { number: string; holder: string };
    price: number; units: number; bytes: Buffer; mime: string; note: string | null;
  }): PaymentRow {
    const pending = (this.db.prepare("SELECT COUNT(*) AS n FROM payments WHERE user_id = ? AND status = 'pending'").get(user.id) as { n: number }).n;
    if (pending >= MAX_PENDING) throw new AppError("PAYMENTS_PENDING", 429, { max: MAX_PENDING });
    const hash = createHash("sha256").update(input.bytes).digest("hex");
    // The same file again (a double tap, someone else's receipt, a donation's receipt): not a new payment.
    if (this.db.prepare("SELECT 1 FROM payments WHERE receipt_hash = ? AND status <> 'rejected'").get(hash)
      ?? this.db.prepare("SELECT 1 FROM donations WHERE receipt_hash = ? AND status <> 'rejected'").get(hash)) {
      throw new AppError("RECEIPT_DUPLICATE", 409);
    }
    const id = `pay_${randomId(9)}`;
    const now = nowIso();
    tx(this.db, () => {
      this.db.prepare(`
        INSERT INTO payments (id, user_id, product, tier, amount, pay_amount, units, days, method, card, receipt_mime, receipt_size, receipt_hash, note, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        id, user.id, input.product, input.tier, input.price, input.price + payTail(user.id, tailSecret(this.s.config)), input.units, PERIOD_DAYS,
        input.method, JSON.stringify(input.card), input.mime, input.bytes.length, hash, input.note, now,
      );
      this.db.prepare("INSERT INTO payment_receipts (payment_id, data) VALUES (?, ?)").run(id, input.bytes);
    });
    // The team is told by the receipt check (check.ts), once it has read the receipt.
    return this.byId(id) as PaymentRow;
  }

  /**
   * Tell the team in Telegram (the payments chat: admin panel, else PAYMENTS_CHAT_ID), with what
   * the AI check found: approved by itself, or what the admin should look at.
   */
  announce(p: PaymentRow, u: UserRow, check: CheckResult | null): void {
    const chat = this.s.settings.paymentsChat()?.id;
    if (!this.s.telegram || !chat) return;
    const icon = { ok: "🟢", warn: "🟡", bad: "🔴" } as const;
    const auto = p.status === "approved" && p.decided_by === "auto";
    const checkLines = !check ? [] : check.state === "error" ? ["", `🤖 ${esc(check.error)} — qoʻlda tekshiring.`]
      : check.state === "done" ? ["", "🤖 <b>AI tekshiruvi</b>", ...check.flags.map((f) => `${icon[f.level]} ${esc(f.text)}`),
        ...(!auto && check.auto && !check.auto.ok ? ["", `Avto-tasdiq yoʻq: ${esc(check.auto.why.slice(0, 3).join("; "))}`] : [])]
      : [];
    const text = [
      auto ? `✅ <b>Avtomatik tasdiqlandi</b> · ${esc(p.method.toUpperCase())}` : `💳 <b>Yangi toʻlov</b> · ${esc(p.method.toUpperCase())}`,
      "",
      `📦 <b>${PRODUCT_LABEL[p.product]} · ${TIER_LABEL[p.tier] ?? p.tier}</b> — ${fmtSom(p.pay_amount)} soʻm (${p.units} birlik, ${p.days} kun)`,
      `👤 ${esc(u.name || u.email || u.phone || u.id)}`,
      p.note && `📝 ${esc(p.note)}`,
      ...checkLines,
      "",
      auto ? "Xato boʻlsa, admin panelda bekor qiling: Toʻlovlar → Tasdiqlangan." : "Chekni admin panelda tekshiring: Toʻlovlar.",
    ].filter((x) => x !== null).join("\n");
    this.s.telegram.sendMessage(chat, text).catch((err: unknown) => this.log?.warn({ err }, "payments: telegram notify failed"));
  }

  /** Tell the buyer, when their account is linked to Telegram (a private chat's id is the user's id). */
  private tellBuyer(p: PaymentRow, text: string): void {
    const u = this.db.prepare("SELECT telegram_id FROM users WHERE id = ?").get(p.user_id) as { telegram_id: string | null } | undefined;
    if (!this.s.telegram || !u?.telegram_id) return;
    this.s.telegram.sendMessage(u.telegram_id, text).catch((err: unknown) => this.log?.warn({ err }, "payments: buyer notify failed"));
  }

  /**
   * Approve once: the month and its units are added to the app's subscription. A receipt whose
   * transaction number (read by the AI check) already paid for another approved payment is refused,
   * unless the admin insists (`force`: the AI misread the number).
   */
  approve(id: string, by: "admin" | "auto" = "admin", force = false): PaymentRow {
    const row = tx(this.db, () => {
      const cur = this.byId(id);
      if (cur?.receipt_tx && !force) {
        const used = this.db.prepare("SELECT id FROM payments WHERE id <> ? AND receipt_tx = ? AND status = 'approved' LIMIT 1")
          .get(id, cur.receipt_tx) as { id: string } | undefined;
        if (used) throw new AppError("RECEIPT_TX_USED", 409, { id: used.id.slice(-6) });
      }
      const res = this.db.prepare("UPDATE payments SET status = 'approved', reason = NULL, reviewed_at = ?, decided_by = ? WHERE id = ? AND status = 'pending'")
        .run(nowIso(), by, id);
      const p = this.byId(id);
      if (!p) throw new AppError("NOT_FOUND", 404);
      if (Number(res.changes) === 0) throw new AppError("NOT_PENDING", 409);
      this.subs.extend(p.user_id, p.product, p.days, p.units);
      return p;
    });
    const sub = this.subs.get(row.user_id, row.product);
    this.tellBuyer(row, [
      `✅ <b>${PRODUCT_LABEL[row.product]}</b> obunangiz faollashtirildi.`,
      sub ? `${sub.expires_at.slice(0, 10)} gacha · ${sub.units_left} AI birlik.` : "",
    ].join("\n"));
    return row;
  }

  /**
   * Take back an approved payment (an auto-approval the admin disagrees with): it becomes rejected
   * and its month and units come off the app's subscription (the units already used stay used).
   */
  revoke(id: string, reason: string): PaymentRow {
    const p = tx(this.db, () => {
      const res = this.db.prepare("UPDATE payments SET status = 'rejected', reason = ?, reviewed_at = ?, decided_by = 'admin' WHERE id = ? AND status = 'approved'")
        .run(reason, nowIso(), id);
      const p = this.byId(id);
      if (!p) throw new AppError("NOT_FOUND", 404);
      if (Number(res.changes) === 0) throw new AppError("NOT_APPROVED", 409);
      this.subs.shrink(p.user_id, p.product, p.days, p.units);
      return p;
    });
    this.tellBuyer(p, `❌ <b>${PRODUCT_LABEL[p.product]}</b> uchun toʻlov bekor qilindi.\nSabab: ${esc(reason)}`);
    return p;
  }

  reject(id: string, reason: string): PaymentRow {
    const res = this.db.prepare("UPDATE payments SET status = 'rejected', reason = ?, reviewed_at = ?, decided_by = 'admin' WHERE id = ? AND status = 'pending'")
      .run(reason, nowIso(), id);
    const p = this.byId(id);
    if (!p) throw new AppError("NOT_FOUND", 404);
    if (Number(res.changes) === 0) throw new AppError("NOT_PENDING", 409);
    this.tellBuyer(p, `❌ <b>${PRODUCT_LABEL[p.product]}</b> uchun toʻlov qabul qilinmadi.\nSabab: ${esc(reason)}`);
    return p;
  }
}

const payBody = z.object({
  product: z.enum(PRODUCTS),
  /** Add-ins from before the three plans send none: the basic one. */
  tier: z.enum(TIERS).default("basic"),
  method: z.enum(PAY_METHODS),
  receipt: z.object({ data: z.string().min(1).regex(/^[A-Za-z0-9+/]+={0,2}$/, "base64") }),
  note: z.string().trim().max(300).optional(),
}).strict();

export async function billingRoutes(app: FastifyInstance, s: Services) {
  // Public: the landing's price list (qalamly.uz#narxlar) shows what the admin set in Sozlamalar.
  app.get("/billing/plans", async (_req, reply) => {
    const plans = s.settings.plans();
    reply.header("cache-control", "public, max-age=300");
    return {
      periodDays: PERIOD_DAYS,
      products: PRODUCTS.map((id) => ({
        id, label: PRODUCT_LABEL[id], freeDaily: plans[id].freeDaily,
        tiers: TIERS.map((t) => ({ id: t, ...plans[id].tiers[t] })),
      })),
    };
  });

  app.get("/billing", async (req) => {
    const user = await requireUser(s, req);
    const plans = s.settings.plans();
    return {
      products: PRODUCTS.map((id) => ({
        id, label: PRODUCT_LABEL[id], periodDays: PERIOD_DAYS, freeDaily: plans[id].freeDaily,
        tiers: TIERS.map((t) => ({ id: t, ...plans[id].tiers[t] })),
      })),
      cards: s.settings.liveCards(),
      tail: payTail(user.id, tailSecret(s.config)),
      receiptMaxMb: RECEIPT_MAX_MB,
      usage: s.quota.state(user, productOf(req)),
      payments: s.payments.mine(user.id).map(paymentOut),
    };
  });

  app.post("/billing/payments", {
    bodyLimit: BILLING_BODY_LIMIT,
    config: { rateLimit: { max: 6, timeWindow: "10 minutes" } },
  }, async (req, reply) => {
    const user = await requireUser(s, req);
    const body = parseBody(payBody, req.body);
    const card = s.settings.liveCards().find((c) => c.id === body.method);
    if (!card) throw new AppError("PAY_METHOD_OFF", 400);
    const bytes = Buffer.from(body.receipt.data, "base64");
    if (bytes.length > RECEIPT_MAX_MB * 1024 * 1024) throw new AppError("RECEIPT_TOO_BIG", 413, { mb: RECEIPT_MAX_MB });
    const type = receiptType(bytes);
    if (!type) throw new AppError("RECEIPT_TYPE", 415);
    const plan = s.settings.plans()[body.product].tiers[body.tier];
    const payment = s.payments.create(user, {
      product: body.product, tier: body.tier, method: card.id, card: { number: card.number, holder: card.holder },
      price: plan.price, units: plan.monthlyUnits, bytes, mime: type.mime, note: body.note || null,
    });
    // The AI reads the receipt in the background; the add-in asks /billing again to see the result.
    void s.paymentCheck.process(payment, user);
    reply.code(201);
    return { payment: paymentOut(payment), checking: s.paymentCheck.enabled };
  });
}
