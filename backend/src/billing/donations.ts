// Donations («Qoʻllab-quvvatlash»), the way QalamAI takes them: a gift to the project by card
// transfer. Nothing is bought.
//   1. The donor picks a sum (or types their own), may leave a name and a word for the team and
//      choose whether to appear on the supporters' wall.
//   2. They transfer it to one of the team's cards (the same cards as payments) and send the receipt;
//      the team is told in Telegram.
//   3. The admin checks it in the panel: approve (with the sum that really arrived) → it counts toward
//      this month's goal and shows on the wall; or reject with a reason. The admin may also write the
//      donor a thank-you note, which the add-in shows (and Telegram delivers when the account is linked).
//
//   GET  /donations        public: cards, presets, this month's goal and what came in, the wall
//   GET  /donations/mine   the donor's own gifts with their status and the team's note
//   POST /donations        { amount, method, name?, message?, public, receipt: { data (base64) } }
//
// Admin side (inside the panel's guarded scope, see donationAdminRoutes):
//   GET  /admin/donations                 by status, with today / this week / this month (+ the period before)
//   GET  /admin/donations/:id/receipt
//   POST /admin/donations/:id/approve     { amount? }
//   POST /admin/donations/:id/reject      { reason }
//   POST /admin/donations/:id/public      { public }
//   POST /admin/donations/:id/reply       { text }
//   PUT  /admin/donation-settings         { enabled?, goal? }

import { createHash } from "node:crypto";
import type { FastifyBaseLogger, FastifyInstance, FastifyRequest } from "fastify";
import { z } from "zod";
import { requireUser } from "../auth/guard.js";
import type { UserRow } from "../auth/users.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { randomId } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import { PAY_METHODS, type AppSettings } from "../settings.js";
import type { TelegramApi } from "../auth/telegram.js";
import type { Config } from "../config.js";
import { fmtSom, RECEIPT_MAX_MB, receiptType } from "./payments.js";

/** Ready sums in söm; the add-in draws a small "what it buys" picture for each. */
export const DONATE_PRESETS = [5_000, 15_000, 30_000, 50_000, 100_000] as const;
export const DONATE_MIN = 1_000;
export const DONATE_MAX = 50_000_000;
/** The month's goal until the team sets its own. */
export const DONATE_GOAL = 3_000_000;
/** Receipts waiting for a check, per account. */
export const DONATE_MAX_PENDING = 3;
export const DONATE_NAME_MAX = 40;
export const DONATE_MESSAGE_MAX = 200;
/** How many gifts the supporters' wall shows. */
export const WALL_SIZE = 24;
const SETTINGS_KEY = "donations";
const BODY_LIMIT = Math.ceil((RECEIPT_MAX_MB * 1024 * 1024 * 4) / 3) + 64 * 1024;

const HOUR = 3_600_000;
const DAY = 24 * HOUR;
/** Tashkent is UTC+5 all year. */
const TZ = 5 * HOUR;

export type DonationStatus = "pending" | "approved" | "rejected";

export interface DonationRow {
  id: string;
  user_id: string | null;
  name: string | null;
  message: string | null;
  public: number;
  amount: number;
  method: string;
  card: string;
  receipt_mime: string;
  receipt_size: number;
  receipt_hash: string;
  status: DonationStatus;
  reason: string | null;
  reply: string | null;
  replied_at: string | null;
  created_at: string;
  reviewed_at: string | null;
}

export interface DonationSettings {
  enabled: boolean;
  goal: number;
}

/** The start of today, of this week (Monday) and of this month, Tashkent time. */
export function tashkentDayStart(now = new Date()): Date {
  const t = new Date(now.getTime() + TZ);
  return new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), t.getUTCDate()) - TZ);
}
export function tashkentWeekStart(now = new Date()): Date {
  const day = tashkentDayStart(now);
  const dow = (new Date(day.getTime() + TZ).getUTCDay() + 6) % 7; // Monday = 0
  return new Date(day.getTime() - dow * DAY);
}
export function tashkentMonthStart(now = new Date()): Date {
  const t = new Date(now.getTime() + TZ);
  return new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), 1) - TZ);
}

/** One line of plain text: no control characters, spaces squeezed. */
const clean = (s: unknown, max: number) =>
  String(s ?? "").replace(/[\u0000-\u001f\u007f]/g, " ").replace(/\s+/g, " ").trim().slice(0, max);
const esc = (s: unknown) => String(s ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c] as string);

/** The donor's own view of a gift. */
export const donationOut = (d: DonationRow) => ({
  id: d.id,
  amount: d.amount,
  method: d.method,
  name: d.name,
  message: d.message,
  public: !!d.public,
  status: d.status,
  reason: d.reason,
  reply: d.reply,
  repliedAt: d.replied_at,
  createdAt: d.created_at,
  reviewedAt: d.reviewed_at,
});

/** A gift on the public wall: no account, no card. */
export const wallOut = (d: Pick<DonationRow, "id" | "name" | "message" | "amount" | "reviewed_at" | "created_at">) => ({
  id: d.id,
  name: d.name,
  message: d.message,
  amount: d.amount,
  at: d.reviewed_at ?? d.created_at,
});

export class Donations {
  constructor(
    private readonly s: { db: Db; config: Config; telegram: TelegramApi | null; settings: AppSettings },
    private readonly log?: FastifyBaseLogger,
  ) {}

  private get db(): Db {
    return this.s.db;
  }

  settings(): DonationSettings {
    const v = this.s.settings.get<Partial<DonationSettings>>(SETTINGS_KEY) ?? {};
    return {
      enabled: v.enabled !== false,
      goal: Number.isInteger(v.goal) && (v.goal as number) > 0 ? (v.goal as number) : DONATE_GOAL,
    };
  }

  saveSettings(patch: Partial<DonationSettings>): DonationSettings {
    const next = { ...this.settings(), ...patch };
    this.s.settings.set(SETTINGS_KEY, next);
    return next;
  }

  byId(id: string): DonationRow | undefined {
    return this.db.prepare("SELECT * FROM donations WHERE id = ?").get(id) as DonationRow | undefined;
  }

  mine(userId: string, limit = 10): DonationRow[] {
    return this.db.prepare("SELECT * FROM donations WHERE user_id = ? ORDER BY created_at DESC LIMIT ?").all(userId, limit) as unknown as DonationRow[];
  }

  receipt(id: string): { data: Buffer; mime: string } | null {
    const row = this.db.prepare("SELECT r.data, d.receipt_mime AS mime FROM donation_receipts r JOIN donations d ON d.id = r.donation_id WHERE r.donation_id = ?")
      .get(id) as { data: Uint8Array; mime: string } | undefined;
    return row ? { data: Buffer.from(row.data), mime: row.mime } : null;
  }

  /** This month's goal and what came in (approved this month, Tashkent time), plus the wall. */
  publicInfo() {
    const since = tashkentMonthStart().toISOString();
    const month = this.db.prepare(`
      SELECT COALESCE(SUM(amount), 0) AS som, COUNT(*) AS n FROM donations
      WHERE status = 'approved' AND reviewed_at >= ?`).get(since) as { som: number; n: number };
    const all = this.db.prepare("SELECT COUNT(*) AS n FROM donations WHERE status = 'approved'").get() as { n: number };
    const wall = this.db.prepare(`
      SELECT id, name, message, amount, reviewed_at, created_at FROM donations
      WHERE status = 'approved' AND public = 1 ORDER BY reviewed_at DESC LIMIT ?`).all(WALL_SIZE) as unknown as DonationRow[];
    const settings = this.settings();
    return {
      enabled: settings.enabled,
      goal: { amount: settings.goal, raised: Number(month.som), supporters: Number(month.n), since },
      supporters: Number(all.n),
      wall: wall.map(wallOut),
    };
  }

  create(user: UserRow, input: {
    amount: number; method: string; card: { number: string; holder: string };
    name: string | null; message: string | null; isPublic: boolean; bytes: Buffer; mime: string;
  }): DonationRow {
    const pending = (this.db.prepare("SELECT COUNT(*) AS n FROM donations WHERE user_id = ? AND status = 'pending'").get(user.id) as { n: number }).n;
    if (pending >= DONATE_MAX_PENDING) throw new AppError("DONATE_PENDING", 429, { max: DONATE_MAX_PENDING });
    const hash = createHash("sha256").update(input.bytes).digest("hex");
    // The same file again — a double tap, or a receipt already sent for a payment or another gift.
    const used = this.db.prepare("SELECT 1 FROM donations WHERE receipt_hash = ? AND status <> 'rejected'").get(hash)
      ?? this.db.prepare("SELECT 1 FROM payments WHERE receipt_hash = ? AND status <> 'rejected'").get(hash);
    if (used) throw new AppError("RECEIPT_DUPLICATE", 409);
    const id = `don_${randomId(9)}`;
    tx(this.db, () => {
      this.db.prepare(`
        INSERT INTO donations (id, user_id, name, message, public, amount, method, card, receipt_mime, receipt_size, receipt_hash, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        id, user.id, input.name, input.message, input.isPublic ? 1 : 0, input.amount, input.method,
        JSON.stringify(input.card), input.mime, input.bytes.length, hash, nowIso(),
      );
      this.db.prepare("INSERT INTO donation_receipts (donation_id, data) VALUES (?, ?)").run(id, input.bytes);
    });
    const row = this.byId(id) as DonationRow;
    this.announce(row, user);
    return row;
  }

  /** Tell the team in Telegram (the payments chat), like a payment. */
  private announce(d: DonationRow, u: UserRow): void {
    const chat = this.s.settings.paymentsChat()?.id;
    if (!this.s.telegram || !chat) return;
    const text = [
      `💚 <b>Yangi donat</b> · ${esc(d.method.toUpperCase())}`,
      "",
      `<b>${fmtSom(d.amount)} soʻm</b>`,
      `👤 ${esc(d.name || u.name || u.email || u.phone || u.id)}`,
      d.message ? `💬 «${esc(d.message)}»` : null,
      "",
      "Chekni admin panelda tekshiring: Donatlar.",
    ].filter((x) => x !== null).join("\n");
    this.s.telegram.sendMessage(chat, text).catch((err: unknown) => this.log?.warn({ err }, "donations: telegram notify failed"));
  }

  /** Tell the donor, when their account is linked to Telegram. */
  private tellDonor(d: DonationRow, text: string): void {
    if (!d.user_id || !this.s.telegram) return;
    const u = this.db.prepare("SELECT telegram_id FROM users WHERE id = ?").get(d.user_id) as { telegram_id: string | null } | undefined;
    if (!u?.telegram_id) return;
    this.s.telegram.sendMessage(u.telegram_id, text).catch((err: unknown) => this.log?.warn({ err }, "donations: donor notify failed"));
  }

  /** Approve once; `amount` is the söm that really arrived, when it differs from what the donor said. */
  approve(id: string, amount?: number): DonationRow {
    const res = this.db.prepare(`
      UPDATE donations SET status = 'approved', reason = NULL, reviewed_at = ?, amount = COALESCE(?, amount)
      WHERE id = ? AND status = 'pending'`).run(nowIso(), amount ?? null, id);
    const d = this.byId(id);
    if (!d) throw new AppError("NOT_FOUND", 404);
    if (Number(res.changes) === 0) throw new AppError("NOT_PENDING", 409);
    this.tellDonor(d, [
      "💚 <b>Rahmat, siz haqiqiy homiysiz!</b>",
      "",
      `${fmtSom(d.amount)} soʻm yordamingiz tasdiqlandi${d.public ? " va ismingiz Homiylar devorida" : ""}. Siz bilan Qalamly yanada yaxshilanadi.`,
    ].join("\n"));
    return d;
  }

  reject(id: string, reason: string): DonationRow {
    const res = this.db.prepare("UPDATE donations SET status = 'rejected', reason = ?, reviewed_at = ? WHERE id = ? AND status = 'pending'")
      .run(reason, nowIso(), id);
    const d = this.byId(id);
    if (!d) throw new AppError("NOT_FOUND", 404);
    if (Number(res.changes) === 0) throw new AppError("NOT_PENDING", 409);
    this.tellDonor(d, `Donatingiz (${fmtSom(d.amount)} soʻm) tasdiqlanmadi.\nSabab: ${esc(reason)}`);
    return d;
  }

  setPublic(id: string, isPublic: boolean): DonationRow {
    const res = this.db.prepare("UPDATE donations SET public = ? WHERE id = ?").run(isPublic ? 1 : 0, id);
    if (Number(res.changes) === 0) throw new AppError("NOT_FOUND", 404);
    return this.byId(id) as DonationRow;
  }

  /** The team's thank-you note: kept on the gift (the add-in shows it) and sent in Telegram when linked. */
  reply(id: string, text: string): DonationRow {
    const d = this.byId(id);
    if (!d) throw new AppError("NOT_FOUND", 404);
    if (d.status === "rejected") throw new AppError("DONATION_REJECTED", 409);
    this.db.prepare("UPDATE donations SET reply = ?, replied_at = ? WHERE id = ?").run(text, nowIso(), id);
    this.tellDonor(d, `💚 <b>Qalamly jamoasidan tashakkurnoma</b>\n\n${esc(text)}`);
    return this.byId(id) as DonationRow;
  }

  /**
   * Approved söm by approval time (Tashkent): today, this week, this month, each with the period
   * before it up to the same moment, plus the last 14 days for a small chart.
   */
  periods(now = new Date()) {
    const day = tashkentDayStart(now);
    const week = tashkentWeekStart(now);
    const month = tashkentMonthStart(now);
    const prevMonth = tashkentMonthStart(new Date(month.getTime() - DAY));
    const span = now.getTime() - month.getTime();
    const end = new Date(now.getTime() + 1);
    const ranges: Record<string, [Date, Date]> = {
      day: [day, end],
      prevDay: [new Date(day.getTime() - DAY), new Date(now.getTime() - DAY)],
      week: [week, end],
      prevWeek: [new Date(week.getTime() - 7 * DAY), new Date(now.getTime() - 7 * DAY)],
      month: [month, end],
      // the same stretch of last month, no further than its end
      prevMonth: [prevMonth, new Date(Math.min(prevMonth.getTime() + span, month.getTime()))],
    };
    const since = new Date(Math.min(prevMonth.getTime(), day.getTime() - 13 * DAY, week.getTime() - 7 * DAY)).toISOString();
    const rows = this.db.prepare("SELECT reviewed_at AS at, amount FROM donations WHERE status = 'approved' AND reviewed_at >= ?")
      .all(since) as { at: string; amount: number }[];
    const out = Object.fromEntries(Object.keys(ranges).map((k) => [k, { n: 0, som: 0 }])) as Record<string, { n: number; som: number }>;
    const days = Array.from({ length: 14 }, (_, i) => ({ day: new Date(day.getTime() - (13 - i) * DAY + TZ).toISOString().slice(0, 10), som: 0, n: 0 }));
    for (const r of rows) {
      const t = Date.parse(r.at);
      for (const [k, [a, b]] of Object.entries(ranges)) {
        if (t >= a.getTime() && t < b.getTime()) {
          out[k]!.n += 1;
          out[k]!.som += r.amount;
        }
      }
      const i = Math.floor((t - (day.getTime() - 13 * DAY)) / DAY);
      if (i >= 0 && i < 14) {
        days[i]!.som += r.amount;
        days[i]!.n += 1;
      }
    }
    return { ...out, days } as Record<"day" | "prevDay" | "week" | "prevWeek" | "month" | "prevMonth", { n: number; som: number }> & {
      days: { day: string; som: number; n: number }[];
    };
  }
}

const donateBody = z.object({
  amount: z.number().int(),
  method: z.enum(PAY_METHODS),
  name: z.string().max(200).optional(),
  message: z.string().max(1000).optional(),
  public: z.boolean().default(true),
  receipt: z.object({ data: z.string().min(1).regex(/^[A-Za-z0-9+/]+={0,2}$/, "base64") }),
}).strict();

export async function donationRoutes(app: FastifyInstance, s: Services) {
  app.get("/donations", async (_req, reply) => {
    reply.header("cache-control", "public, max-age=20");
    return {
      ...s.donations.publicInfo(),
      methods: s.settings.liveCards(),
      presets: DONATE_PRESETS,
      min: DONATE_MIN,
      max: DONATE_MAX,
      receiptMaxMb: RECEIPT_MAX_MB,
    };
  });

  app.get("/donations/mine", async (req) => {
    const user = await requireUser(s, req);
    return { donations: s.donations.mine(user.id).map(donationOut) };
  });

  app.post("/donations", {
    bodyLimit: BODY_LIMIT,
    config: { rateLimit: { max: 6, timeWindow: "10 minutes" } },
  }, async (req, reply) => {
    const user = await requireUser(s, req);
    const body = parseBody(donateBody, req.body);
    if (!s.donations.settings().enabled) throw new AppError("DONATE_OFF", 403);
    if (body.amount < DONATE_MIN || body.amount > DONATE_MAX) {
      throw new AppError("DONATE_RANGE", 400, { min: fmtSom(DONATE_MIN), max: fmtSom(DONATE_MAX) });
    }
    const card = s.settings.liveCards().find((c) => c.id === body.method);
    if (!card) throw new AppError("PAY_METHOD_OFF", 400);
    const bytes = Buffer.from(body.receipt.data, "base64");
    if (bytes.length > RECEIPT_MAX_MB * 1024 * 1024) throw new AppError("RECEIPT_TOO_BIG", 413, { mb: RECEIPT_MAX_MB });
    const type = receiptType(bytes);
    if (!type) throw new AppError("RECEIPT_TYPE", 415);
    const donation = s.donations.create(user, {
      amount: body.amount,
      method: card.id,
      card: { number: card.number, holder: card.holder },
      name: clean(body.name, DONATE_NAME_MAX) || clean(user.name, DONATE_NAME_MAX) || null,
      message: clean(body.message, DONATE_MESSAGE_MAX) || null,
      isPublic: body.public,
      bytes,
      mime: type.mime,
    });
    reply.code(201);
    return { donation: donationOut(donation) };
  });
}

const listQuery = z.object({
  status: z.enum(["pending", "approved", "rejected", "all"]).default("pending"),
  page: z.coerce.number().int().min(1).max(100_000).default(1),
  limit: z.coerce.number().int().min(1).max(100).default(30),
});

type Audit = (req: FastifyRequest, action: string, userId: string | null, detail?: unknown) => void;

/** Registered inside the admin panel's guarded scope (admin/routes.ts). */
export async function donationAdminRoutes(a: FastifyInstance, s: Services, audit: Audit) {
  a.get("/donations", async (req) => {
    const q = parseBody(listQuery, req.query);
    const w = q.status === "all" ? "" : "WHERE d.status = ?";
    const args = q.status === "all" ? [] : [q.status];
    const total = (s.db.prepare(`SELECT COUNT(*) AS n FROM donations d ${w}`).get(...args) as { n: number }).n;
    const rows = s.db.prepare(`
      SELECT d.*, u.name AS user_name, u.email AS user_email, u.phone AS user_phone, u.avatar_url AS user_avatar,
             u.telegram_id AS user_telegram
      FROM donations d LEFT JOIN users u ON u.id = d.user_id ${w}
      ORDER BY ${q.status === "pending" ? "d.created_at ASC" : "d.created_at DESC"} LIMIT ? OFFSET ?`)
      .all(...args, q.limit, (q.page - 1) * q.limit) as unknown as (DonationRow & {
        user_name: string | null; user_email: string | null; user_phone: string | null; user_avatar: string | null; user_telegram: string | null;
      })[];
    const counts = { pending: 0, approved: 0, rejected: 0 };
    const amounts = { pending: 0, approved: 0, rejected: 0 };
    for (const r of s.db.prepare("SELECT status, COUNT(*) AS n, COALESCE(SUM(amount), 0) AS som FROM donations GROUP BY status").all() as { status: DonationStatus; n: number; som: number }[]) {
      counts[r.status] = Number(r.n);
      amounts[r.status] = Number(r.som);
    }
    return {
      total, page: q.page, limit: q.limit, counts, amounts,
      periods: s.donations.periods(),
      settings: s.donations.settings(),
      items: rows.map((r) => ({
        ...donationOut(r),
        card: JSON.parse(r.card) as { number: string; holder: string },
        receiptMime: r.receipt_mime,
        receiptSize: r.receipt_size,
        user: r.user_id
          ? { id: r.user_id, name: r.user_name, email: r.user_email, phone: r.user_phone, avatarUrl: r.user_avatar, telegram: !!r.user_telegram }
          : null,
      })),
    };
  });

  a.get<{ Params: { id: string } }>("/donations/:id/receipt", async (req, reply) => {
    const file = s.donations.receipt(req.params.id);
    if (!file) throw new AppError("NOT_FOUND", 404);
    return reply.header("content-type", file.mime).header("content-disposition", "inline").send(file.data);
  });

  a.post<{ Params: { id: string } }>("/donations/:id/approve", async (req) => {
    const { amount } = parseBody(z.object({ amount: z.number().int().min(1).max(DONATE_MAX).optional() }).strict(), req.body ?? {});
    const before = s.donations.byId(req.params.id);
    const d = s.donations.approve(req.params.id, amount);
    audit(req, "donation.approve", d.user_id, { donation: d.id, amount: d.amount, said: before?.amount !== d.amount ? before?.amount : undefined });
    return { donation: donationOut(d) };
  });

  a.post<{ Params: { id: string } }>("/donations/:id/reject", async (req) => {
    const { reason } = parseBody(z.object({ reason: z.string().trim().min(2).max(300) }).strict(), req.body);
    const d = s.donations.reject(req.params.id, reason);
    audit(req, "donation.reject", d.user_id, { donation: d.id, amount: d.amount, reason });
    return { donation: donationOut(d) };
  });

  a.post<{ Params: { id: string } }>("/donations/:id/public", async (req) => {
    const body = parseBody(z.object({ public: z.boolean() }).strict(), req.body);
    const d = s.donations.setPublic(req.params.id, body.public);
    audit(req, body.public ? "donation.show" : "donation.hide", d.user_id, { donation: d.id });
    return { donation: donationOut(d) };
  });

  a.post<{ Params: { id: string } }>("/donations/:id/reply", async (req) => {
    const { text } = parseBody(z.object({ text: z.string().trim().min(2).max(1500) }).strict(), req.body);
    const d = s.donations.reply(req.params.id, text);
    audit(req, "donation.reply", d.user_id, { donation: d.id });
    return { donation: donationOut(d) };
  });

  a.put("/donation-settings", async (req) => {
    const body = parseBody(z.object({
      enabled: z.boolean().optional(),
      goal: z.number().int().min(10_000).max(10_000_000_000).optional(),
    }).strict(), req.body);
    const before = s.donations.settings();
    const settings = s.donations.saveSettings(body);
    audit(req, "settings.donations", null, { from: before, to: settings });
    return { settings };
  });
}
