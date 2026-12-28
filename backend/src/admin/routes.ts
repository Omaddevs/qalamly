// Admin panel API under /admin. Everything but /admin/login needs the admin cookie (admin/auth.ts).
// Every change to an account is written to admin_audit, so the panel can show who changed what.

import { aiKeyWatch } from "../ai/keyWatch.js";
import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import { z } from "zod";
import { normalizePhone, parseLogin, planOf, type UserRow } from "../auth/users.js";
import { downloadStats } from "../downloads/downloads.js";
import { donationAdminRoutes } from "../billing/donations.js";
import { inboxAdminRoutes } from "../inbox/routes.js";
import { checkOut, paymentOut, type PaymentRow } from "../billing/payments.js";
import { readCheckSettings, saveCheckSettings } from "../billing/check.js";
import { PERIOD_DAYS, periodPlans, PRODUCTS, TIERS, UNIT_COST_SOM } from "../billing/products.js";
import { PAY_METHODS, digits } from "../settings.js";
import { nowIso, tx } from "../db.js";
import { AppError } from "../errors.js";
import { hashPassword } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import { AdminGate } from "./auth.js";
import { adminUser, dayOf, listUsers, overview, PLATFORM_KEYS, USER_FILTERS, USER_SORTS, userStats } from "./stats.js";

const DAY_MS = 24 * 3600_000;

const listQuery = z.object({
  q: z.string().trim().max(120).default(""),
  filter: z.enum(USER_FILTERS).default("all"),
  method: z.enum(["", "google", "telegram", "password"]).default(""),
  app: z.enum(["", ...PRODUCTS]).default(""),
  platform: z.enum(["", ...PLATFORM_KEYS]).default(""),
  sort: z.enum(USER_SORTS).default("created"),
  page: z.coerce.number().int().min(1).max(100_000).default(1),
  limit: z.coerce.number().int().min(1).max(200).default(25),
});

const profileBody = z.object({
  name: z.string().trim().max(80).nullable().optional(),
  email: z.string().trim().max(254).nullable().optional(),
  phone: z.string().trim().max(40).nullable().optional(),
  note: z.string().trim().max(2000).nullable().optional(),
  dailyUnits: z.number().int().min(0).max(1_000_000).nullable().optional(),
  /** Devices per paid app for this account: null the default, 0 no limit. */
  deviceLimit: z.number().int().min(0).max(10).nullable().optional(),
}).strict();

/** An app's subscription, by hand: add months (with their units), set it exactly, or end it. */
const subBody = z.discriminatedUnion("action", [
  z.object({
    action: z.literal("add"), product: z.enum(PRODUCTS), tier: z.enum(TIERS).default("basic"),
    months: z.number().int().min(1).max(36),
  }).strict(),
  z.object({
    action: z.literal("set"), product: z.enum(PRODUCTS),
    expiresAt: z.iso.datetime({ offset: true }),
    units: z.number().int().min(0).max(10_000_000),
  }).strict(),
  z.object({ action: z.literal("end"), product: z.enum(PRODUCTS) }).strict(),
]);

const tierBody = z.object({
  price: z.number().int().min(0).max(100_000_000),
  monthlyUnits: z.number().int().min(0).max(1_000_000),
}).strict();
const planBody = z.object({
  tiers: z.object({ basic: tierBody, standard: tierBody, pro: tierBody }).strict(),
  freeWeekly: z.number().int().min(0).max(1_000_000),
}).strict();
const plansBody = z.object(Object.fromEntries(PRODUCTS.map((p) => [p, planBody])) as Record<(typeof PRODUCTS)[number], typeof planBody>).strict();

const cardsBody = z.object(Object.fromEntries(PAY_METHODS.map((m) => [m, z.object({
  number: z.string().max(40).refine((v) => !digits(v) || digits(v).length === 16, "16 digits"),
  holder: z.string().trim().max(80),
  enabled: z.boolean(),
}).strict().optional()])) as Record<(typeof PAY_METHODS)[number], z.ZodOptional<z.ZodObject<{ number: z.ZodString; holder: z.ZodString; enabled: z.ZodBoolean }>>>).strict();

const payQuery = z.object({
  status: z.enum(["pending", "approved", "rejected", "all"]).default("pending"),
  page: z.coerce.number().int().min(1).max(100_000).default(1),
  limit: z.coerce.number().int().min(1).max(100).default(30),
  user: z.string().max(40).optional(),
});

const createBody = z.object({
  login: z.string().max(254),
  password: z.string().min(8).max(200).optional(),
  name: z.string().trim().max(80).optional(),
  /** Apps to subscribe at once, each for `months` (with their monthly units). */
  products: z.array(z.enum(PRODUCTS)).max(PRODUCTS.length).default([]),
  tier: z.enum(TIERS).default("basic"),
  months: z.number().int().min(1).max(36).default(1),
}).strict();

/** The ways this account can still sign in. */
function signInMethods(u: Pick<UserRow, "google_sub" | "telegram_id" | "password_hash" | "email" | "phone">): string[] {
  const out: string[] = [];
  if (u.google_sub) out.push("google");
  if (u.telegram_id && u.phone) out.push("telegram");
  if (u.password_hash && (u.email || u.phone)) out.push("password");
  return out;
}

const csvCell = (v: unknown) => {
  const s = v == null ? "" : String(v);
  // A leading = + - @ would run as a formula in Excel.
  const safe = /^[=+\-@\t\r]/.test(s) ? `'${s}` : s;
  return /[",\n\r;]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
};

export async function adminRoutes(app: FastifyInstance, s: Services) {
  const gate = new AdminGate(s);
  // Requests that change something must come from the panel's own origin (on top of SameSite=Strict).
  const allowedOrigins = new Set([...s.config.corsOrigins, new URL(s.config.publicUrl).origin]);

  const audit = (req: FastifyRequest, action: string, userId: string | null, detail?: unknown) => {
    s.db.prepare("INSERT INTO admin_audit (at, action, user_id, detail, ip) VALUES (?, ?, ?, ?, ?)")
      .run(nowIso(), action, userId, detail === undefined ? null : JSON.stringify(detail), req.ip);
  };
  /** End every session and make every access token already issued invalid. */
  const endSessions = (userId: string) => {
    s.sessions.revokeAll(userId, "admin");
    s.db.prepare("UPDATE users SET tokens_after = ? WHERE id = ?").run(Math.floor(Date.now() / 1000), userId);
  };
  const userOr404 = (id: string): UserRow => {
    const u = s.users.byId(id);
    if (!u) throw new AppError("NOT_FOUND", 404);
    return u;
  };
  const view = (u: UserRow) => adminUser(u, s.subs.all(u.id));
  const subsSnapshot = (userId: string) => Object.fromEntries(s.subs.all(userId).map((r) => [r.product, { expiresAt: r.expires_at, units: r.units_left }]));

  await app.register(async (admin) => {
    admin.addHook("onRequest", async (req, reply) => {
      reply.header("cache-control", "no-store");
      if (req.method !== "GET" && req.method !== "HEAD" && req.method !== "OPTIONS") {
        const origin = req.headers.origin;
        if (origin && !allowedOrigins.has(origin)) throw new AppError("FORBIDDEN", 403);
      }
    });

    admin.post("/login", { config: { rateLimit: { max: 8, timeWindow: "1 minute" } } }, async (req, reply) => {
      const body = parseBody(z.object({ password: z.string().min(1).max(200) }), req.body);
      try {
        await gate.login(body.password, reply);
      } catch (err) {
        if (err instanceof AppError && err.code === "ADMIN_BAD_PASSWORD") req.log.warn({ ip: req.ip }, "admin: wrong password");
        throw err;
      }
      audit(req, "admin.login", null);
      return { ok: true };
    });

    admin.post("/logout", async (_req, reply) => {
      gate.logout(reply);
      return { ok: true };
    });

    // Everything below needs the admin session.
    await admin.register(async (a) => {
      a.addHook("onRequest", async (req) => {
        await gate.require(req);
      });

      a.get("/me", async (req) => {
        const session = await gate.require(req);
        return { ok: true, ...session };
      });

      a.post("/password", { config: { rateLimit: { max: 5, timeWindow: "1 minute" } } }, async (req, reply) => {
        const body = parseBody(z.object({ current: z.string().max(200), next: z.string().max(200) }), req.body);
        await gate.changePassword(body.current, body.next, reply);
        audit(req, "admin.password", null);
        return { ok: true };
      });

      /* ───────── dashboard ───────── */

      a.get("/overview", async (req) => {
        const { days } = parseBody(z.object({ days: z.coerce.number().int().min(1).max(365).default(30) }), req.query);
        return overview(s.db, days, { usdRate: s.settings.economics().usdRate, freeBudget: s.quota.freeBudget() });
      });

      a.get("/downloads", async (req) => {
        const { days } = parseBody(z.object({ days: z.coerce.number().int().min(1).max(365).default(30) }), req.query);
        return downloadStats(s.db, days);
      });

      /* ───────── accounts ───────── */

      a.get("/users", async (req) => listUsers(s.db, parseBody(listQuery, req.query)));

      a.get("/users/stats", async (req) => {
        const { days } = parseBody(z.object({ days: z.coerce.number().int().min(1).max(365).default(30) }), req.query);
        return userStats(s.db, days);
      });

      a.get("/users.csv", async (req, reply: FastifyReply) => {
        const q = parseBody(listQuery.omit({ page: true, limit: true }), req.query);
        const rows = listUsers(s.db, { ...q, page: 1, limit: 100_000 }).items;
        const head = ["id", "name", "email", "phone", "plan", "word_until", "excel_until", "google", "telegram", "password",
          "blocked", "daily_limit", "units_today", "units_30d", "requests_30d", "created_at", "last_seen_at", "note",
          "signup_method", "first_app", "first_platform", "last_app", "last_platform", "office_version", "os", "browser",
          "country", "timezone", "signup_ip"];
        const lines = rows.map((u) => [
          u.id, u.name, u.email, u.phone, u.plan, u.subscriptions.word?.active ? u.subscriptions.word.expiresAt : "",
          u.subscriptions.excel?.active ? u.subscriptions.excel.expiresAt : "", u.linked.google ? 1 : 0, u.linked.telegram ? 1 : 0,
          u.linked.password ? 1 : 0, u.blocked ? 1 : 0, u.dailyUnits, u.unitsToday, u.units30, u.requests30,
          u.createdAt, u.lastSeenAt, u.note,
          u.signup.method, u.signup.app, u.signup.platform, u.env.app, u.env.platform, u.env.officeVersion, u.signup.os,
          u.signup.browser, u.env.country, u.env.timezone, u.signup.ip,
        ].map(csvCell).join(","));
        audit(req, "users.export", null, { rows: rows.length, filter: q.filter, q: q.q || undefined });
        return reply
          .header("content-type", "text/csv; charset=utf-8")
          .header("content-disposition", `attachment; filename="qalamly-users-${dayOf(Date.now())}.csv"`)
          .send(`﻿${[head.join(","), ...lines].join("\r\n")}\r\n`);
      });

      a.post("/users", async (req) => {
        const body = parseBody(createBody, req.body);
        const login = parseLogin(body.login);
        if (s.users.byLogin(login)) throw new AppError("ACCOUNT_EXISTS", 409);
        const user = s.users.create({
          [login.kind]: login.value,
          name: body.name || null,
          password_hash: body.password ? await hashPassword(body.password) : null,
        }, { method: "admin" });
        const plans = s.settings.plans();
        for (const p of body.products) s.subs.extend(user.id, p, PERIOD_DAYS * body.months, plans[p].tiers[body.tier].monthlyUnits * body.months);
        audit(req, "user.create", user.id, {
          login: login.value, products: body.products,
          months: body.products.length ? body.months : undefined, tier: body.products.length ? body.tier : undefined,
        });
        return { user: view(userOr404(user.id)) };
      });

      a.get<{ Params: { id: string } }>("/users/:id", async (req) => {
        const u = userOr404(req.params.id);
        const from = dayOf(Date.now() - 59 * DAY_MS);
        const usage = s.db.prepare(`
          SELECT day, requests, units, input_tokens AS inputTokens, output_tokens AS outputTokens
          FROM usage WHERE user_id = ? AND day >= ? ORDER BY day`).all(u.id, from);
        const allTime = s.db.prepare(`
          SELECT COALESCE(SUM(requests), 0) AS requests, COALESCE(SUM(units), 0) AS units,
                 COALESCE(SUM(input_tokens), 0) AS inputTokens, COALESCE(SUM(output_tokens), 0) AS outputTokens,
                 COUNT(*) AS days, MIN(day) AS firstDay, MAX(day) AS lastDay
          FROM usage WHERE user_id = ?`).get(u.id);
        const sessions = s.devices.live(u.id).slice(0, 50).map((r) => ({
          family: r.family, userAgent: r.user_agent, ip: r.ip, app: r.app, platform: r.platform,
          device: r.device_id ? r.device_id.slice(0, 6) : null,
          lastUsedAt: r.last_used_at ?? r.created_at, expiresAt: r.expires_at, startedAt: r.started_at,
        }));
        const rules = s.settings.devices();
        const devices = {
          default: rules.limit,
          override: u.device_limit,
          limits: Object.fromEntries(PRODUCTS.map((p) => [p, s.devices.limitFor(u, p)])),
          swaps: s.devices.swaps(u.id),
          log: s.devices.swapLog(u.id),
        };
        const log = s.db.prepare("SELECT id, at, action, detail, ip FROM admin_audit WHERE user_id = ? ORDER BY id DESC LIMIT 50").all(u.id);
        const apps = s.db.prepare(`
          SELECT product, SUM(requests) AS requests, SUM(units) AS units, MIN(day) AS firstDay, MAX(day) AS lastDay
          FROM product_usage WHERE user_id = ? GROUP BY product`).all(u.id);
        const history = s.db.prepare(`
          SELECT app, kind, COUNT(*) AS n FROM history_items WHERE user_id = ? AND data IS NOT NULL GROUP BY app, kind`).all(u.id);
        return {
          user: view(u),
          quota: s.quota.state(u),
          plans: s.settings.plans(),
          payments: (s.db.prepare("SELECT * FROM payments WHERE user_id = ? ORDER BY created_at DESC LIMIT 20").all(u.id) as unknown as PaymentRow[]).map(paymentOut),
          methods: signInMethods(u),
          usage,
          allTime,
          sessions,
          devices,
          apps,
          history,
          historyOn: !u.history_off,
          canMessage: !!(s.telegram && u.telegram_id),
          audit: (log as { detail: string | null }[]).map((r) => ({ ...r, detail: r.detail ? JSON.parse(r.detail) : null })),
        };
      });

      a.patch<{ Params: { id: string } }>("/users/:id", async (req) => {
        const u = userOr404(req.params.id);
        const body = parseBody(profileBody, req.body);
        const next: Partial<UserRow> = {};
        if (body.name !== undefined) next.name = body.name || null;
        if (body.note !== undefined) next.admin_note = body.note || null;
        if (body.dailyUnits !== undefined) next.daily_units = body.dailyUnits;
        if (body.deviceLimit !== undefined) next.device_limit = body.deviceLimit;
        if (body.email !== undefined) {
          if (!body.email) next.email = null;
          else {
            const login = parseLogin(body.email);
            if (login.kind !== "email") throw new AppError("BAD_LOGIN", 400);
            const other = s.users.byLogin(login);
            if (other && other.id !== u.id) throw new AppError("LOGIN_TAKEN", 409, { login: "email" });
            next.email = login.value;
          }
        }
        if (body.phone !== undefined) {
          if (!body.phone) next.phone = null;
          else {
            const phone = normalizePhone(body.phone);
            if (!phone) throw new AppError("BAD_PHONE", 400);
            const other = s.users.byLogin({ kind: "phone", value: phone });
            if (other && other.id !== u.id) throw new AppError("LOGIN_TAKEN", 409, { login: "telefon" });
            next.phone = phone;
          }
        }
        if (("email" in next || "phone" in next) && !signInMethods({ ...u, ...next }).length) {
          throw new AppError("LAST_LOGIN_METHOD", 400);
        }
        const cols = Object.keys(next) as (keyof UserRow)[];
        if (cols.length) {
          s.db.prepare(`UPDATE users SET ${cols.map((c) => `${c} = ?`).join(", ")}, updated_at = ? WHERE id = ?`)
            .run(...cols.map((c) => next[c] as string | number | null), nowIso(), u.id);
          const changed: Record<string, unknown> = {};
          for (const c of cols) changed[c] = { from: u[c], to: next[c] };
          audit(req, "user.update", u.id, changed);
        }
        return { user: view(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/subscription", async (req) => {
        const u = userOr404(req.params.id);
        const body = parseBody(subBody, req.body);
        const before = subsSnapshot(u.id)[body.product] ?? null;
        if (body.action === "add") {
          const units = s.settings.plans()[body.product].tiers[body.tier].monthlyUnits * body.months;
          s.subs.extend(u.id, body.product, PERIOD_DAYS * body.months, units);
        } else if (body.action === "set") {
          s.subs.set(u.id, body.product, new Date(body.expiresAt).toISOString(), body.units);
        } else {
          s.subs.end(u.id, body.product);
        }
        audit(req, "user.plan", u.id, {
          product: body.product, action: body.action,
          months: body.action === "add" ? body.months : undefined, tier: body.action === "add" ? body.tier : undefined,
          from: before, to: subsSnapshot(u.id)[body.product] ?? null,
        });
        return { user: view(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/password", async (req) => {
        const u = userOr404(req.params.id);
        const body = parseBody(z.object({ password: z.string().min(8).max(200), signOut: z.boolean().default(true) }), req.body);
        if (!u.email && !u.phone) throw new AppError("BAD_LOGIN", 400);
        s.db.prepare("UPDATE users SET password_hash = ?, updated_at = ? WHERE id = ?").run(await hashPassword(body.password), nowIso(), u.id);
        if (body.signOut) endSessions(u.id);
        audit(req, "user.password", u.id, { signOut: body.signOut });
        return { user: view(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/unlink", async (req) => {
        const u = userOr404(req.params.id);
        const { method } = parseBody(z.object({ method: z.enum(["google", "telegram", "password"]) }), req.body);
        const col = method === "google" ? "google_sub" : method === "telegram" ? "telegram_id" : "password_hash";
        if (!signInMethods({ ...u, [col]: null }).length) throw new AppError("LAST_LOGIN_METHOD", 400);
        s.db.prepare(`UPDATE users SET ${col} = NULL, updated_at = ? WHERE id = ?`).run(nowIso(), u.id);
        audit(req, "user.unlink", u.id, { method });
        return { user: view(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/block", async (req) => {
        const u = userOr404(req.params.id);
        const { reason } = parseBody(z.object({ reason: z.string().trim().max(300).default("") }), req.body);
        tx(s.db, () => {
          s.db.prepare("UPDATE users SET blocked_at = ?, blocked_reason = ?, updated_at = ? WHERE id = ?").run(nowIso(), reason || null, nowIso(), u.id);
          endSessions(u.id);
        });
        audit(req, "user.block", u.id, { reason: reason || undefined });
        return { user: view(userOr404(u.id)) };
      });

      a.delete<{ Params: { id: string } }>("/users/:id/block", async (req) => {
        const u = userOr404(req.params.id);
        s.db.prepare("UPDATE users SET blocked_at = NULL, blocked_reason = NULL, updated_at = ? WHERE id = ?").run(nowIso(), u.id);
        audit(req, "user.unblock", u.id);
        return { user: view(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/logout", async (req) => {
        const u = userOr404(req.params.id);
        endSessions(u.id);
        audit(req, "user.logout", u.id);
        return { ok: true };
      });

      a.delete<{ Params: { id: string; family: string } }>("/users/:id/sessions/:family", async (req) => {
        const u = userOr404(req.params.id);
        // "removed": the add-in tells the person this device was signed out of the account.
        const res = s.db.prepare("UPDATE sessions SET revoked_at = ?, revoked_reason = 'removed' WHERE user_id = ? AND family = ? AND revoked_at IS NULL")
          .run(nowIso(), u.id, req.params.family);
        if (Number(res.changes) === 0) throw new AppError("NOT_FOUND", 404);
        audit(req, "user.session_end", u.id);
        return { ok: true };
      });

      a.delete<{ Params: { id: string } }>("/users/:id/device-swaps", async (req) => {
        const u = userOr404(req.params.id);
        const removed = s.devices.resetSwaps(u.id);
        audit(req, "user.device_swaps_reset", u.id, { removed });
        return { swaps: s.devices.swaps(u.id) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/message", { config: { rateLimit: { max: 20, timeWindow: "1 minute" } } }, async (req) => {
        const u = userOr404(req.params.id);
        const { text } = parseBody(z.object({ text: z.string().trim().min(1).max(3500) }), req.body);
        if (!s.telegram) throw new AppError("TG_NOT_CONFIGURED", 503);
        if (!u.telegram_id) throw new AppError("NO_TELEGRAM", 400);
        const html = text.replace(/[&<>]/g, (c) => (c === "&" ? "&amp;" : c === "<" ? "&lt;" : "&gt;"));
        try {
          await s.telegram.sendMessage(u.telegram_id, `✉️ <b>Qalamly</b>\n\n${html}`);
        } catch (err) {
          req.log.warn({ err }, "admin: telegram message failed");
          throw new AppError("TG_SEND_FAILED", 502);
        }
        audit(req, "user.message", u.id, { text });
        return { ok: true };
      });

      a.post<{ Params: { id: string } }>("/users/:id/reset-usage", async (req) => {
        const u = userOr404(req.params.id);
        const before = s.quota.state(u).used;
        s.quota.resetWeek(u.id);
        audit(req, "user.reset_usage", u.id, { used: before });
        return { quota: s.quota.state(u) };
      });

      a.delete<{ Params: { id: string } }>("/users/:id", async (req) => {
        const u = userOr404(req.params.id);
        const { confirm } = parseBody(z.object({ confirm: z.string() }), req.body);
        if (confirm !== u.id) throw new AppError("VALIDATION", 400, { details: "confirm" });
        s.db.prepare("DELETE FROM users WHERE id = ?").run(u.id);
        if (u.telegram_id) s.db.prepare("DELETE FROM bot_users WHERE telegram_id = ?").run(u.telegram_id);
        audit(req, "user.delete", u.id, { name: u.name, email: u.email, phone: u.phone, plan: planOf(s.subs.all(u.id)).plan });
        return { ok: true };
      });

      /* ───────── payments ───────── */

      a.get("/payments", async (req) => {
        const q = parseBody(payQuery, req.query);
        const where: string[] = [];
        const args: string[] = [];
        if (q.status !== "all") { where.push("p.status = ?"); args.push(q.status); }
        if (q.user) { where.push("p.user_id = ?"); args.push(q.user); }
        const w = where.length ? `WHERE ${where.join(" AND ")}` : "";
        const total = (s.db.prepare(`SELECT COUNT(*) AS n FROM payments p ${w}`).get(...args) as { n: number }).n;
        const rows = s.db.prepare(`
          SELECT p.*, u.name AS user_name, u.email AS user_email, u.phone AS user_phone, u.avatar_url AS user_avatar
          FROM payments p JOIN users u ON u.id = p.user_id ${w}
          ORDER BY ${q.status === "pending" ? "p.created_at ASC" : "p.created_at DESC"} LIMIT ? OFFSET ?`)
          .all(...args, q.limit, (q.page - 1) * q.limit) as unknown as (PaymentRow & { user_name: string | null; user_email: string | null; user_phone: string | null; user_avatar: string | null })[];
        const counts = Object.fromEntries((s.db.prepare("SELECT status, COUNT(*) AS n FROM payments GROUP BY status").all() as { status: string; n: number }[])
          .map((r) => [r.status, r.n]));
        return {
          total, page: q.page, limit: q.limit, counts,
          items: rows.map((r) => ({
            ...paymentOut(r),
            check: checkOut(r),
            receiptMime: r.receipt_mime,
            receiptSize: r.receipt_size,
            user: { id: r.user_id, name: r.user_name, email: r.user_email, phone: r.user_phone, avatarUrl: r.user_avatar },
          })),
        };
      });

      a.get<{ Params: { id: string } }>("/payments/:id/receipt", async (req, reply) => {
        const file = s.payments.receipt(req.params.id);
        if (!file) throw new AppError("NOT_FOUND", 404);
        return reply.header("content-type", file.mime).header("content-disposition", "inline").send(file.data);
      });

      a.post<{ Params: { id: string } }>("/payments/:id/approve", async (req) => {
        const { force } = parseBody(z.object({ force: z.boolean().optional() }).strict(), req.body ?? {});
        const p = s.payments.approve(req.params.id, "admin", !!force);
        audit(req, "payment.approve", p.user_id, {
          payment: p.id, product: p.product, tier: p.tier, amount: p.pay_amount, units: p.units, days: p.days, ...(force ? { force: true } : {}),
        });
        return { payment: paymentOut(s.payments.byId(p.id) as PaymentRow) };
      });

      a.post<{ Params: { id: string } }>("/payments/:id/reject", async (req) => {
        const { reason } = parseBody(z.object({ reason: z.string().trim().min(2).max(300) }), req.body);
        const p = s.payments.reject(req.params.id, reason);
        audit(req, "payment.reject", p.user_id, { payment: p.id, product: p.product, reason });
        return { payment: paymentOut(p) };
      });

      // Take back an approved payment (usually one the AI check approved by itself).
      a.post<{ Params: { id: string } }>("/payments/:id/revoke", async (req) => {
        const { reason } = parseBody(z.object({ reason: z.string().trim().min(2).max(300) }), req.body);
        const p = s.payments.revoke(req.params.id, reason);
        audit(req, "payment.revoke", p.user_id, { payment: p.id, product: p.product, decidedBy: s.payments.byId(p.id)?.decided_by, reason, units: p.units, days: p.days });
        return { payment: paymentOut(p) };
      });

      // Read the receipt with the AI again (never approves by itself).
      a.post<{ Params: { id: string } }>("/payments/:id/recheck", { config: { rateLimit: { max: 20, timeWindow: "1 minute" } } }, async (req) => {
        if (!s.payments.byId(req.params.id)) throw new AppError("NOT_FOUND", 404);
        if (!s.paymentCheck.enabled) throw new AppError("AI_NOT_CONFIGURED", 503);
        const res = await s.paymentCheck.recheck(req.params.id);
        return { payment: res ? { ...paymentOut(res.p), check: res.result } : null };
      });

      /* ───────── donations ───────── */

      await donationAdminRoutes(a, s, audit);

      /* ───────── notifications & support ───────── */

      await inboxAdminRoutes(a, s, audit);

      /* ───────── log ───────── */

      a.get("/audit", async (req) => {
        const q = parseBody(z.object({
          page: z.coerce.number().int().min(1).max(100_000).default(1),
          limit: z.coerce.number().int().min(1).max(200).default(50),
          action: z.string().max(40).default(""),
        }), req.query);
        const where = q.action ? "WHERE a.action LIKE ?" : "";
        const args = q.action ? [`${q.action.replace(/[%_]/g, "")}%`] : [];
        const total = (s.db.prepare(`SELECT COUNT(*) AS n FROM admin_audit a ${where}`).get(...args) as { n: number }).n;
        const rows = s.db.prepare(`
          SELECT a.id, a.at, a.action, a.user_id AS userId, a.detail, a.ip, u.name AS userName, u.email AS userEmail, u.phone AS userPhone
          FROM admin_audit a LEFT JOIN users u ON u.id = a.user_id ${where}
          ORDER BY a.id DESC LIMIT ? OFFSET ?`).all(...args, q.limit, (q.page - 1) * q.limit) as { detail: string | null }[];
        return { total, page: q.page, limit: q.limit, items: rows.map((r) => ({ ...r, detail: r.detail ? JSON.parse(r.detail) : null })) };
      });

      /* ───────── settings ───────── */

      /** The three-month and yearly prices that follow from the saved monthly ones. */
      const periods = () => {
        const plans = s.settings.plans();
        return Object.fromEntries(PRODUCTS.map((p) => [p, Object.fromEntries(TIERS.map((t) => [t, periodPlans(plans[p].tiers[t])]))]));
      };

      a.get("/settings", async () => {
        const auth = s.settings.get<{ changedAt?: string }>("admin_auth");
        return {
          plans: s.settings.plans(),
          defaultPlans: s.settings.defaultPlans(),
          periods: periods(),
          devices: s.settings.devices(),
          economics: s.settings.economics(),
          unitCost: UNIT_COST_SOM,
          periodDays: PERIOD_DAYS,
          cards: s.settings.cards(),
          check: { ...readCheckSettings(s.settings), model: s.config.RECEIPT_MODEL, available: !!s.config.ANTHROPIC_API_KEY },
          features: {
            ai: !!s.ai && !aiKeyWatch.problem, aiKeyRefused: aiKeyWatch.refused, aiProblem: aiKeyWatch.problem, model: s.config.ANTHROPIC_MODEL, telegram: !!s.telegram,
            google: !!(s.config.GOOGLE_CLIENT_ID && s.config.GOOGLE_CLIENT_SECRET),
            paymentsChat: !!(s.telegram && s.settings.paymentsChat()),
          },
          server: { publicUrl: s.config.publicUrl, env: s.config.NODE_ENV },
          telegram: { bot: s.telegram?.username ?? null, chat: s.settings.paymentsChat() },
          adminPasswordChangedAt: auth?.changedAt ?? null,
        };
      });

      a.put("/settings/plans", async (req) => {
        const body = parseBody(plansBody, req.body);
        const before = s.settings.plans();
        s.settings.set("plans", body);
        audit(req, "settings.plans", null, { from: before, to: body });
        return { plans: s.settings.plans(), periods: periods() };
      });

      a.put("/settings/economics", async (req) => {
        const body = parseBody(z.object({
          usdRate: z.number().int().min(1_000).max(1_000_000),
          freeFloor: z.number().int().min(0).max(1_000_000_000), freeShare: z.number().int().min(0).max(100),
        }).strict(), req.body);
        const before = s.settings.economics();
        s.settings.set("economics", body);
        audit(req, "settings.economics", null, { from: before, to: body });
        return { economics: s.settings.economics() };
      });

      a.put("/settings/devices", async (req) => {
        const body = parseBody(z.object({ limit: z.number().int().min(0).max(10), swaps: z.number().int().min(0).max(100) }).strict(), req.body);
        const before = s.settings.devices();
        s.settings.set("devices", body);
        audit(req, "settings.devices", null, { from: before, to: body });
        return { devices: s.settings.devices() };
      });

      // The chat told about new payments and donations; null clears it (the environment's then applies).
      a.put("/settings/telegram", async (req) => {
        const { chatId } = parseBody(z.object({ chatId: z.string().trim().regex(/^-?\d{4,20}$/, "chat id").nullable() }).strict(), req.body);
        const before = s.settings.paymentsChat();
        s.settings.set("payments_chat", { chatId });
        audit(req, "settings.telegram", null, { from: before?.id ?? null, to: chatId });
        return { chat: s.settings.paymentsChat() };
      });

      a.post("/settings/telegram/test", { config: { rateLimit: { max: 10, timeWindow: "1 minute" } } }, async (req) => {
        const chat = s.settings.paymentsChat();
        if (!s.telegram) throw new AppError("TG_NOT_CONFIGURED", 503);
        if (!chat) throw new AppError("VALIDATION", 400, { details: "chat id" });
        try {
          await s.telegram.sendMessage(chat.id, "✅ <b>qalamly</b>: sinov xabari. Yangi toʻlov va donatlar haqida xabarlar shu chatga keladi.");
        } catch (err) {
          req.log.warn({ err }, "admin: telegram test failed");
          throw new AppError("TG_SEND_FAILED", 502);
        }
        return { ok: true };
      });

      a.put("/settings/check", async (req) => {
        const body = parseBody(z.object({
          ai: z.boolean().optional(), auto: z.boolean().optional(),
          autoMax: z.number().int().min(0).optional(), perUserDay: z.number().int().min(0).optional(), dayMax: z.number().int().min(0).optional(),
        }).strict(), req.body);
        const before = readCheckSettings(s.settings);
        const next = saveCheckSettings(s.settings, body);
        audit(req, "settings.check", null, { from: before, to: next });
        return { check: { ...next, model: s.config.RECEIPT_MODEL, available: !!s.config.ANTHROPIC_API_KEY } };
      });

      a.put("/settings/cards", async (req) => {
        const body = parseBody(cardsBody, req.body);
        const clean = Object.fromEntries(Object.entries(body).flatMap(([k, c]) => (c ? [[k, { ...c, number: digits(c.number) }]] : [])));
        s.settings.set("payment_cards", clean);
        // Only the last digits go to the log.
        audit(req, "settings.cards", null, Object.fromEntries(Object.entries(clean).map(([k, c]) => [k, { last4: c.number.slice(-4), enabled: c.enabled }])));
        return { cards: s.settings.cards() };
      });
    });
  }, { prefix: "/admin" });
}
