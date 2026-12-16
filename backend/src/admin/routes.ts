// Admin panel API under /admin. Everything but /admin/login needs the admin cookie (admin/auth.ts).
// Every change to an account is written to admin_audit, so the panel can show who changed what.

import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import { z } from "zod";
import { currentPlan, normalizePhone, parseLogin, type UserRow } from "../auth/users.js";
import { nowIso, tx } from "../db.js";
import { AppError } from "../errors.js";
import { hashPassword } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import { AdminGate } from "./auth.js";
import { adminUser, dayOf, listUsers, overview, USER_FILTERS, USER_SORTS } from "./stats.js";

const PLANS = ["free", "pro"] as const;
const DAY_MS = 24 * 3600_000;

const listQuery = z.object({
  q: z.string().trim().max(120).default(""),
  filter: z.enum(USER_FILTERS).default("all"),
  method: z.enum(["", "google", "telegram", "password"]).default(""),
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
}).strict();

const planBody = z.object({
  plan: z.enum(PLANS),
  /** End of the plan; null = no end. */
  expiresAt: z.iso.datetime({ offset: true }).nullable().optional(),
  /** Or: this many days added to what is left of the current paid plan. */
  days: z.number().int().min(1).max(3650).optional(),
}).strict();

const createBody = z.object({
  login: z.string().max(254),
  password: z.string().min(8).max(200).optional(),
  name: z.string().trim().max(80).optional(),
  plan: z.enum(PLANS).default("free"),
  days: z.number().int().min(1).max(3650).optional(),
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
    s.sessions.revokeAll(userId);
    s.db.prepare("UPDATE users SET tokens_after = ? WHERE id = ?").run(Math.floor(Date.now() / 1000), userId);
  };
  const userOr404 = (id: string): UserRow => {
    const u = s.users.byId(id);
    if (!u) throw new AppError("NOT_FOUND", 404);
    return u;
  };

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
        return overview(s.db, days);
      });

      /* ───────── accounts ───────── */

      a.get("/users", async (req) => listUsers(s.db, parseBody(listQuery, req.query)));

      a.get("/users.csv", async (req, reply: FastifyReply) => {
        const q = parseBody(listQuery.omit({ page: true, limit: true }), req.query);
        const rows = listUsers(s.db, { ...q, page: 1, limit: 100_000 }).items;
        const head = ["id", "name", "email", "phone", "plan", "plan_expires_at", "google", "telegram", "password",
          "blocked", "daily_limit", "units_today", "units_30d", "requests_30d", "created_at", "last_seen_at", "note"];
        const lines = rows.map((u) => [
          u.id, u.name, u.email, u.phone, u.plan, u.planExpiresAt, u.linked.google ? 1 : 0, u.linked.telegram ? 1 : 0,
          u.linked.password ? 1 : 0, u.blocked ? 1 : 0, u.dailyUnits, u.unitsToday, u.units30, u.requests30,
          u.createdAt, u.lastSeenAt, u.note,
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
        });
        if (body.plan !== "free") {
          const expires = body.days ? new Date(Date.now() + body.days * DAY_MS).toISOString() : null;
          s.db.prepare("UPDATE users SET plan = ?, plan_expires_at = ?, updated_at = ? WHERE id = ?").run(body.plan, expires, nowIso(), user.id);
        }
        audit(req, "user.create", user.id, { login: login.value, plan: body.plan, days: body.days });
        return { user: adminUser(userOr404(user.id)) };
      });

      a.get<{ Params: { id: string } }>("/users/:id", async (req) => {
        const u = userOr404(req.params.id);
        const now = nowIso();
        const from = dayOf(Date.now() - 59 * DAY_MS);
        const usage = s.db.prepare(`
          SELECT day, requests, units, input_tokens AS inputTokens, output_tokens AS outputTokens
          FROM usage WHERE user_id = ? AND day >= ? ORDER BY day`).all(u.id, from);
        const allTime = s.db.prepare(`
          SELECT COALESCE(SUM(requests), 0) AS requests, COALESCE(SUM(units), 0) AS units,
                 COALESCE(SUM(input_tokens), 0) AS inputTokens, COALESCE(SUM(output_tokens), 0) AS outputTokens,
                 COUNT(*) AS days, MIN(day) AS firstDay, MAX(day) AS lastDay
          FROM usage WHERE user_id = ?`).get(u.id);
        const sessions = s.db.prepare(`
          SELECT s.family, s.user_agent AS userAgent, s.ip, s.created_at AS lastUsedAt, s.expires_at AS expiresAt,
                 (SELECT MIN(f.created_at) FROM sessions f WHERE f.family = s.family) AS startedAt
          FROM sessions s
          WHERE s.user_id = ? AND s.revoked_at IS NULL AND s.expires_at > ?
          ORDER BY s.created_at DESC LIMIT 50`).all(u.id, now);
        const log = s.db.prepare("SELECT id, at, action, detail, ip FROM admin_audit WHERE user_id = ? ORDER BY id DESC LIMIT 50").all(u.id);
        return {
          user: adminUser(u),
          quota: s.quota.state(u),
          planLimit: s.quota.limitFor({ ...u, daily_units: null }),
          methods: signInMethods(u),
          usage,
          allTime,
          sessions,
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
        return { user: adminUser(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/plan", async (req) => {
        const u = userOr404(req.params.id);
        const body = parseBody(planBody, req.body);
        let expires: string | null = null;
        if (body.plan !== "free") {
          if (body.days) {
            // Added to what is left of the current paid plan, else from now.
            const base = currentPlan(u) !== "free" && u.plan_expires_at ? Date.parse(u.plan_expires_at) : Date.now();
            expires = new Date(Math.max(base, Date.now()) + body.days * DAY_MS).toISOString();
          } else {
            expires = body.expiresAt ? new Date(body.expiresAt).toISOString() : null;
          }
        }
        s.db.prepare("UPDATE users SET plan = ?, plan_expires_at = ?, updated_at = ? WHERE id = ?").run(body.plan, expires, nowIso(), u.id);
        audit(req, "user.plan", u.id, { from: { plan: currentPlan(u), expiresAt: u.plan_expires_at }, to: { plan: body.plan, expiresAt: expires } });
        return { user: adminUser(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/password", async (req) => {
        const u = userOr404(req.params.id);
        const body = parseBody(z.object({ password: z.string().min(8).max(200), signOut: z.boolean().default(true) }), req.body);
        if (!u.email && !u.phone) throw new AppError("BAD_LOGIN", 400);
        s.db.prepare("UPDATE users SET password_hash = ?, updated_at = ? WHERE id = ?").run(await hashPassword(body.password), nowIso(), u.id);
        if (body.signOut) endSessions(u.id);
        audit(req, "user.password", u.id, { signOut: body.signOut });
        return { user: adminUser(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/unlink", async (req) => {
        const u = userOr404(req.params.id);
        const { method } = parseBody(z.object({ method: z.enum(["google", "telegram", "password"]) }), req.body);
        const col = method === "google" ? "google_sub" : method === "telegram" ? "telegram_id" : "password_hash";
        if (!signInMethods({ ...u, [col]: null }).length) throw new AppError("LAST_LOGIN_METHOD", 400);
        s.db.prepare(`UPDATE users SET ${col} = NULL, updated_at = ? WHERE id = ?`).run(nowIso(), u.id);
        audit(req, "user.unlink", u.id, { method });
        return { user: adminUser(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/block", async (req) => {
        const u = userOr404(req.params.id);
        const { reason } = parseBody(z.object({ reason: z.string().trim().max(300).default("") }), req.body);
        tx(s.db, () => {
          s.db.prepare("UPDATE users SET blocked_at = ?, blocked_reason = ?, updated_at = ? WHERE id = ?").run(nowIso(), reason || null, nowIso(), u.id);
          endSessions(u.id);
        });
        audit(req, "user.block", u.id, { reason: reason || undefined });
        return { user: adminUser(userOr404(u.id)) };
      });

      a.delete<{ Params: { id: string } }>("/users/:id/block", async (req) => {
        const u = userOr404(req.params.id);
        s.db.prepare("UPDATE users SET blocked_at = NULL, blocked_reason = NULL, updated_at = ? WHERE id = ?").run(nowIso(), u.id);
        audit(req, "user.unblock", u.id);
        return { user: adminUser(userOr404(u.id)) };
      });

      a.post<{ Params: { id: string } }>("/users/:id/logout", async (req) => {
        const u = userOr404(req.params.id);
        endSessions(u.id);
        audit(req, "user.logout", u.id);
        return { ok: true };
      });

      a.delete<{ Params: { id: string; family: string } }>("/users/:id/sessions/:family", async (req) => {
        const u = userOr404(req.params.id);
        const res = s.db.prepare("UPDATE sessions SET revoked_at = ? WHERE user_id = ? AND family = ? AND revoked_at IS NULL")
          .run(nowIso(), u.id, req.params.family);
        if (Number(res.changes) === 0) throw new AppError("NOT_FOUND", 404);
        audit(req, "user.session_end", u.id);
        return { ok: true };
      });

      a.post<{ Params: { id: string } }>("/users/:id/reset-usage", async (req) => {
        const u = userOr404(req.params.id);
        const before = s.quota.state(u).used;
        s.quota.resetToday(u.id);
        audit(req, "user.reset_usage", u.id, { used: before });
        return { quota: s.quota.state(u) };
      });

      a.delete<{ Params: { id: string } }>("/users/:id", async (req) => {
        const u = userOr404(req.params.id);
        const { confirm } = parseBody(z.object({ confirm: z.string() }), req.body);
        if (confirm !== u.id) throw new AppError("VALIDATION", 400, { details: "confirm" });
        s.db.prepare("DELETE FROM users WHERE id = ?").run(u.id);
        audit(req, "user.delete", u.id, { name: u.name, email: u.email, phone: u.phone, plan: currentPlan(u) });
        return { ok: true };
      });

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

      a.get("/settings", async () => {
        const auth = s.settings.get<{ changedAt?: string }>("admin_auth");
        return {
          limits: s.settings.limits(),
          envLimits: { free: s.config.FREE_DAILY_UNITS, pro: s.config.PRO_DAILY_UNITS },
          features: {
            ai: !!s.ai, model: s.config.ANTHROPIC_MODEL, telegram: !!s.telegram,
            google: !!(s.config.GOOGLE_CLIENT_ID && s.config.GOOGLE_CLIENT_SECRET),
          },
          server: { publicUrl: s.config.publicUrl, env: s.config.NODE_ENV },
          adminPasswordChangedAt: auth?.changedAt ?? null,
        };
      });

      a.put("/settings/limits", async (req) => {
        const body = parseBody(z.object({
          free: z.number().int().min(0).max(1_000_000),
          pro: z.number().int().min(0).max(1_000_000),
        }).strict(), req.body);
        const before = s.settings.limits();
        s.settings.set("limits", body);
        audit(req, "settings.limits", null, { from: before, to: body });
        return { limits: s.settings.limits() };
      });
    });
  }, { prefix: "/admin" });
}
