// Read-only figures for the admin panel: the dashboard and the account list. All days are UTC,
// like the AI allowance (me/quota.ts).

import { nowIso, type Db } from "../db.js";
import { planOf, subsByProduct, type UserRow } from "../auth/users.js";
import { PAID_SQL, type SubscriptionRow } from "../billing/subscriptions.js";
import type { Product } from "../billing/products.js";

const DAY_MS = 24 * 3600_000;
export const dayOf = (ms: number) => new Date(ms).toISOString().slice(0, 10);
const today = () => dayOf(Date.now());

/** Subscriptions of these users, by user (one query for a page of accounts). */
function subsOf(db: Db, ids: string[]): Map<string, SubscriptionRow[]> {
  const out = new Map<string, SubscriptionRow[]>();
  if (!ids.length) return out;
  const rows = db.prepare(`SELECT * FROM subscriptions WHERE user_id IN (${ids.map(() => "?").join(",")})`).all(...ids) as unknown as SubscriptionRow[];
  for (const r of rows) out.set(r.user_id, [...(out.get(r.user_id) ?? []), r]);
  return out;
}

export interface DayPoint {
  day: string;
  signups: number;
  active: number;
  requests: number;
  units: number;
  tokens: number;
}

/** Turnover tax taken from each payment. */
const TAX = 0.04;

export function overview(db: Db, days: number, economy: { usdRate: number; freeBudget: { spent: number; limit: number } }) {
  const now = nowIso();
  const from = dayOf(Date.now() - (days - 1) * DAY_MS);
  const prevFrom = dayOf(Date.now() - (2 * days - 1) * DAY_MS);
  const t = today();
  const one = <T>(sql: string, params: Record<string, string | number> = {}) => db.prepare(sql).get(params) as T;

  const totals = one<{
    users: number; today: number; period: number; prev: number; paid: number; blocked: number;
    seen24: number; seen7: number; seen30: number;
  }>(`
    SELECT
      COUNT(*) AS users,
      SUM(substr(created_at, 1, 10) = :t) AS today,
      SUM(substr(created_at, 1, 10) >= :from) AS period,
      SUM(substr(created_at, 1, 10) >= :prevFrom AND substr(created_at, 1, 10) < :from) AS prev,
      SUM(${PAID_SQL}) AS paid,
      SUM(blocked_at IS NOT NULL) AS blocked,
      SUM(last_seen_at >= :d1) AS seen24,
      SUM(last_seen_at >= :d7) AS seen7,
      SUM(last_seen_at >= :d30) AS seen30
    FROM users u`, {
    t, from, prevFrom, now,
    d1: new Date(Date.now() - DAY_MS).toISOString(),
    d7: new Date(Date.now() - 7 * DAY_MS).toISOString(),
    d30: new Date(Date.now() - 30 * DAY_MS).toISOString(),
  });

  const ai = one<{ requests: number; units: number; input: number; output: number; users: number }>(`
    SELECT COALESCE(SUM(requests), 0) AS requests, COALESCE(SUM(units), 0) AS units,
           COALESCE(SUM(input_tokens), 0) AS input, COALESCE(SUM(output_tokens), 0) AS output,
           COUNT(DISTINCT user_id) AS users
    FROM usage WHERE day >= :from`, { from });
  const aiPrev = one<{ requests: number; units: number }>(`
    SELECT COALESCE(SUM(requests), 0) AS requests, COALESCE(SUM(units), 0) AS units
    FROM usage WHERE day >= :prevFrom AND day < :from`, { prevFrom, from });
  const aiToday = one<{ requests: number; units: number; users: number }>(`
    SELECT COALESCE(SUM(requests), 0) AS requests, COALESCE(SUM(units), 0) AS units, COUNT(DISTINCT user_id) AS users
    FROM usage WHERE day = :t`, { t });

  const signups = new Map(
    (db.prepare(`SELECT substr(created_at, 1, 10) AS day, COUNT(*) AS n FROM users WHERE substr(created_at, 1, 10) >= ? GROUP BY day`)
      .all(from) as { day: string; n: number }[]).map((r) => [r.day, r.n]),
  );
  const usage = new Map(
    (db.prepare(`
      SELECT day, COUNT(DISTINCT user_id) AS active, SUM(requests) AS requests, SUM(units) AS units,
             SUM(input_tokens + output_tokens) AS tokens
      FROM usage WHERE day >= ? GROUP BY day`).all(from) as { day: string; active: number; requests: number; units: number; tokens: number }[])
      .map((r) => [r.day, r]),
  );
  const series: DayPoint[] = [];
  for (let i = days - 1; i >= 0; i--) {
    const day = dayOf(Date.now() - i * DAY_MS);
    const u = usage.get(day);
    series.push({ day, signups: signups.get(day) ?? 0, active: u?.active ?? 0, requests: u?.requests ?? 0, units: u?.units ?? 0, tokens: u?.tokens ?? 0 });
  }

  const methods = one<{ google: number; telegram: number; password: number; email: number; phone: number }>(`
    SELECT SUM(google_sub IS NOT NULL) AS google, SUM(telegram_id IS NOT NULL) AS telegram,
           SUM(password_hash IS NOT NULL) AS password, SUM(email IS NOT NULL) AS email, SUM(phone IS NOT NULL) AS phone
    FROM users`);

  const top = db.prepare(`
    SELECT u.id, u.name, u.email, u.phone, u.avatar_url,
           SUM(g.units) AS units, SUM(g.requests) AS requests, SUM(g.input_tokens + g.output_tokens) AS tokens
    FROM usage g JOIN users u ON u.id = g.user_id
    WHERE g.day >= ? GROUP BY u.id ORDER BY units DESC LIMIT 10`).all(from) as (Pick<UserRow, "id" | "name" | "email" | "phone" | "avatar_url"> & { units: number; requests: number; tokens: number })[];

  const recent = db.prepare(`
    SELECT id, name, email, phone, avatar_url, google_sub, telegram_id, password_hash, created_at
    FROM users ORDER BY created_at DESC LIMIT 8`).all() as Pick<UserRow, "id" | "name" | "email" | "phone" | "avatar_url" | "google_sub" | "telegram_id" | "password_hash" | "created_at">[];
  const subs = subsOf(db, [...top.map((r) => r.id), ...recent.map((r) => r.id)]);
  const planFor = (id: string) => planOf(subs.get(id) ?? []).plan;

  // Money: approved payments in the period and the one before, and what waits for a check.
  const money = one<{ sum: number; n: number }>(`
    SELECT COALESCE(SUM(pay_amount), 0) AS sum, COUNT(*) AS n FROM payments WHERE status = 'approved' AND reviewed_at >= :from`,
  { from: `${from}T00:00:00.000Z` });
  const moneyPrev = one<{ sum: number }>(`
    SELECT COALESCE(SUM(pay_amount), 0) AS sum FROM payments WHERE status = 'approved' AND reviewed_at >= :prevFrom AND reviewed_at < :from`,
  { prevFrom: `${prevFrom}T00:00:00.000Z`, from: `${from}T00:00:00.000Z` });
  // What the AI cost in the period (ai/pricing.ts), counted since the ai_spend table exists.
  const spend = db.prepare("SELECT source, SUM(micros) AS micros, SUM(units) AS units FROM ai_spend WHERE day >= ? GROUP BY source")
    .all(from) as { source: string; micros: number; units: number }[];
  const som = (micros: number) => Math.round((micros / 1e6) * economy.usdRate);
  const costOf = (source: string) => som(spend.find((r) => r.source === source)?.micros ?? 0);
  const cost = som(spend.reduce((n, r) => n + r.micros, 0));
  const spentUnits = spend.reduce((n, r) => n + r.units, 0);
  const pending = one<{ n: number }>("SELECT COUNT(*) AS n FROM payments WHERE status = 'pending'");
  const byProduct = db.prepare(`
    SELECT product, COUNT(*) AS n FROM subscriptions WHERE expires_at > ? GROUP BY product`).all(now) as { product: string; n: number }[];

  return {
    days,
    totals: {
      users: totals.users ?? 0, today: totals.today ?? 0, period: totals.period ?? 0, prevPeriod: totals.prev ?? 0,
      paid: totals.paid ?? 0, blocked: totals.blocked ?? 0,
      active24h: totals.seen24 ?? 0, active7d: totals.seen7 ?? 0, active30d: totals.seen30 ?? 0,
    },
    ai: {
      requests: ai.requests, units: ai.units, inputTokens: ai.input, outputTokens: ai.output, users: ai.users,
      prevRequests: aiPrev.requests, prevUnits: aiPrev.units,
      today: aiToday,
    },
    money: {
      revenue: money.sum, payments: money.n, prevRevenue: moneyPrev.sum, pending: pending.n,
      ai: {
        cost, subscription: costOf("subscription"), free: costOf("free"), perUnit: spentUnits ? Math.round(cost / spentUnits) : 0,
        profit: Math.round(money.sum * (1 - TAX)) - cost, freeBudget: economy.freeBudget,
      },
      subscribers: Object.fromEntries(byProduct.map((r) => [r.product, r.n])),
    },
    series,
    methods: {
      google: methods.google ?? 0, telegram: methods.telegram ?? 0, password: methods.password ?? 0,
      email: methods.email ?? 0, phone: methods.phone ?? 0,
    },
    top: top.map((r) => ({
      id: r.id, name: r.name, email: r.email, phone: r.phone, avatarUrl: r.avatar_url, plan: planFor(r.id),
      units: r.units, requests: r.requests, tokens: r.tokens,
    })),
    recent: recent.map((r) => ({
      id: r.id, name: r.name, email: r.email, phone: r.phone, avatarUrl: r.avatar_url, plan: planFor(r.id), createdAt: r.created_at,
      linked: { google: !!r.google_sub, telegram: !!r.telegram_id, password: !!r.password_hash },
    })),
  };
}

export const PLATFORM_KEYS = ["PC", "Mac", "OfficeOnline", "iOS", "Android"] as const;

export const USER_FILTERS = ["all", "paid", "free", "blocked", "active", "new", "custom", "idle"] as const;
export const USER_SORTS = ["created", "seen", "usage", "name", "expires"] as const;
export type UserFilter = (typeof USER_FILTERS)[number];
export type UserSort = (typeof USER_SORTS)[number];

export interface ListQuery {
  q: string;
  filter: UserFilter;
  method: "" | "google" | "telegram" | "password";
  /** Uses this app: its first app, or any AI use in it. */
  app: "" | Product;
  platform: "" | (typeof PLATFORM_KEYS)[number];
  sort: UserSort;
  page: number;
  limit: number;
}

/** Only the named parameters this statement uses: node:sqlite refuses unknown ones. */
function bind(sql: string, params: Record<string, string | number>): Record<string, string | number> {
  return Object.fromEntries(Object.entries(params).filter(([k]) => new RegExp(`:${k}\\b`).test(sql)));
}

type ListRow = UserRow & { units_today: number | null; units_30: number | null; requests_30: number | null };

export function listUsers(db: Db, query: ListQuery) {
  const now = nowIso();
  const params: Record<string, string | number> = {
    now,
    t: today(),
    from30: dayOf(Date.now() - 29 * DAY_MS),
  };
  const where: string[] = [];
  if (query.q) {
    params.q = `%${query.q.replace(/[\\%_]/g, (c) => `\\${c}`)}%`;
    params.qExact = query.q;
    where.push(`(u.name LIKE :q ESCAPE '\\' OR u.email LIKE :q ESCAPE '\\' OR u.phone LIKE :q ESCAPE '\\'
      OR u.id = :qExact OR u.telegram_id = :qExact OR u.admin_note LIKE :q ESCAPE '\\')`);
  }
  const filters: Record<UserFilter, string | null> = {
    all: null,
    paid: PAID_SQL,
    free: `NOT ${PAID_SQL}`,
    blocked: "u.blocked_at IS NOT NULL",
    active: "u.last_seen_at >= :d1",
    new: "u.created_at >= :d7",
    custom: "u.daily_units IS NOT NULL",
    idle: "(u.last_seen_at IS NULL OR u.last_seen_at < :d30)",
  };
  const f = filters[query.filter];
  if (f) where.push(f);
  if (query.filter === "active") params.d1 = new Date(Date.now() - DAY_MS).toISOString();
  if (query.filter === "new") params.d7 = new Date(Date.now() - 7 * DAY_MS).toISOString();
  if (query.filter === "idle") params.d30 = new Date(Date.now() - 30 * DAY_MS).toISOString();
  if (query.method === "google") where.push("u.google_sub IS NOT NULL");
  if (query.method === "telegram") where.push("u.telegram_id IS NOT NULL");
  if (query.method === "password") where.push("u.password_hash IS NOT NULL");
  if (query.app) {
    params.app = query.app;
    where.push("(u.first_app = :app OR u.last_app = :app OR EXISTS (SELECT 1 FROM product_usage pu WHERE pu.user_id = u.id AND pu.product = :app))");
  }
  if (query.platform) {
    params.platform = query.platform;
    where.push("(u.first_platform = :platform OR u.last_platform = :platform)");
  }
  const whereSql = where.length ? `WHERE ${where.join(" AND ")}` : "";

  const order: Record<UserSort, string> = {
    created: "u.created_at DESC",
    seen: "u.last_seen_at IS NULL, u.last_seen_at DESC",
    usage: "COALESCE(a.units_30, 0) DESC, u.created_at DESC",
    name: "u.name IS NULL, u.name COLLATE NOCASE, u.email",
    expires: "e.expires_at IS NULL, e.expires_at",
  };

  const from = `
    FROM users u
    LEFT JOIN (SELECT user_id, SUM(units) AS units_30, SUM(requests) AS requests_30 FROM usage WHERE day >= :from30 GROUP BY user_id) a ON a.user_id = u.id
    LEFT JOIN (SELECT user_id, units AS units_today FROM usage WHERE day = :t) d ON d.user_id = u.id
    ${query.sort === "expires" ? "LEFT JOIN (SELECT user_id, MIN(expires_at) AS expires_at FROM subscriptions WHERE expires_at > :now GROUP BY user_id) e ON e.user_id = u.id" : ""}
    ${whereSql}`;
  const countSql = `SELECT COUNT(*) AS n ${from}`;
  const total = (db.prepare(countSql).get(bind(countSql, params)) as { n: number }).n;
  const rowsSql = `
    SELECT u.*, d.units_today, a.units_30, a.requests_30 ${from}
    ORDER BY ${order[query.sort]} LIMIT :limit OFFSET :offset`;
  const rows = db.prepare(rowsSql)
    .all(bind(rowsSql, { ...params, limit: query.limit, offset: (query.page - 1) * query.limit })) as unknown as ListRow[];

  const counts = db.prepare(`
    SELECT COUNT(*) AS all_, SUM(${PAID_SQL}) AS paid, SUM(u.blocked_at IS NOT NULL) AS blocked,
           SUM(u.last_seen_at >= :d1) AS active, SUM(u.created_at >= :d7) AS new_, SUM(u.daily_units IS NOT NULL) AS custom
    FROM users u`).get({
    now, d1: new Date(Date.now() - DAY_MS).toISOString(), d7: new Date(Date.now() - 7 * DAY_MS).toISOString(),
  }) as { all_: number; paid: number | null; blocked: number | null; active: number | null; new_: number | null; custom: number | null };

  const subs = subsOf(db, rows.map((r) => r.id));
  return {
    total,
    page: query.page,
    limit: query.limit,
    counts: {
      all: counts.all_, paid: counts.paid ?? 0, free: counts.all_ - (counts.paid ?? 0), blocked: counts.blocked ?? 0,
      active: counts.active ?? 0, new: counts.new_ ?? 0, custom: counts.custom ?? 0,
    },
    items: rows.map((r) => ({
      ...adminUser(r, subs.get(r.id) ?? []),
      unitsToday: r.units_today ?? 0,
      units30: r.units_30 ?? 0,
      requests30: r.requests_30 ?? 0,
    })),
  };
}

/** An account as the panel shows it: everything but the password hash. */
export function adminUser(u: UserRow, subs: SubscriptionRow[]) {
  const plan = planOf(subs);
  return {
    id: u.id,
    name: u.name,
    email: u.email,
    phone: u.phone,
    avatarUrl: u.avatar_url,
    plan: plan.plan,
    planExpiresAt: plan.expiresAt,
    subscriptions: subsByProduct(subs),
    linked: { google: !!u.google_sub, telegram: !!u.telegram_id, password: !!u.password_hash },
    telegramId: u.telegram_id,
    blocked: !!u.blocked_at,
    blockedAt: u.blocked_at,
    blockedReason: u.blocked_reason,
    dailyUnits: u.daily_units,
    note: u.admin_note,
    createdAt: u.created_at,
    updatedAt: u.updated_at,
    lastSeenAt: u.last_seen_at,
    signup: {
      method: u.signup_method, ip: u.signup_ip, os: u.signup_os, browser: u.signup_browser,
      app: u.first_app, platform: u.first_platform,
    },
    env: {
      app: u.last_app, platform: u.last_platform, officeVersion: u.office_version,
      timezone: u.timezone, lang: u.lang, country: u.country,
    },
  };
}

/** Tashkent is UTC+5 all year: signup hours are shown in its time. */
const TASHKENT_MS = 5 * 3600_000;

/** The Foydalanuvchilar page's figures: who signed up, when, how and from where. */
export function userStats(db: Db, days: number) {
  const from = dayOf(Date.now() - (days - 1) * DAY_MS);
  const prevFrom = dayOf(Date.now() - (2 * days - 1) * DAY_MS);
  const t = today();
  const totals = db.prepare(`
    SELECT COUNT(*) AS users,
      SUM(substr(created_at, 1, 10) = :t) AS today,
      SUM(substr(created_at, 1, 10) >= :from) AS period,
      SUM(substr(created_at, 1, 10) >= :prevFrom AND substr(created_at, 1, 10) < :from) AS prev,
      SUM(last_seen_at >= :d1) AS active24,
      SUM(${PAID_SQL}) AS paid,
      SUM(blocked_at IS NOT NULL) AS blocked,
      SUM(last_seen_at IS NULL OR last_seen_at < :d30) AS idle
    FROM users u`).get({
    t, from, prevFrom, now: nowIso(),
    d1: new Date(Date.now() - DAY_MS).toISOString(),
    d30: new Date(Date.now() - 30 * DAY_MS).toISOString(),
  }) as Record<string, number | null>;

  const inPeriod = "substr(created_at, 1, 10) >= ?";
  const group = (col: string) => (db.prepare(`
    SELECT COALESCE(${col}, '') AS key, COUNT(*) AS n FROM users WHERE ${inPeriod} GROUP BY key ORDER BY n DESC`)
    .all(from) as { key: string; n: number }[]);

  const signups = new Map((db.prepare(`SELECT substr(created_at, 1, 10) AS day, COUNT(*) AS n FROM users WHERE ${inPeriod} GROUP BY day`)
    .all(from) as { day: string; n: number }[]).map((r) => [r.day, r.n]));
  const series: { day: string; signups: number }[] = [];
  for (let i = days - 1; i >= 0; i--) {
    const day = dayOf(Date.now() - i * DAY_MS);
    series.push({ day, signups: signups.get(day) ?? 0 });
  }

  const byHour = Array.from({ length: 24 }, () => 0);
  for (const r of db.prepare(`SELECT created_at FROM users WHERE ${inPeriod}`).all(from) as { created_at: string }[]) {
    const h = new Date(Date.parse(r.created_at) + TASHKENT_MS).getUTCHours();
    byHour[h] = (byHour[h] ?? 0) + 1;
  }

  const n = (k: string) => Number(totals[k] ?? 0);
  return {
    days,
    totals: {
      users: n("users"), today: n("today"), period: n("period"), prevPeriod: n("prev"),
      active24: n("active24"), paid: n("paid"), blocked: n("blocked"), idle: n("idle"),
    },
    series,
    methods: group("signup_method"),
    apps: group("first_app"),
    platforms: group("first_platform"),
    os: group("signup_os"),
    countries: group("country"),
    byHour,
  };
}
