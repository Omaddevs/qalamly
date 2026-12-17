// Accounts: lookup, creation and the public shape sent to the add-in.

import { PRODUCTS, type Product } from "../billing/products.js";
import { subView, type SubscriptionRow, type SubscriptionView } from "../billing/subscriptions.js";
import { AppError } from "../errors.js";
import { nowIso, type Db } from "../db.js";
import { randomId } from "../lib/crypto.js";
import { parseUa, type SignupMethod } from "../lib/client.js";

export interface UserRow {
  id: string;
  email: string | null;
  phone: string | null;
  name: string | null;
  password_hash: string | null;
  google_sub: string | null;
  telegram_id: string | null;
  avatar_url: string | null;
  /** Unused since each app has its own subscription (billing/subscriptions.ts). */
  plan: string;
  plan_expires_at: string | null;
  created_at: string;
  updated_at: string;
  /** Set when the admin blocked the account: no sign-in, no request. */
  blocked_at: string | null;
  blocked_reason: string | null;
  /** The admin's daily AI limit for this account, instead of its plan's. */
  daily_units: number | null;
  admin_note: string | null;
  /** Access tokens issued before this Unix second are refused (admin's "sign out everywhere"). */
  tokens_after: number | null;
  /** The admin's device limit for this account, instead of the default (null: default, 0: none). */
  device_limit: number | null;
  last_seen_at: string | null;
  /** 1 when the user turned history sync off. */
  history_off: number;
  /** How the account was made: google, telegram, password, or admin (made in the panel). */
  signup_method: string | null;
  signup_ip: string | null;
  signup_os: string | null;
  signup_browser: string | null;
  /** The first Office app and platform the account used the add-in in, and the latest. */
  first_app: string | null;
  first_platform: string | null;
  last_app: string | null;
  last_platform: string | null;
  office_version: string | null;
  timezone: string | null;
  lang: string | null;
  country: string | null;
}

/** Where a new account comes from (lib/client.ts). */
export interface SignupInfo {
  method: SignupMethod;
  ip?: string | null;
  userAgent?: string | null;
}

/** What the add-in receives (AuthUser in src/services/auth/authService.ts). */
export interface PublicUser {
  id: string;
  name: string | null;
  email: string | null;
  phone: string | null;
  /** "pro" while any app's subscription runs, else "free". */
  plan: string;
  /** The latest end of a running subscription. */
  planExpiresAt: string | null;
  /** Each app's subscription, null if there never was one. */
  subscriptions: Record<Product, SubscriptionView | null>;
  isGuest: false;
  avatarUrl: string | null;
  linked: { google: boolean; telegram: boolean; password: boolean };
}

const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const PHONE_LIKE = /^[+\d\s()-]+$/;

/** +998XXXXXXXXX from any spelling of an Uzbek number, or null. */
export function normalizePhone(value: string): string | null {
  const d = value.replace(/\D/g, "");
  if (d.length === 12 && d.startsWith("998")) return `+${d}`;
  if (d.length === 9) return `+998${d}`;
  return null;
}

export type Login = { kind: "email"; value: string } | { kind: "phone"; value: string };

/** An e-mail (lower-cased) or a +998 phone, as the add-in's sign-in form accepts. */
export function parseLogin(raw: string): Login {
  const s = raw.trim();
  if (s && PHONE_LIKE.test(s)) {
    const phone = normalizePhone(s);
    if (phone) return { kind: "phone", value: phone };
  } else if (s.length <= 254 && EMAIL.test(s)) {
    return { kind: "email", value: s.toLowerCase() };
  }
  throw new AppError("BAD_LOGIN", 400);
}

/** "pro" while any app's subscription runs (and the latest end of them), else "free". */
export function planOf(subs: Pick<SubscriptionRow, "expires_at">[]): { plan: "pro" | "free"; expiresAt: string | null } {
  const now = nowIso();
  const ends = subs.map((r) => r.expires_at).filter((e) => e > now).sort();
  return ends.length ? { plan: "pro", expiresAt: ends[ends.length - 1] as string } : { plan: "free", expiresAt: null };
}

/** Each app → its subscription's view, or null. */
export function subsByProduct(subs: SubscriptionRow[]): Record<Product, SubscriptionView | null> {
  const now = nowIso();
  return Object.fromEntries(PRODUCTS.map((p) => {
    const r = subs.find((x) => x.product === p);
    return [p, r ? subView(r, now) : null];
  })) as Record<Product, SubscriptionView | null>;
}

export function toPublic(u: UserRow, subs: SubscriptionRow[]): PublicUser {
  const plan = planOf(subs);
  return {
    id: u.id,
    name: u.name,
    email: u.email,
    phone: u.phone,
    plan: plan.plan,
    planExpiresAt: plan.expiresAt,
    subscriptions: subsByProduct(subs),
    isGuest: false,
    avatarUrl: u.avatar_url,
    linked: { google: !!u.google_sub, telegram: !!u.telegram_id, password: !!u.password_hash },
  };
}

export class Users {
  constructor(private readonly db: Db) {}

  byId(id: string): UserRow | undefined {
    return this.db.prepare("SELECT * FROM users WHERE id = ?").get(id) as UserRow | undefined;
  }

  byLogin(login: Login): UserRow | undefined {
    const col = login.kind === "email" ? "email" : "phone";
    return this.db.prepare(`SELECT * FROM users WHERE ${col} = ?`).get(login.value) as UserRow | undefined;
  }

  byGoogle(sub: string): UserRow | undefined {
    return this.db.prepare("SELECT * FROM users WHERE google_sub = ?").get(sub) as UserRow | undefined;
  }

  create(
    fields: Partial<Pick<UserRow, "email" | "phone" | "name" | "password_hash" | "google_sub" | "telegram_id" | "avatar_url">>,
    signup: SignupInfo,
  ): UserRow {
    const now = nowIso();
    const id = randomId(12);
    const ua = parseUa(signup.userAgent);
    this.db.prepare(`
      INSERT INTO users (id, email, phone, name, password_hash, google_sub, telegram_id, avatar_url, created_at, updated_at,
                         signup_method, signup_ip, signup_os, signup_browser)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, fields.email ?? null, fields.phone ?? null, fields.name ?? null, fields.password_hash ?? null,
      fields.google_sub ?? null, fields.telegram_id ?? null, fields.avatar_url ?? null, now, now,
      signup.method, signup.ip ?? null, ua.os, ua.browser,
    );
    return this.byId(id) as UserRow;
  }

  /** Fill in fields that are still empty (linking Google or Telegram to an existing account). */
  link(id: string, fields: Partial<Pick<UserRow, "google_sub" | "telegram_id" | "avatar_url" | "name">>): UserRow {
    for (const [col, value] of Object.entries(fields)) {
      if (value == null) continue;
      this.db.prepare(`UPDATE users SET ${col} = COALESCE(${col}, ?), updated_at = ? WHERE id = ?`).run(value, nowIso(), id);
    }
    return this.byId(id) as UserRow;
  }
}
