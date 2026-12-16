// Accounts: lookup, creation and the public shape sent to the add-in.

import { AppError } from "../errors.js";
import { nowIso, type Db } from "../db.js";
import { randomId } from "../lib/crypto.js";

export interface UserRow {
  id: string;
  email: string | null;
  phone: string | null;
  name: string | null;
  password_hash: string | null;
  google_sub: string | null;
  telegram_id: string | null;
  avatar_url: string | null;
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
  last_seen_at: string | null;
}

/** What the add-in receives (AuthUser in src/services/auth/authService.ts). */
export interface PublicUser {
  id: string;
  name: string | null;
  email: string | null;
  phone: string | null;
  plan: string;
  planExpiresAt: string | null;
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

/** The plan in force now: a paid plan past its end date is back to free. */
export function currentPlan(u: Pick<UserRow, "plan" | "plan_expires_at">): string {
  if (u.plan !== "free" && u.plan_expires_at && u.plan_expires_at < nowIso()) return "free";
  return u.plan;
}

export function toPublic(u: UserRow): PublicUser {
  return {
    id: u.id,
    name: u.name,
    email: u.email,
    phone: u.phone,
    plan: currentPlan(u),
    planExpiresAt: u.plan_expires_at,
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

  create(fields: Partial<Pick<UserRow, "email" | "phone" | "name" | "password_hash" | "google_sub" | "telegram_id" | "avatar_url">>): UserRow {
    const now = nowIso();
    const id = randomId(12);
    this.db.prepare(`
      INSERT INTO users (id, email, phone, name, password_hash, google_sub, telegram_id, avatar_url, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, fields.email ?? null, fields.phone ?? null, fields.name ?? null, fields.password_hash ?? null,
      fields.google_sub ?? null, fields.telegram_id ?? null, fields.avatar_url ?? null, now, now,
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
