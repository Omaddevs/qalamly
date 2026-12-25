// One device per paid app. A subscription bought for an account works on as many devices at once as
// the admin allows (one by default) in each app it was bought for. Signing in on another device
// past that limit does not start a session: the server answers DEVICE_LIMIT with the devices
// already signed in and a short-lived ticket, and the person removes one of them to come in.
//
// What this closes:
//  - giving the account to someone else: only one of you can be signed in, and each sign-in on the
//    other device throws the first one out (it is told why, and the owner gets a notice);
//  - passing it back and forth: removing a device to sign in counts, a few times a month at most;
//  - copying the add-in's device id to another computer: a device is that id on the same platform,
//    OS and browser, and the session is tied to it, so a copy is just another device;
//  - copying the refresh cookie: rotation already ends the whole chain when an old token comes back;
//  - keeping a removed device working: access tokens name their session and die with it at once.
//
// Free accounts have no limit (there is nothing to share), and nothing changes for them until they
// subscribe; then the next refresh of each extra device asks the same question.

import type { FastifyRequest } from "fastify";
import { isoIn, nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { isProduct, PRODUCT_LABEL, productOf, type Product } from "../billing/products.js";
import { randomId, sha256 } from "../lib/crypto.js";
import { clientEnv, parseUa } from "../lib/client.js";
import type { AppSettings } from "../settings.js";
import type { Subscriptions } from "../billing/subscriptions.js";
import type { ClientInfo, Sessions, SessionRow } from "./sessions.js";
import type { UserRow } from "./users.js";

/** How long the person has to pick the device to remove. */
const HOLD_TTL_MS = 10 * 60_000;
/** Swaps are counted over this window. */
export const SWAP_WINDOW_MS = 30 * 24 * 3600_000;

/** The add-in's device id: random, URL-safe. */
const DEVICE_ID = /^[A-Za-z0-9_-]{16,64}$/;

export interface DeviceClient extends ClientInfo {
  app: Product;
  deviceId: string | null;
  platform: string | null;
}

/** Where a request comes from, as a device: the add-in's device id, app, Office platform, browser. */
export function deviceClientOf(req: FastifyRequest): DeviceClient {
  const raw = String(req.headers["x-qalam-device"] ?? "");
  return {
    userAgent: req.headers["user-agent"],
    ip: req.ip,
    deviceId: DEVICE_ID.test(raw) ? raw : null,
    app: productOf(req),
    platform: clientEnv(req).platform,
  };
}

export interface DeviceView {
  id: string;
  app: string | null;
  platform: string | null;
  os: string | null;
  browser: string | null;
  signedInAt: string;
  lastUsedAt: string;
  current: boolean;
}

interface LiveRow extends SessionRow {
  started_at: string;
}

const view = (r: LiveRow, current: string | null): DeviceView => ({
  id: r.family,
  app: r.app,
  platform: r.platform,
  ...parseUa(r.user_agent),
  signedInAt: r.started_at,
  lastUsedAt: r.last_used_at ?? r.created_at,
  current: r.family === current,
});

/** "Word · Mac · Safari", for notices and the admin's log. */
export function deviceLabel(d: { app: string | null; platform: string | null; user_agent?: string | null; os?: string | null; browser?: string | null }): string {
  const { os, browser } = d.user_agent !== undefined ? parseUa(d.user_agent) : { os: d.os ?? null, browser: d.browser ?? null };
  const app = isProduct(d.app) ? PRODUCT_LABEL[d.app] : "Word";
  const where = d.platform === "OfficeOnline" ? [`${app} Online`, browser, os] : [app, os ?? d.platform];
  return where.filter(Boolean).join(" · ");
}

export interface SwapBudget {
  used: number;
  /** 0: no limit. */
  max: number;
  /** When the oldest counted swap stops counting. */
  resetAt: string | null;
}

export class Devices {
  constructor(
    private readonly db: Db,
    private readonly sessions: Sessions,
    private readonly subs: Subscriptions,
    private readonly settings: AppSettings,
  ) {}

  /** Devices this account may use the app on at once; null: no limit (no subscription, or none set). */
  limitFor(user: Pick<UserRow, "id" | "device_limit">, app: Product): number | null {
    const sub = this.subs.get(user.id, app);
    if (!sub || sub.expires_at <= nowIso()) return null;
    const limit = user.device_limit ?? this.settings.devices().limit;
    return limit > 0 ? limit : null;
  }

  /** The running sessions of an account (one app, or every app), newest first. */
  live(userId: string, app: Product | null = null): LiveRow[] {
    return this.db.prepare(`
      SELECT s.*, (SELECT MIN(f.created_at) FROM sessions f WHERE f.family = s.family) AS started_at
      FROM sessions s
      WHERE s.user_id = :user AND s.revoked_at IS NULL AND s.expires_at > :now ${app ? "AND s.app = :app" : ""}
      ORDER BY COALESCE(s.last_used_at, s.created_at) DESC`)
      .all({ user: userId, now: nowIso(), ...(app ? { app } : {}) }) as unknown as LiveRow[];
  }

  list(userId: string, current: string | null): DeviceView[] {
    return this.live(userId).map((r) => view(r, current));
  }

  swaps(userId: string): SwapBudget {
    const since = new Date(Date.now() - SWAP_WINDOW_MS).toISOString();
    const row = this.db.prepare("SELECT COUNT(*) AS n, MIN(at) AS first FROM device_swaps WHERE user_id = ? AND at > ?").get(userId, since) as
      { n: number; first: string | null };
    return {
      used: row.n,
      max: this.settings.devices().swaps,
      resetAt: row.first ? new Date(Date.parse(row.first) + SWAP_WINDOW_MS).toISOString() : null,
    };
  }

  /** Is `row` this very device: the same add-in id on the same platform, OS and browser? */
  private sameDevice(row: SessionRow, client: DeviceClient): boolean {
    if (!row.device_id || row.device_id !== client.deviceId) return false;
    if ((row.platform ?? null) !== (client.platform ?? null)) return false;
    const a = parseUa(row.user_agent);
    const b = parseUa(client.userAgent);
    return a.os === b.os && a.browser === b.browser;
  }

  /**
   * May this device have a session in its app? `own` is the session asking again (a refresh), else a
   * new sign-in, which first ends an older session of this same device. Past the limit: DEVICE_LIMIT,
   * with the other devices and a ticket to come back with after choosing one to remove.
   */
  admit(user: UserRow, client: DeviceClient, own: string | null = null): void {
    let others = this.live(user.id, client.app).filter((r) => r.family !== own);
    if (!own) {
      for (const r of others.filter((o) => this.sameDevice(o, client))) this.sessions.revokeFamily(r.family, "replaced");
      others = others.filter((o) => !this.sameDevice(o, client));
    }
    const limit = this.limitFor(user, client.app);
    if (limit === null || others.length < limit) return;
    const ticket = randomId(32);
    this.db.prepare(`
      INSERT INTO device_holds (token_hash, user_id, app, family, device_id, platform, created_at, expires_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)`).run(sha256(ticket), user.id, client.app, own, client.deviceId, client.platform, nowIso(), isoIn(HOLD_TTL_MS));
    throw new AppError("DEVICE_LIMIT", 409, {}, {
      ticket,
      app: client.app,
      limit,
      // Remove enough to make room for this one.
      remove: others.length - limit + 1,
      devices: others.map((r) => view(r, null)),
      swaps: this.swaps(user.id),
      expiresAt: isoIn(HOLD_TTL_MS),
    });
  }

  /**
   * Use a DEVICE_LIMIT ticket: remove the chosen devices of its app (each one a swap) and say what
   * the waiting sign-in was. The ticket works once.
   */
  claim(ticket: string, remove: string[], ip: string | undefined, client: DeviceClient): { user: string; app: Product; family: string | null; removed: LiveRow[] } {
    return tx(this.db, () => {
      const hold = this.db.prepare("SELECT * FROM device_holds WHERE token_hash = ?").get(sha256(ticket)) as
        { user_id: string; app: Product; family: string | null; expires_at: string } | undefined;
      if (!hold || hold.expires_at < nowIso()) throw new AppError("DEVICE_HOLD_EXPIRED", 410);
      const live = new Map(this.live(hold.user_id, hold.app).map((r) => [r.family, r]));
      const chosen = [...new Set(remove)].map((id) => live.get(id));
      if (chosen.some((r) => !r || r.family === hold.family)) throw new AppError("NOT_FOUND", 404);
      const budget = this.swaps(hold.user_id);
      if (budget.max > 0 && budget.used + chosen.length > budget.max) {
        throw new AppError("DEVICE_SWAP_LIMIT", 429, { date: (budget.resetAt ?? nowIso()).slice(0, 10) }, { swaps: budget });
      }
      this.db.prepare("DELETE FROM device_holds WHERE token_hash = ?").run(sha256(ticket));
      const added = deviceLabel({ app: hold.app, platform: client.platform, user_agent: client.userAgent ?? null });
      const removed = chosen as LiveRow[];
      for (const r of removed) {
        this.sessions.revokeFamily(r.family, "removed");
        this.db.prepare("INSERT INTO device_swaps (user_id, app, at, removed, added, ip) VALUES (?, ?, ?, ?, ?, ?)")
          .run(hold.user_id, hold.app, nowIso(), deviceLabel(r), added, ip ?? null);
      }
      return { user: hold.user_id, app: hold.app, family: hold.family, removed };
    });
  }

  /** The person removes one of their devices from the account page (not a swap). */
  removeOwn(userId: string, family: string, current: string | null): void {
    if (family === current) throw new AppError("BAD_REQUEST", 400);
    const row = this.live(userId).find((r) => r.family === family);
    if (!row) throw new AppError("NOT_FOUND", 404);
    this.sessions.revokeFamily(family, "removed");
  }

  /** Swaps in the window, newest first (admin). */
  swapLog(userId: string) {
    return this.db.prepare("SELECT at, app, removed, added, ip FROM device_swaps WHERE user_id = ? AND at > ? ORDER BY id DESC LIMIT 50")
      .all(userId, new Date(Date.now() - SWAP_WINDOW_MS).toISOString());
  }

  resetSwaps(userId: string): number {
    return Number(this.db.prepare("DELETE FROM device_swaps WHERE user_id = ?").run(userId).changes);
  }
}
