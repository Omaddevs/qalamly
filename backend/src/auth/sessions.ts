// Two tokens:
//  - access token: a short-lived JWT (HS256) the add-in keeps in memory and sends as Bearer;
//  - refresh token: a long-lived random string in an httpOnly cookie, stored only as a hash.
// Every refresh replaces the refresh token. Presenting a replaced one means it was copied,
// so the whole chain ("family") is revoked and the user signs in again.

import { jwtVerify, SignJWT } from "jose";
import type { Config } from "../config.js";
import { isoIn, nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { randomId, sha256 } from "../lib/crypto.js";

const ISSUER = "qalam-plugin";
const AUDIENCE = "qalam-addin";
export const REFRESH_COOKIE = "qalam_rt";
/** A session's "last used" time is written at most this often. */
const USED_EVERY_MS = 5 * 60_000;

export interface SessionRow {
  id: string;
  user_id: string;
  family: string;
  token_hash: string;
  created_at: string;
  expires_at: string;
  revoked_at: string | null;
  revoked_reason: string | null;
  user_agent: string | null;
  ip: string | null;
  device_id: string | null;
  app: string | null;
  platform: string | null;
  last_used_at: string | null;
}

/** Why a session ended: the person signed out, removed the device, an admin ended it, a stolen token… */
export type RevokeReason = "logout" | "removed" | "replaced" | "admin" | "reused";

export interface ClientInfo {
  userAgent?: string;
  ip?: string;
  /** The add-in's own random id for this device (X-Qalam-Device), if it sent one. */
  deviceId?: string | null;
  app?: string | null;
  /** Office platform: PC, Mac, OfficeOnline, iOS, Android. */
  platform?: string | null;
}

export class Sessions {
  private readonly key: Uint8Array;

  constructor(private readonly db: Db, private readonly config: Config) {
    this.key = new TextEncoder().encode(config.JWT_SECRET);
  }

  get refreshTtlMs() {
    return this.config.REFRESH_TOKEN_TTL_DAYS * 24 * 3600_000;
  }

  /** A short-lived access token; `family` ties it to its session, so ending the session ends it too. */
  async accessToken(userId: string, family?: string): Promise<string> {
    return new SignJWT(family ? { sid: family } : {})
      .setProtectedHeader({ alg: "HS256" })
      .setSubject(userId)
      .setIssuer(ISSUER)
      .setAudience(AUDIENCE)
      .setIssuedAt()
      .setExpirationTime(`${this.config.ACCESS_TOKEN_TTL_MIN}m`)
      .sign(this.key);
  }

  /** The user id in a valid access token. */
  async verifyAccess(token: string): Promise<string> {
    return (await this.verifyAccessClaims(token)).userId;
  }

  /** The user id and issue time (Unix seconds) of a valid access token. */
  async verifyAccessClaims(token: string): Promise<{ userId: string; issuedAt: number; family: string | null }> {
    try {
      const { payload } = await jwtVerify(token, this.key, { issuer: ISSUER, audience: AUDIENCE, algorithms: ["HS256"] });
      if (!payload.sub) throw new Error("no subject");
      return { userId: payload.sub, issuedAt: payload.iat ?? 0, family: typeof payload.sid === "string" ? payload.sid : null };
    } catch {
      throw new AppError("UNAUTHORIZED", 401);
    }
  }

  /** End every session of the user (admin). */
  revokeAll(userId: string, reason: RevokeReason = "admin"): number {
    const res = this.db.prepare("UPDATE sessions SET revoked_at = ?, revoked_reason = ? WHERE user_id = ? AND revoked_at IS NULL").run(nowIso(), reason, userId);
    return Number(res.changes);
  }

  /** End a whole session (every token of its chain). Returns whether one was still running. */
  revokeFamily(family: string, reason: RevokeReason): boolean {
    const res = this.db.prepare("UPDATE sessions SET revoked_at = ?, revoked_reason = ? WHERE family = ? AND revoked_at IS NULL").run(nowIso(), reason, family);
    return Number(res.changes) > 0;
  }

  /** Start a new session. Returns the refresh token to put in the cookie, and the session's id. */
  create(userId: string, client: ClientInfo, family = randomId()): { token: string; family: string } {
    const token = randomId(32);
    const now = nowIso();
    this.db.prepare(`
      INSERT INTO sessions (id, user_id, family, token_hash, created_at, expires_at, user_agent, ip, device_id, app, platform, last_used_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(randomId(), userId, family, sha256(token), now, isoIn(this.refreshTtlMs),
      client.userAgent?.slice(0, 300) ?? null, client.ip ?? null, client.deviceId ?? null, client.app ?? null, client.platform ?? null, now);
    return { token, family };
  }

  /**
   * The running session of a refresh token, without using the token up. A token already replaced
   * means a copy: the whole chain ends. A session ended because its device was removed says so.
   */
  peek(token: string): SessionRow {
    const row = this.db.prepare("SELECT * FROM sessions WHERE token_hash = ?").get(sha256(token)) as SessionRow | undefined;
    if (!row) throw new AppError("NO_SESSION", 401);
    if (row.revoked_at) {
      if (this.endedAs(row.family) === "removed") throw new AppError("DEVICE_REMOVED", 401);
      // A replaced token came back: someone else has a copy. End every session of this chain.
      // (Outside a transaction on purpose: the error thrown next must not roll this back.)
      this.db.prepare("UPDATE sessions SET revoked_at = COALESCE(revoked_at, ?), revoked_reason = COALESCE(revoked_reason, 'reused') WHERE family = ?")
        .run(nowIso(), row.family);
      throw new AppError("NO_SESSION", 401);
    }
    if (row.expires_at < nowIso()) throw new AppError("NO_SESSION", 401);
    return row;
  }

  /** Why a session's chain ended (null while it runs). */
  endedAs(family: string): string | null {
    const last = this.db.prepare("SELECT revoked_at, revoked_reason FROM sessions WHERE family = ? ORDER BY rowid DESC LIMIT 1").get(family) as
      { revoked_at: string | null; revoked_reason: string | null } | undefined;
    if (!last) return "gone";
    return last.revoked_at ? (last.revoked_reason ?? "rotated") : null;
  }

  /**
   * Exchange a refresh token for a new one. The session keeps its device; one started before devices
   * were recorded takes the device of this request. Returns the user id, the new token and the session.
   */
  rotate(token: string, client: ClientInfo): { userId: string; token: string; family: string } {
    const row = this.peek(token);
    return tx(this.db, () => {
      // Only one of two parallel refreshes with the same token may win.
      const used = this.db.prepare("UPDATE sessions SET revoked_at = ? WHERE id = ? AND revoked_at IS NULL").run(nowIso(), row.id);
      if (Number(used.changes) === 0) throw new AppError("NO_SESSION", 401);
      const next = this.create(row.user_id, {
        userAgent: client.userAgent,
        ip: client.ip,
        deviceId: row.device_id ?? client.deviceId,
        app: row.app ?? client.app,
        platform: client.platform ?? row.platform,
      }, row.family);
      return { userId: row.user_id, ...next };
    });
  }

  /**
   * Whether the session of an access token still runs; DEVICE_REMOVED when its device was removed.
   * Marks it used at most every few minutes.
   */
  assertLive(family: string, userId: string): void {
    const row = this.db.prepare("SELECT id, revoked_at, revoked_reason, last_used_at, expires_at FROM sessions WHERE family = ? AND user_id = ? ORDER BY rowid DESC LIMIT 1")
      .get(family, userId) as Pick<SessionRow, "id" | "revoked_at" | "revoked_reason" | "last_used_at" | "expires_at"> | undefined;
    if (!row) throw new AppError("UNAUTHORIZED", 401);
    if (row.revoked_at) throw new AppError(row.revoked_reason === "removed" ? "DEVICE_REMOVED" : "UNAUTHORIZED", 401);
    if (row.expires_at < nowIso()) throw new AppError("UNAUTHORIZED", 401);
    if (!row.last_used_at || Date.now() - Date.parse(row.last_used_at) > USED_EVERY_MS) {
      this.db.prepare("UPDATE sessions SET last_used_at = ? WHERE id = ?").run(nowIso(), row.id);
    }
  }

  /** End the session of this refresh token (sign out). */
  revoke(token: string): void {
    const row = this.db.prepare("SELECT family FROM sessions WHERE token_hash = ?").get(sha256(token)) as { family: string } | undefined;
    if (row) this.revokeFamily(row.family, "logout");
  }
}
