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

interface SessionRow {
  id: string;
  user_id: string;
  family: string;
  token_hash: string;
  expires_at: string;
  revoked_at: string | null;
}

export interface ClientInfo {
  userAgent?: string;
  ip?: string;
}

export class Sessions {
  private readonly key: Uint8Array;

  constructor(private readonly db: Db, private readonly config: Config) {
    this.key = new TextEncoder().encode(config.JWT_SECRET);
  }

  get refreshTtlMs() {
    return this.config.REFRESH_TOKEN_TTL_DAYS * 24 * 3600_000;
  }

  async accessToken(userId: string): Promise<string> {
    return new SignJWT({})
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
  async verifyAccessClaims(token: string): Promise<{ userId: string; issuedAt: number }> {
    try {
      const { payload } = await jwtVerify(token, this.key, { issuer: ISSUER, audience: AUDIENCE, algorithms: ["HS256"] });
      if (!payload.sub) throw new Error("no subject");
      return { userId: payload.sub, issuedAt: payload.iat ?? 0 };
    } catch {
      throw new AppError("UNAUTHORIZED", 401);
    }
  }

  /** End every session of the user (admin). */
  revokeAll(userId: string): number {
    const res = this.db.prepare("UPDATE sessions SET revoked_at = ? WHERE user_id = ? AND revoked_at IS NULL").run(nowIso(), userId);
    return Number(res.changes);
  }

  /** Start a new session. Returns the refresh token to put in the cookie. */
  create(userId: string, client: ClientInfo, family = randomId()): string {
    const token = randomId(32);
    this.db.prepare(`
      INSERT INTO sessions (id, user_id, family, token_hash, created_at, expires_at, user_agent, ip)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(randomId(), userId, family, sha256(token), nowIso(), isoIn(this.refreshTtlMs),
      client.userAgent?.slice(0, 300) ?? null, client.ip ?? null);
    return token;
  }

  /** Exchange a refresh token for a new one. Returns the user id and the new token. */
  rotate(token: string, client: ClientInfo): { userId: string; token: string } {
    const row = this.db.prepare("SELECT * FROM sessions WHERE token_hash = ?").get(sha256(token)) as SessionRow | undefined;
    if (!row) throw new AppError("NO_SESSION", 401);
    if (row.revoked_at) {
      // A replaced token came back: someone else has a copy. End every session of this chain.
      // (Outside a transaction on purpose: the error thrown next must not roll this back.)
      this.db.prepare("UPDATE sessions SET revoked_at = COALESCE(revoked_at, ?) WHERE family = ?").run(nowIso(), row.family);
      throw new AppError("NO_SESSION", 401);
    }
    if (row.expires_at < nowIso()) throw new AppError("NO_SESSION", 401);
    return tx(this.db, () => {
      // Only one of two parallel refreshes with the same token may win.
      const used = this.db.prepare("UPDATE sessions SET revoked_at = ? WHERE id = ? AND revoked_at IS NULL").run(nowIso(), row.id);
      if (Number(used.changes) === 0) throw new AppError("NO_SESSION", 401);
      return { userId: row.user_id, token: this.create(row.user_id, client, row.family) };
    });
  }

  /** End the session of this refresh token (sign out). */
  revoke(token: string): void {
    this.db.prepare("UPDATE sessions SET revoked_at = COALESCE(revoked_at, ?) WHERE token_hash = ?").run(nowIso(), sha256(token));
  }
}
