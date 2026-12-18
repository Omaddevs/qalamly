// Who has used the bot (bot_users): their language, whether they blocked the bot, and whether they
// are a bot admin. An admin got in with the panel's password (or was added by one who did); the row
// keeps that password's version, so changing the password ends bot admins too, as it ends the
// panel's other sessions.

import type { TelegramUser } from "../auth/telegram.js";
import { nowIso, type Db } from "../db.js";
import type { AppSettings } from "../settings.js";

export interface BotUserRow {
  telegram_id: string;
  name: string | null;
  username: string | null;
  lang: string | null;
  admin_version: number | null;
  blocked_at: string | null;
  created_at: string;
  last_seen_at: string | null;
}

export class BotUsers {
  constructor(private readonly db: Db, private readonly settings: AppSettings) {}

  byId(id: string): BotUserRow | undefined {
    return this.db.prepare("SELECT * FROM bot_users WHERE telegram_id = ?").get(id) as BotUserRow | undefined;
  }

  /** The sender's row, made on first contact; writing also shows that they can be reached again. */
  seen(from: TelegramUser): BotUserRow {
    const id = String(from.id);
    const name = [from.first_name, from.last_name].filter(Boolean).join(" ").slice(0, 80) || null;
    const now = nowIso();
    this.db.prepare(`
      INSERT INTO bot_users (telegram_id, name, username, created_at, last_seen_at) VALUES (?, ?, ?, ?, ?)
      ON CONFLICT(telegram_id) DO UPDATE SET name = excluded.name, username = excluded.username,
        last_seen_at = excluded.last_seen_at, blocked_at = NULL`).run(id, name, from.username?.slice(0, 64) ?? null, now, now);
    return this.byId(id) as BotUserRow;
  }

  setLang(id: string, lang: string): void {
    this.db.prepare("UPDATE bot_users SET lang = ? WHERE telegram_id = ?").run(lang, id);
  }

  setBlocked(id: string, blocked: boolean): void {
    this.db.prepare("UPDATE bot_users SET blocked_at = ? WHERE telegram_id = ?").run(blocked ? nowIso() : null, id);
  }

  /** The panel password's version now; null before the first one is stored. */
  private version(): number | null {
    return this.settings.get<{ version: number }>("admin_auth")?.version ?? null;
  }

  isAdmin(id: string): boolean {
    const v = this.version();
    return v !== null && this.byId(id)?.admin_version === v;
  }

  admins(): BotUserRow[] {
    const v = this.version();
    if (v === null) return [];
    return this.db.prepare("SELECT * FROM bot_users WHERE admin_version = ? ORDER BY created_at").all(v) as unknown as BotUserRow[];
  }

  /** Make someone an admin, also before they first open the bot. */
  addAdmin(id: string): void {
    const now = nowIso();
    this.db.prepare(`
      INSERT INTO bot_users (telegram_id, admin_version, created_at) VALUES (?, ?, ?)
      ON CONFLICT(telegram_id) DO UPDATE SET admin_version = excluded.admin_version`).run(id, this.version(), now);
  }

  removeAdmin(id: string): void {
    this.db.prepare("UPDATE bot_users SET admin_version = NULL WHERE telegram_id = ?").run(id);
  }

  /** Everyone a broadcast goes to. */
  reachable(): string[] {
    return (this.db.prepare("SELECT telegram_id FROM bot_users WHERE blocked_at IS NULL ORDER BY created_at").all() as { telegram_id: string }[])
      .map((r) => r.telegram_id);
  }
}
