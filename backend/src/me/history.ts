// The add-in's history on the server, so it is the same on every device of the account. On for
// every account unless the user turns it off (users.history_off): then nothing of it reaches the
// server, and what was kept is deleted. Items are the add-in's own JSON (a chat or a tool result),
// stored as they come; the server only orders the changes.
//
//   GET    /me/history/settings          → { sync }
//   PUT    /me/history/settings { sync } → { sync }          (false deletes every item)
//   GET    /me/history?since=<seq>       → { items: [{ id, kind, app, rev, deleted, data? }], cursor, more }
//   PUT    /me/history/items { items: [{ id, kind, app, rev, deleted?, data? }] } → { cursor, applied }
//   DELETE /me/history                   → { deleted }       (everything, sync stays as it is)
//
// Last write wins by rev (the add-in's change time); a delete is kept as a tombstone for
// TOMBSTONE_DAYS so other devices remove the item too.

import type { FastifyInstance } from "fastify";
import { z } from "zod";
import { requireUser } from "../auth/guard.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";

export const HISTORY_LIMITS = {
  /** One item's JSON. A chat is kept without its pictures and PDFs (the add-in leaves them out). */
  itemChars: 600_000,
  /** Items in one PUT. */
  batch: 100,
  /** Everything one account keeps; past it the oldest changes go first. */
  totalChars: 60_000_000,
  /** Items in one GET page. */
  page: 200,
};
const TOMBSTONE_DAYS = 90;
const BODY_LIMIT = 16 * 1024 * 1024;

const itemBody = z.object({
  id: z.string().regex(/^[A-Za-z0-9_-]{4,64}$/),
  kind: z.enum(["chat", "activity"]),
  app: z.enum(["word", "excel", "powerpoint", "web"]),
  rev: z.number().int().min(0).max(8_640_000_000_000_000),
  deleted: z.boolean().optional(),
  data: z.record(z.string(), z.unknown()).optional(),
}).refine((i) => i.deleted || i.data, "data is required unless deleted");

const putBody = z.object({ items: z.array(itemBody).min(1).max(HISTORY_LIMITS.batch) });
const settingsBody = z.object({ sync: z.boolean() });

interface ItemRow { id: string; kind: string; app: string; rev: number; seq: number; data: string | null }

export class History {
  constructor(private readonly db: Db) {}

  syncOn(userId: string): boolean {
    const row = this.db.prepare("SELECT history_off FROM users WHERE id = ?").get(userId) as { history_off: number } | undefined;
    return !!row && !row.history_off;
  }

  setSync(userId: string, on: boolean): void {
    tx(this.db, () => {
      this.db.prepare("UPDATE users SET history_off = ? WHERE id = ?").run(on ? 0 : 1, userId);
      if (!on) this.db.prepare("DELETE FROM history_items WHERE user_id = ?").run(userId);
    });
  }

  clear(userId: string): number {
    return Number(this.db.prepare("DELETE FROM history_items WHERE user_id = ?").run(userId).changes);
  }

  /** The account's last change number; it only grows, also when items are deleted. */
  private cursor(userId: string): number {
    const row = this.db.prepare("SELECT history_seq FROM users WHERE id = ?").get(userId) as { history_seq: number } | undefined;
    return Number(row?.history_seq ?? 0);
  }

  /** Changes after `since`, oldest first. */
  changes(userId: string, since: number): { items: { id: string; kind: string; app: string; rev: number; deleted: boolean; data?: unknown }[]; cursor: number; more: boolean; reset?: boolean } {
    // A cursor from before the history was emptied (or from another server): start again.
    if (since > this.cursor(userId)) return { items: [], cursor: 0, more: true, reset: true };
    const rows = this.db.prepare("SELECT id, kind, app, rev, seq, data FROM history_items WHERE user_id = ? AND seq > ? ORDER BY seq LIMIT ?")
      .all(userId, since, HISTORY_LIMITS.page + 1) as unknown as ItemRow[];
    const more = rows.length > HISTORY_LIMITS.page;
    const page = rows.slice(0, HISTORY_LIMITS.page);
    return {
      items: page.map((r) => ({
        id: r.id, kind: r.kind, app: r.app, rev: Number(r.rev), deleted: r.data === null,
        ...(r.data === null ? {} : { data: JSON.parse(r.data) as unknown }),
      })),
      cursor: page.length ? Number(page[page.length - 1]?.seq) : since,
      more,
    };
  }

  /** Writes the items newer than what is kept; returns how many went in. */
  put(userId: string, items: z.infer<typeof itemBody>[]): { cursor: number; applied: number } {
    return tx(this.db, () => {
      let seq = this.cursor(userId);
      let applied = 0;
      const now = nowIso();
      const get = this.db.prepare("SELECT rev FROM history_items WHERE user_id = ? AND id = ?");
      const upsert = this.db.prepare(`INSERT INTO history_items (user_id, id, kind, app, rev, seq, data, size, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT (user_id, id) DO UPDATE SET kind = excluded.kind, app = excluded.app, rev = excluded.rev,
          seq = excluded.seq, data = excluded.data, size = excluded.size, updated_at = excluded.updated_at`);
      for (const item of items) {
        const prev = get.get(userId, item.id) as { rev: number } | undefined;
        if (prev && Number(prev.rev) > item.rev) continue;
        const data = item.deleted ? null : JSON.stringify(item.data);
        upsert.run(userId, item.id, item.kind, item.app, item.rev, ++seq, data, data?.length ?? 0, now);
        applied++;
      }
      this.db.prepare("UPDATE users SET history_seq = ? WHERE id = ?").run(seq, userId);
      this.prune(userId);
      return { cursor: seq, applied };
    });
  }

  /** Old tombstones go, and past the account's size the least recently changed items. */
  private prune(userId: string): void {
    const cutoff = new Date(Date.now() - TOMBSTONE_DAYS * 86_400_000).toISOString();
    this.db.prepare("DELETE FROM history_items WHERE user_id = ? AND data IS NULL AND updated_at < ?").run(userId, cutoff);
    const total = Number((this.db.prepare("SELECT COALESCE(SUM(size), 0) AS n FROM history_items WHERE user_id = ?").get(userId) as { n: number }).n);
    if (total <= HISTORY_LIMITS.totalChars) return;
    let over = total - HISTORY_LIMITS.totalChars;
    const rows = this.db.prepare("SELECT id, size FROM history_items WHERE user_id = ? AND data IS NOT NULL ORDER BY seq").all(userId) as unknown as { id: string; size: number }[];
    const del = this.db.prepare("DELETE FROM history_items WHERE user_id = ? AND id = ?");
    for (const r of rows) {
      if (over <= 0) break;
      del.run(userId, r.id);
      over -= Number(r.size);
    }
  }
}

export async function historyRoutes(app: FastifyInstance, s: Services) {
  const history = new History(s.db);

  app.get("/me/history/settings", async (req) => {
    const user = await requireUser(s, req);
    return { sync: history.syncOn(user.id) };
  });

  app.put("/me/history/settings", async (req) => {
    const user = await requireUser(s, req);
    const body = parseBody(settingsBody, req.body);
    history.setSync(user.id, body.sync);
    return { sync: body.sync };
  });

  app.get("/me/history", async (req) => {
    const user = await requireUser(s, req);
    if (!history.syncOn(user.id)) throw new AppError("HISTORY_SYNC_OFF", 409);
    const since = Number((req.query as { since?: string }).since ?? 0);
    return history.changes(user.id, Number.isFinite(since) && since > 0 ? Math.floor(since) : 0);
  });

  app.put("/me/history/items", { bodyLimit: BODY_LIMIT }, async (req) => {
    const user = await requireUser(s, req);
    if (!history.syncOn(user.id)) throw new AppError("HISTORY_SYNC_OFF", 409);
    const body = parseBody(putBody, req.body);
    for (const item of body.items) {
      if (item.data && JSON.stringify(item.data).length > HISTORY_LIMITS.itemChars) throw new AppError("VALIDATION", 400, { details: `items (${item.id} is too large)` });
    }
    return history.put(user.id, body.items);
  });

  app.delete("/me/history", async (req) => {
    const user = await requireUser(s, req);
    return { deleted: history.clear(user.id) };
  });
}
