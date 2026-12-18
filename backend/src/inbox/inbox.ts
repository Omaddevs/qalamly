// The inbox: what the team tells users, and what users tell the team.
//
// Notifications. The admin writes one (a title, a text, a kind and an optional link) for everyone,
// for paying or free accounts, for one app's users, or for a single account. A group notification
// is matched when the add-in asks, so an account made a few days later still sees it; one made
// long after does not get the old news (NEWS_BEFORE_SIGNUP_MS). Each account's reads are kept,
// which is how the panel counts who saw it. A notification may end (expires_at) or be taken back.
//
// Support. One conversation per account, as in a messenger: the user writes from the add-in, the
// team answers from the panel (or starts the conversation itself). Each side has an unread count
// and the time it last read the other's messages, so both see "read". A new message from a user
// is announced in the team's Telegram chat; an answer goes to the user's Telegram too when the
// account is linked and the admin asks for it.

import type { FastifyBaseLogger } from "fastify";
import type { TelegramApi } from "../auth/telegram.js";
import type { UserRow } from "../auth/users.js";
import { PRODUCT_LABEL, type Product } from "../billing/products.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { randomId } from "../lib/crypto.js";
import type { AppSettings } from "../settings.js";

export const NOTE_KINDS = ["info", "update", "promo", "warning"] as const;
export type NoteKind = (typeof NOTE_KINDS)[number];
export const AUDIENCES = ["all", "paid", "free", "user"] as const;
export type Audience = (typeof AUDIENCES)[number];

export const TITLE_MAX = 120;
export const BODY_MAX = 2000;
export const SUPPORT_MAX = 2000;
/** Messages a user may send in 24 hours. */
export const SUPPORT_DAILY = 40;
/** A picture on a support message: at most this big, and this many a user sends in 24 hours. */
export const IMAGE_MAX_MB = 5;
export const IMAGES_DAILY = 15;
/** How many notifications the add-in gets at once (newest first). */
export const INBOX_SIZE = 30;
/** Group notifications older than this before an account was made are not shown to it. */
export const NEWS_BEFORE_SIGNUP_MS = 7 * 24 * 3600_000;
const SNIPPET = 160;

export interface NotificationRow {
  id: string;
  audience: Audience;
  user_id: string | null;
  app: Product | null;
  kind: NoteKind;
  title: string;
  body: string;
  link_url: string | null;
  link_label: string | null;
  created_at: string;
  expires_at: string | null;
  deleted_at: string | null;
}

export interface ThreadRow {
  user_id: string;
  status: "open" | "closed";
  last_author: "user" | "admin";
  last_text: string;
  admin_unread: number;
  user_unread: number;
  admin_read_at: string | null;
  user_read_at: string | null;
  created_at: string;
  updated_at: string;
}

export interface MessageRow {
  id: number;
  user_id: string;
  author: "user" | "admin";
  body: string;
  app: string | null;
  platform: string | null;
  version: string | null;
  created_at: string;
  image_mime: string | null;
  image_size: number | null;
  image_w: number | null;
  image_h: number | null;
}

/** A picture to keep with a message: checked bytes, and the size the sender measured. */
export interface Picture {
  bytes: Buffer;
  mime: string;
  w: number | null;
  h: number | null;
}

/** The picture's type from its first bytes: only what every browser shows (no HEIC, no SVG). */
export function imageType(bytes: Buffer): string | null {
  const head = (n: number) => bytes.subarray(0, n).toString("latin1");
  if (bytes[0] === 0x89 && head(4).slice(1) === "PNG") return "image/png";
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return "image/jpeg";
  if (head(4) === "RIFF" && bytes.subarray(8, 12).toString("latin1") === "WEBP") return "image/webp";
  if (head(6) === "GIF87a" || head(6) === "GIF89a") return "image/gif";
  return null;
}

/** Decode and check a picture sent as base64; throws IMAGE_TOO_BIG / IMAGE_TYPE. */
export function readPicture(input: { data: string; w?: number; h?: number }): Picture {
  const bytes = Buffer.from(input.data, "base64");
  if (bytes.length > IMAGE_MAX_MB * 1024 * 1024) throw new AppError("IMAGE_TOO_BIG", 413, { mb: IMAGE_MAX_MB });
  const mime = bytes.length ? imageType(bytes) : null;
  if (!mime) throw new AppError("IMAGE_TYPE", 415);
  const dim = (v: number | undefined) => (v && Number.isInteger(v) && v > 0 && v <= 20_000 ? v : null);
  return { bytes, mime, w: dim(input.w), h: dim(input.h) };
}

/** Plain text: no control characters, at most one blank line in a row, trimmed. */
export function cleanText(s: string): string {
  return s
    .replace(/\r\n?/g, "\n")
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b-\u001f\u007f​-‏‪-‮⁦-⁩]/g, "")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

const esc = (s: unknown) => String(s ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c] as string);
const snippet = (s: string) => (s.length > SNIPPET ? `${s.slice(0, SNIPPET - 1)}…` : s).replace(/\s+/g, " ");
/** The conversation list's line for a message: its text, marked when a picture came with it. */
const lastLine = (body: string, image: boolean) => snippet(image ? (body ? `📷 ${body}` : "📷 Rasm") : body);

export const noteOut = (n: NotificationRow & { read_at?: string | null }) => ({
  id: n.id,
  kind: n.kind,
  title: n.title,
  body: n.body,
  link: n.link_url ? { url: n.link_url, label: n.link_label } : null,
  createdAt: n.created_at,
  expiresAt: n.expires_at,
  read: !!n.read_at,
});

export const messageOut = (m: MessageRow) => ({
  id: m.id, author: m.author, body: m.body, createdAt: m.created_at,
  image: m.image_mime ? { mime: m.image_mime, size: m.image_size ?? 0, w: m.image_w, h: m.image_h } : null,
});

/** The user's side of the conversation. */
export const userThreadOut = (t: ThreadRow | undefined) => ({
  status: t?.status ?? "open",
  unread: t?.user_unread ?? 0,
  /** The team read the user's messages up to this time. */
  teamReadAt: t?.admin_read_at ?? null,
  updatedAt: t?.updated_at ?? null,
  lastAuthor: t?.last_author ?? null,
});

export const adminThreadOut = (t: ThreadRow) => ({
  status: t.status,
  lastAuthor: t.last_author,
  lastText: t.last_text,
  unread: t.admin_unread,
  userUnread: t.user_unread,
  userReadAt: t.user_read_at,
  createdAt: t.created_at,
  updatedAt: t.updated_at,
});

export interface NewNotification {
  audience: Audience;
  userId: string | null;
  app: Product | null;
  kind: NoteKind;
  title: string;
  body: string;
  link: { url: string; label: string } | null;
  expiresAt: string | null;
}

export class Inbox {
  log: FastifyBaseLogger | null = null;

  constructor(private readonly s: { db: Db; telegram: TelegramApi | null; settings: AppSettings }) {}

  private get db() {
    return this.s.db;
  }

  /* ───────── notifications ───────── */

  /** What `user` sees in `app`: the newest notifications meant for them, each marked read or not. */
  notificationsFor(user: Pick<UserRow, "id" | "created_at">, app: Product, now = nowIso()) {
    const paid = (product: Product | null) => !!this.db.prepare(
      `SELECT 1 FROM subscriptions WHERE user_id = ? AND expires_at > ? ${product ? "AND product = ?" : ""} LIMIT 1`,
    ).get(...[user.id, now, ...(product ? [product] : [])]);
    const since = new Date(Date.parse(user.created_at) - NEWS_BEFORE_SIGNUP_MS).toISOString();
    const rows = this.db.prepare(`
      SELECT n.*, r.read_at FROM notifications n
      LEFT JOIN notification_reads r ON r.notification_id = n.id AND r.user_id = :uid
      WHERE n.deleted_at IS NULL AND (n.expires_at IS NULL OR n.expires_at > :now)
        AND (n.app IS NULL OR n.app = :app)
        AND ((n.audience = 'user' AND n.user_id = :uid)
          OR (n.audience <> 'user' AND n.created_at >= :since AND (
                n.audience = 'all'
             OR (n.audience = 'paid' AND (CASE WHEN n.app IS NULL THEN :paidAny ELSE :paidApp END) = 1)
             OR (n.audience = 'free' AND (CASE WHEN n.app IS NULL THEN :paidAny ELSE :paidApp END) = 0))))
      ORDER BY n.created_at DESC LIMIT :limit`).all({
      uid: user.id, now, app, since, paidAny: paid(null) ? 1 : 0, paidApp: paid(app) ? 1 : 0, limit: INBOX_SIZE,
    }) as unknown as (NotificationRow & { read_at: string | null })[];
    return rows.map(noteOut);
  }

  /** Mark notifications read; only those the user can see count (ids of others are ignored). */
  markRead(user: Pick<UserRow, "id" | "created_at">, app: Product, ids: string[] | "all"): number {
    const visible = new Set(this.notificationsFor(user, app).filter((n) => !n.read).map((n) => n.id));
    const pick = ids === "all" ? [...visible] : ids.filter((id) => visible.has(id));
    const at = nowIso();
    const ins = this.db.prepare("INSERT OR IGNORE INTO notification_reads (notification_id, user_id, read_at) VALUES (?, ?, ?)");
    tx(this.db, () => { for (const id of pick) ins.run(id, user.id, at); });
    return pick.length;
  }

  create(input: NewNotification): NotificationRow {
    const id = `ntf_${randomId(9)}`;
    this.db.prepare(`
      INSERT INTO notifications (id, audience, user_id, app, kind, title, body, link_url, link_label, created_at, expires_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`).run(
      id, input.audience, input.audience === "user" ? input.userId : null, input.app, input.kind,
      input.title, input.body, input.link?.url ?? null, input.link?.label ?? null, nowIso(), input.expiresAt,
    );
    return this.noteById(id) as NotificationRow;
  }

  noteById(id: string): NotificationRow | undefined {
    return this.db.prepare("SELECT * FROM notifications WHERE id = ?").get(id) as NotificationRow | undefined;
  }

  /** Take a notification back: it disappears from every add-in at its next look. */
  remove(id: string): NotificationRow {
    const res = this.db.prepare("UPDATE notifications SET deleted_at = ? WHERE id = ? AND deleted_at IS NULL").run(nowIso(), id);
    if (Number(res.changes) === 0) throw new AppError("NOT_FOUND", 404);
    return this.noteById(id) as NotificationRow;
  }

  /** How many accounts a notification for this group reaches (not blocked). */
  audienceSize(audience: Audience, app: Product | null, userId: string | null = null): number {
    if (audience === "user") {
      return userId && this.db.prepare("SELECT 1 FROM users WHERE id = ? AND blocked_at IS NULL").get(userId) ? 1 : 0;
    }
    const paid = `EXISTS (SELECT 1 FROM subscriptions sb WHERE sb.user_id = u.id AND sb.expires_at > :now ${app ? "AND sb.product = :app" : ""})`;
    const where = [
      "u.blocked_at IS NULL",
      app ? "(u.first_app = :app OR u.last_app = :app OR EXISTS (SELECT 1 FROM product_usage pu WHERE pu.user_id = u.id AND pu.product = :app))" : null,
      audience === "paid" ? paid : audience === "free" ? `NOT ${paid}` : null,
    ].filter(Boolean).join(" AND ");
    // node:sqlite refuses a named parameter the statement does not use.
    const params: Record<string, string> = {};
    if (audience !== "all") params.now = nowIso();
    if (app) params.app = app;
    return (this.db.prepare(`SELECT COUNT(*) AS n FROM users u WHERE ${where}`).get(params) as { n: number }).n;
  }

  /** The panel's list: newest first, with how many read each one. */
  adminList(page: number, limit: number) {
    const total = (this.db.prepare("SELECT COUNT(*) AS n FROM notifications WHERE deleted_at IS NULL").get() as { n: number }).n;
    const rows = this.db.prepare(`
      SELECT n.*, (SELECT COUNT(*) FROM notification_reads r WHERE r.notification_id = n.id) AS reads,
             u.name AS user_name, u.email AS user_email, u.phone AS user_phone, u.avatar_url AS user_avatar
      FROM notifications n LEFT JOIN users u ON u.id = n.user_id
      WHERE n.deleted_at IS NULL ORDER BY n.created_at DESC LIMIT ? OFFSET ?`).all(limit, (page - 1) * limit) as unknown as (NotificationRow & {
      reads: number; user_name: string | null; user_email: string | null; user_phone: string | null; user_avatar: string | null;
    })[];
    const now = nowIso();
    return {
      total, page, limit,
      items: rows.map((n) => ({
        ...noteOut(n),
        audience: n.audience,
        app: n.app,
        reads: n.reads,
        reach: this.audienceSize(n.audience, n.app, n.user_id),
        expired: !!n.expires_at && n.expires_at <= now,
        user: n.user_id ? { id: n.user_id, name: n.user_name, email: n.user_email, phone: n.user_phone, avatarUrl: n.user_avatar } : null,
      })),
    };
  }

  /** A personal notification also goes to the user's Telegram when asked and linked. */
  async telegramNote(user: UserRow, n: NotificationRow): Promise<boolean> {
    if (!this.s.telegram || !user.telegram_id) return false;
    const icon = { info: "💡", update: "✨", promo: "🎁", warning: "⚠️" }[n.kind];
    const text = [`${icon} <b>${esc(n.title)}</b>`, "", esc(n.body), n.link_url ? `\n🔗 ${esc(n.link_url)}` : null].filter((x) => x !== null).join("\n");
    try {
      await this.s.telegram.sendMessage(user.telegram_id, text);
      return true;
    } catch (err) {
      this.log?.warn({ err }, "inbox: telegram notification failed");
      return false;
    }
  }

  /* ───────── support ───────── */

  thread(userId: string): ThreadRow | undefined {
    return this.db.prepare("SELECT * FROM support_threads WHERE user_id = ?").get(userId) as ThreadRow | undefined;
  }

  /** The conversation, oldest first: the latest `limit` messages, or only those after `after`. */
  messages(userId: string, after = 0, limit = 200): MessageRow[] {
    const rows = this.db.prepare(`
      SELECT * FROM support_messages WHERE user_id = ? AND id > ? ORDER BY id DESC LIMIT ?`).all(userId, after, limit) as unknown as MessageRow[];
    return rows.reverse();
  }

  /** A message from the user: the conversation opens again and the team is told. */
  userSend(
    user: UserRow, text: string, env: { app: string | null; platform: string | null; version: string | null }, image: Picture | null = null,
  ): { message: MessageRow; thread: ThreadRow } {
    const body = cleanText(text);
    if (!body && !image) throw new AppError("VALIDATION", 400, { details: "text" });
    const dayAgo = new Date(Date.now() - 24 * 3600_000).toISOString();
    const sent = this.db.prepare(`
      SELECT COUNT(*) AS n, COUNT(image_mime) AS images FROM support_messages WHERE user_id = ? AND author = 'user' AND created_at > ?`)
      .get(user.id, dayAgo) as { n: number; images: number };
    if (sent.n >= SUPPORT_DAILY) throw new AppError("SUPPORT_LIMIT", 429);
    if (image && sent.images >= IMAGES_DAILY) throw new AppError("SUPPORT_IMAGE_LIMIT", 429);
    const now = nowIso();
    const id = tx(this.db, () => {
      const id = this.insert(user.id, "user", body, now, image, env);
      this.db.prepare(`
        INSERT INTO support_threads (user_id, status, last_author, last_text, admin_unread, user_unread, user_read_at, created_at, updated_at)
        VALUES (:uid, 'open', 'user', :text, 1, 0, :now, :now, :now)
        ON CONFLICT(user_id) DO UPDATE SET status = 'open', last_author = 'user', last_text = :text,
          admin_unread = admin_unread + 1, user_unread = 0, user_read_at = :now, updated_at = :now`)
        .run({ uid: user.id, text: lastLine(body, !!image), now });
      return id;
    });
    const message = this.message(id) as MessageRow;
    const thread = this.thread(user.id) as ThreadRow;
    this.announce(user, message, thread);
    return { message, thread };
  }

  /** Tell the team's Telegram chat (the payments chat) about a user's message. */
  private announce(u: UserRow, m: MessageRow, t: ThreadRow): void {
    const chat = this.s.settings.paymentsChat()?.id;
    if (!this.s.telegram || !chat) return;
    const where = [m.app && PRODUCT_LABEL[m.app as Product], m.platform, m.version].filter(Boolean).join(" · ");
    const text = [
      `🆘 <b>Yordam: yangi xabar</b>${t.admin_unread > 1 ? ` (${t.admin_unread} ta javobsiz)` : ""}`,
      "",
      `👤 ${esc(u.name || u.email || u.phone || u.id)}${u.email && u.name ? ` · ${esc(u.email)}` : ""}`,
      where ? `💻 ${esc(where)}` : null,
      "",
      m.body ? `💬 ${esc(m.body.length > 1200 ? `${m.body.slice(0, 1200)}…` : m.body)}` : null,
      m.image_mime ? "📷 Rasm biriktirilgan — panelda koʻring." : null,
      "",
      "Javob berish: admin panel → Yordam.",
    ].filter((x) => x !== null).join("\n");
    this.s.telegram.sendMessage(chat, text).catch((err: unknown) => this.log?.warn({ err }, "inbox: team notify failed"));
  }

  /** The team's message: an answer, or the start of a conversation. */
  async adminSend(user: UserRow, text: string, telegram: boolean, image: Picture | null = null): Promise<{ message: MessageRow; thread: ThreadRow; telegram: boolean }> {
    const body = cleanText(text);
    if (!body && !image) throw new AppError("VALIDATION", 400, { details: "text" });
    // Someone who last wrote from the bot waits for the answer there.
    const last = this.db.prepare("SELECT platform FROM support_messages WHERE user_id = ? AND author = 'user' ORDER BY id DESC LIMIT 1").get(user.id) as { platform: string | null } | undefined;
    const toTelegram = telegram || last?.platform === "Telegram";
    const now = nowIso();
    const id = tx(this.db, () => {
      const id = this.insert(user.id, "admin", body, now, image);
      this.db.prepare(`
        INSERT INTO support_threads (user_id, status, last_author, last_text, admin_unread, user_unread, admin_read_at, created_at, updated_at)
        VALUES (:uid, 'open', 'admin', :text, 0, 1, :now, :now, :now)
        ON CONFLICT(user_id) DO UPDATE SET last_author = 'admin', last_text = :text,
          admin_unread = 0, user_unread = user_unread + 1, admin_read_at = :now, updated_at = :now`)
        .run({ uid: user.id, text: lastLine(body, !!image), now });
      return id;
    });
    const message = this.message(id) as MessageRow;
    let sent = false;
    if (toTelegram && this.s.telegram && user.telegram_id) {
      try {
        await this.s.telegram.sendMessage(user.telegram_id, [
          "💬 <b>Qalamly jamoasidan javob</b>", "", body ? esc(body) : null, image ? "📷 Rasm yuborildi — add-in'da koʻring." : null,
          "", "<i>Javob yozish: shu yerda «🆘 Yordam» yoki add-in → 🔔 → Yordam.</i>",
        ].filter((x) => x !== null).join("\n"));
        sent = true;
      } catch (err) {
        this.log?.warn({ err }, "inbox: telegram answer failed");
      }
    }
    return { message, thread: this.thread(user.id) as ThreadRow, telegram: sent };
  }

  /** Write a message (and its picture); returns its id. Runs inside the caller's transaction. */
  private insert(
    userId: string, author: "user" | "admin", body: string, now: string, image: Picture | null,
    env: { app: string | null; platform: string | null; version: string | null } = { app: null, platform: null, version: null },
  ): number {
    const res = this.db.prepare(`
      INSERT INTO support_messages (user_id, author, body, app, platform, version, created_at, image_mime, image_size, image_w, image_h)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`).run(
      userId, author, body, env.app, env.platform, env.version, now,
      image?.mime ?? null, image?.bytes.length ?? null, image?.w ?? null, image?.h ?? null,
    );
    const id = Number(res.lastInsertRowid);
    if (image) this.db.prepare("INSERT INTO support_images (message_id, data) VALUES (?, ?)").run(id, image.bytes);
    return id;
  }

  message(id: number): MessageRow | undefined {
    return this.db.prepare("SELECT * FROM support_messages WHERE id = ?").get(id) as unknown as MessageRow | undefined;
  }

  /** A message's picture, with whose conversation it is in. */
  image(messageId: number): { data: Buffer; mime: string; userId: string } | null {
    const row = this.db.prepare(`
      SELECT i.data, m.image_mime AS mime, m.user_id FROM support_images i JOIN support_messages m ON m.id = i.message_id WHERE i.message_id = ?`)
      .get(messageId) as { data: Uint8Array; mime: string; user_id: string } | undefined;
    return row ? { data: Buffer.from(row.data), mime: row.mime, userId: row.user_id } : null;
  }

  userRead(userId: string): void {
    this.db.prepare("UPDATE support_threads SET user_unread = 0, user_read_at = ? WHERE user_id = ?").run(nowIso(), userId);
  }

  adminRead(userId: string): void {
    this.db.prepare("UPDATE support_threads SET admin_unread = 0, admin_read_at = ? WHERE user_id = ? AND admin_unread > 0").run(nowIso(), userId);
  }

  setStatus(userId: string, status: "open" | "closed"): ThreadRow {
    const res = this.db.prepare("UPDATE support_threads SET status = ?, admin_unread = CASE WHEN ? = 'closed' THEN 0 ELSE admin_unread END WHERE user_id = ?")
      .run(status, status, userId);
    if (Number(res.changes) === 0) throw new AppError("NOT_FOUND", 404);
    return this.thread(userId) as ThreadRow;
  }

  /** The panel's conversations: unanswered first, then the latest. */
  adminThreads(q: { status: "open" | "closed" | "unread" | "all"; q: string; page: number; limit: number }) {
    const where: string[] = [];
    const args: Record<string, string | number> = {};
    if (q.status === "open" || q.status === "closed") { where.push("t.status = :status"); args.status = q.status; }
    if (q.status === "unread") where.push("t.admin_unread > 0");
    if (q.q) {
      where.push("(u.name LIKE :q OR u.email LIKE :q OR u.phone LIKE :q OR t.last_text LIKE :q)");
      args.q = `%${q.q.replace(/[%_]/g, "")}%`;
    }
    const w = where.length ? `WHERE ${where.join(" AND ")}` : "";
    const total = (this.db.prepare(`SELECT COUNT(*) AS n FROM support_threads t JOIN users u ON u.id = t.user_id ${w}`).get(args) as { n: number }).n;
    const rows = this.db.prepare(`
      SELECT t.*, u.name, u.email, u.phone, u.avatar_url, u.last_app, u.last_platform,
             (SELECT COUNT(*) FROM support_messages m WHERE m.user_id = t.user_id) AS messages
      FROM support_threads t JOIN users u ON u.id = t.user_id ${w}
      ORDER BY (t.admin_unread > 0) DESC, t.updated_at DESC LIMIT :limit OFFSET :offset`)
      .all({ ...args, limit: q.limit, offset: (q.page - 1) * q.limit }) as unknown as (ThreadRow & {
      name: string | null; email: string | null; phone: string | null; avatar_url: string | null;
      last_app: string | null; last_platform: string | null; messages: number;
    })[];
    const counts = this.db.prepare(`
      SELECT COALESCE(SUM(status = 'open'), 0) AS open, COALESCE(SUM(status = 'closed'), 0) AS closed,
             COALESCE(SUM(admin_unread > 0), 0) AS unread, COUNT(*) AS "all" FROM support_threads`).get() as Record<string, number>;
    return {
      total, page: q.page, limit: q.limit, counts,
      items: rows.map((t) => ({
        ...adminThreadOut(t),
        messages: t.messages,
        user: { id: t.user_id, name: t.name, email: t.email, phone: t.phone, avatarUrl: t.avatar_url, app: t.last_app, platform: t.last_platform },
      })),
    };
  }

  /** Conversations waiting for the team. */
  unanswered(): number {
    return (this.db.prepare("SELECT COUNT(*) AS n FROM support_threads WHERE admin_unread > 0").get() as { n: number }).n;
  }
}
