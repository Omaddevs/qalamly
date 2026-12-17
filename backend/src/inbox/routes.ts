// The inbox over HTTP (inbox.ts).
//
// The add-in (signed in):
//   GET  /me/inbox                   notifications for this app + the support conversation's state, in one look
//   POST /me/notifications/read      { ids } or { all: true }
//   GET  /me/support?after=<id>      the conversation (only the newer messages with after)
//   POST /me/support                 { text, image?: { data (base64), w?, h? } }
//   GET  /me/support/images/:id      a message's picture (only in one's own conversation)
//   POST /me/support/read            the user saw the team's answers
//
// The panel (inside its guarded scope, see inboxAdminRoutes):
//   GET    /admin/badges                     what waits: unanswered conversations, payments, donations
//   GET    /admin/notifications              sent notifications, with reach and reads
//   GET    /admin/notifications/audience     how many accounts a group reaches
//   POST   /admin/notifications              send one
//   DELETE /admin/notifications/:id          take it back
//   GET    /admin/support                    conversations
//   GET    /admin/support/:userId            one conversation (opening it reads it)
//   POST   /admin/support/:userId            { text, image?, telegram? } answer, or start one
//   GET    /admin/support/images/:id         a message's picture
//   POST   /admin/support/:userId/status     { status: open | closed }

import type { FastifyInstance, FastifyRequest } from "fastify";
import { z } from "zod";
import { requireUser } from "../auth/guard.js";
import { planOf } from "../auth/users.js";
import { PRODUCTS, productOf } from "../billing/products.js";
import { AppError } from "../errors.js";
import { clientEnv } from "../lib/client.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import {
  AUDIENCES, BODY_MAX, cleanText, IMAGE_MAX_MB, messageOut, NOTE_KINDS, readPicture, SUPPORT_MAX, TITLE_MAX, adminThreadOut, userThreadOut,
} from "./inbox.js";

const afterQuery = z.object({ after: z.coerce.number().int().min(0).default(0) });
/** Base64 of IMAGE_MAX_MB, with room for the text and the JSON around it. */
const SUPPORT_BODY_LIMIT = Math.ceil((IMAGE_MAX_MB * 1024 * 1024 * 4) / 3) + 64 * 1024;
const imageBody = z.object({
  data: z.string().max(SUPPORT_BODY_LIMIT),
  w: z.number().int().optional(),
  h: z.number().int().optional(),
}).strict();
const idParam = z.object({ id: z.coerce.number().int().min(1) });

export async function inboxRoutes(app: FastifyInstance, s: Services) {
  app.get("/me/inbox", async (req) => {
    const user = await requireUser(s, req);
    const notifications = s.inbox.notificationsFor(user, productOf(req));
    return {
      notifications,
      unread: notifications.filter((n) => !n.read).length,
      support: userThreadOut(s.inbox.thread(user.id)),
    };
  });

  app.post("/me/notifications/read", async (req) => {
    const user = await requireUser(s, req);
    const body = parseBody(z.union([
      z.object({ ids: z.array(z.string().max(40)).min(1).max(100) }).strict(),
      z.object({ all: z.literal(true) }).strict(),
    ]), req.body);
    return { marked: s.inbox.markRead(user, productOf(req), "all" in body ? "all" : body.ids) };
  });

  app.get("/me/support", async (req) => {
    const user = await requireUser(s, req);
    const { after } = parseBody(afterQuery, req.query);
    return { messages: s.inbox.messages(user.id, after).map(messageOut), thread: userThreadOut(s.inbox.thread(user.id)) };
  });

  app.post("/me/support", { bodyLimit: SUPPORT_BODY_LIMIT, config: { rateLimit: { max: 12, timeWindow: "1 minute" } } }, async (req, reply) => {
    const user = await requireUser(s, req);
    const { text, image } = parseBody(z.object({ text: z.string().max(SUPPORT_MAX * 2).default(""), image: imageBody.optional() }).strict(), req.body);
    if (cleanText(text).length > SUPPORT_MAX) throw new AppError("VALIDATION", 400, { details: `text (≤ ${SUPPORT_MAX})` });
    const env = clientEnv(req);
    const out = s.inbox.userSend(user, text, { app: env.app ?? productOf(req), platform: env.platform, version: env.version }, image ? readPicture(image) : null);
    return reply.code(201).send({ message: messageOut(out.message), thread: userThreadOut(out.thread) });
  });

  app.get("/me/support/images/:id", async (req, reply) => {
    const user = await requireUser(s, req);
    const { id } = parseBody(idParam, req.params);
    const img = s.inbox.image(id);
    if (!img || img.userId !== user.id) throw new AppError("NOT_FOUND", 404);
    return reply.header("content-type", img.mime).header("cache-control", "private, max-age=86400").send(img.data);
  });

  app.post("/me/support/read", async (req) => {
    const user = await requireUser(s, req);
    s.inbox.userRead(user.id);
    return { thread: userThreadOut(s.inbox.thread(user.id)) };
  });
}

type Audit = (req: FastifyRequest, action: string, userId: string | null, detail?: unknown) => void;

const noteBody = z.object({
  audience: z.enum(AUDIENCES),
  userId: z.string().max(40).optional(),
  app: z.enum(["", ...PRODUCTS]).default(""),
  kind: z.enum(NOTE_KINDS).default("info"),
  title: z.string().max(TITLE_MAX * 2),
  body: z.string().max(BODY_MAX * 2),
  link: z.object({
    url: z.url({ protocol: /^https$/ }).max(500),
    label: z.string().trim().max(40).default(""),
  }).strict().nullable().optional(),
  /** Days until it disappears; none: it stays. */
  days: z.number().int().min(1).max(365).nullable().optional(),
  /** A personal one also goes to Telegram (when the account is linked). */
  telegram: z.boolean().default(false),
}).strict();

export async function inboxAdminRoutes(a: FastifyInstance, s: Services, audit: Audit) {
  a.get("/badges", async () => {
    const count = (sql: string) => (s.db.prepare(sql).get() as { n: number }).n;
    return {
      support: s.inbox.unanswered(),
      payments: count("SELECT COUNT(*) AS n FROM payments WHERE status = 'pending'"),
      donations: count("SELECT COUNT(*) AS n FROM donations WHERE status = 'pending'"),
    };
  });

  /* ───────── notifications ───────── */

  a.get("/notifications", async (req) => {
    const q = parseBody(z.object({
      page: z.coerce.number().int().min(1).max(100_000).default(1),
      limit: z.coerce.number().int().min(1).max(100).default(20),
    }), req.query);
    return s.inbox.adminList(q.page, q.limit);
  });

  a.get("/notifications/audience", async (req) => {
    const q = parseBody(z.object({
      audience: z.enum(AUDIENCES).default("all"),
      app: z.enum(["", ...PRODUCTS]).default(""),
      userId: z.string().max(40).optional(),
    }), req.query);
    return { count: s.inbox.audienceSize(q.audience, q.app || null, q.userId ?? null) };
  });

  a.post("/notifications", { config: { rateLimit: { max: 30, timeWindow: "1 minute" } } }, async (req, reply) => {
    const b = parseBody(noteBody, req.body);
    const title = cleanText(b.title).replace(/\n+/g, " ");
    const body = cleanText(b.body);
    if (!title || title.length > TITLE_MAX) throw new AppError("VALIDATION", 400, { details: `title (1–${TITLE_MAX})` });
    if (!body || body.length > BODY_MAX) throw new AppError("VALIDATION", 400, { details: `body (1–${BODY_MAX})` });
    const user = b.audience === "user" ? (b.userId ? s.users.byId(b.userId) : undefined) : undefined;
    if (b.audience === "user" && !user) throw new AppError("NOT_FOUND", 404);
    const n = s.inbox.create({
      audience: b.audience, userId: user?.id ?? null, app: b.app || null, kind: b.kind, title, body,
      link: b.link ? { url: b.link.url, label: b.link.label } : null,
      expiresAt: b.days ? new Date(Date.now() + b.days * 24 * 3600_000).toISOString() : null,
    });
    const telegram = user && b.telegram ? await s.inbox.telegramNote(user, n) : false;
    const reach = s.inbox.audienceSize(n.audience, n.app, n.user_id);
    audit(req, "notification.send", user?.id ?? null, {
      id: n.id, audience: n.audience, app: n.app ?? undefined, kind: n.kind, title, reach, telegram: telegram || undefined,
    });
    return reply.code(201).send({ notification: { id: n.id, reach, telegram } });
  });

  a.delete<{ Params: { id: string } }>("/notifications/:id", async (req) => {
    const n = s.inbox.remove(req.params.id);
    audit(req, "notification.delete", n.user_id, { id: n.id, title: n.title });
    return { ok: true };
  });

  /* ───────── support ───────── */

  a.get("/support", async (req) => {
    const q = parseBody(z.object({
      status: z.enum(["open", "closed", "unread", "all"]).default("open"),
      q: z.string().trim().max(120).default(""),
      page: z.coerce.number().int().min(1).max(100_000).default(1),
      limit: z.coerce.number().int().min(1).max(100).default(40),
    }), req.query);
    return s.inbox.adminThreads(q);
  });

  a.get<{ Params: { userId: string } }>("/support/:userId", async (req) => {
    const u = s.users.byId(req.params.userId);
    if (!u) throw new AppError("NOT_FOUND", 404);
    const { after } = parseBody(afterQuery, req.query);
    s.inbox.adminRead(u.id);
    const t = s.inbox.thread(u.id);
    const subs = s.subs.all(u.id);
    return {
      thread: t ? adminThreadOut(t) : null,
      messages: s.inbox.messages(u.id, after).map((m) => ({ ...messageOut(m), app: m.app, platform: m.platform, version: m.version })),
      user: {
        id: u.id, name: u.name, email: u.email, phone: u.phone, avatarUrl: u.avatar_url,
        plan: planOf(subs).plan, createdAt: u.created_at, lastSeenAt: u.last_seen_at, blocked: !!u.blocked_at,
        app: u.last_app, platform: u.last_platform, officeVersion: u.office_version, country: u.country, lang: u.lang,
        telegram: !!(s.telegram && u.telegram_id),
        subscriptions: Object.fromEntries(subs.map((r) => [r.product, { expiresAt: r.expires_at, unitsLeft: r.units_left, active: r.expires_at > new Date().toISOString() }])),
      },
    };
  });

  a.get("/support/images/:id", async (req, reply) => {
    const { id } = parseBody(idParam, req.params);
    const img = s.inbox.image(id);
    if (!img) throw new AppError("NOT_FOUND", 404);
    return reply.header("content-type", img.mime).send(img.data);
  });

  a.post<{ Params: { userId: string } }>("/support/:userId", { bodyLimit: SUPPORT_BODY_LIMIT, config: { rateLimit: { max: 60, timeWindow: "1 minute" } } }, async (req) => {
    const u = s.users.byId(req.params.userId);
    if (!u) throw new AppError("NOT_FOUND", 404);
    const { text, image, telegram } = parseBody(z.object({
      text: z.string().max(SUPPORT_MAX * 2).default(""), image: imageBody.optional(), telegram: z.boolean().default(false),
    }).strict(), req.body);
    if (cleanText(text).length > SUPPORT_MAX) throw new AppError("VALIDATION", 400, { details: `text (≤ ${SUPPORT_MAX})` });
    const out = await s.inbox.adminSend(u, text, telegram, image ? readPicture(image) : null);
    audit(req, "support.reply", u.id, { text: out.message.body.slice(0, 300) || undefined, image: out.message.image_mime ? true : undefined, telegram: out.telegram || undefined });
    return { message: messageOut(out.message), thread: adminThreadOut(out.thread), telegram: out.telegram };
  });

  a.post<{ Params: { userId: string } }>("/support/:userId/status", async (req) => {
    const { status } = parseBody(z.object({ status: z.enum(["open", "closed"]) }).strict(), req.body);
    const t = s.inbox.setStatus(req.params.userId, status);
    audit(req, `support.${status === "closed" ? "close" : "reopen"}`, req.params.userId);
    return { thread: adminThreadOut(t) };
  });
}
