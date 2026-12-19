// Telegram sign-in, as the add-in's TelegramFlow expects:
//  1. POST /auth/telegram/start { phone, mode } → { id, botUrl, botUsername, phone }
//  2. The user opens the bot (t.me/<bot>?start=<id>) and shares their contact. The bot only
//     accepts the user's own contact, with the same number; then it sends a 6-digit code.
//  3. GET /auth/telegram/:id → { status: pending | opened | verified | expired, code? }
//     (the code is returned once verified, so the add-in can fill it in automatically).
//  4. POST /auth/telegram/:id/verify { code, mode, name? } → { accessToken, user }
// Every other message to the bot goes to bot/bot.ts.

import type { FastifyBaseLogger, FastifyInstance } from "fastify";
import { z } from "zod";
import { isoIn, nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { randomId, safeEqual, sixDigits } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { QalamlyBot } from "../bot/bot.js";
import type { Services } from "../services.js";
import { AUTH_RATE_LIMIT, clientOf, signIn } from "./routes.js";
import { normalizePhone } from "./users.js";

const REQUEST_TTL_MS = 10 * 60_000;
const MAX_REQUESTS_PER_HOUR = 5;
const MAX_CODE_ATTEMPTS = 5;

type Mode = "login" | "signup";
type Status = "pending" | "opened" | "verified" | "used" | "expired";

interface RequestRow {
  id: string;
  phone: string;
  mode: Mode;
  status: Status;
  code: string | null;
  attempts: number;
  chat_id: string | null;
  telegram_user_id: string | null;
  expires_at: string;
}

/** The few Bot API calls used here (replaceable in tests). */
export interface TelegramApi {
  username: string;
  /** Returns the new message's id. */
  sendMessage(chatId: string, text: string, replyMarkup?: unknown): Promise<number>;
  /** Any other method; throws TelegramError. */
  call<T = unknown>(method: string, params: object): Promise<T>;
  /** A file sent to the bot, or null when it is over `maxBytes`. */
  download(fileId: string, maxBytes: number): Promise<Buffer | null>;
  getUpdates(offset: number, timeoutSec: number, signal: AbortSignal): Promise<TelegramUpdate[]>;
}

/** A refusal from the Bot API. */
export class TelegramError extends Error {
  constructor(message: string, public readonly status: number, /** Seconds to wait, on a 429. */ public readonly retryAfter?: number) {
    super(message);
    this.name = "TelegramError";
  }
}

export interface TelegramUser {
  id: number;
  is_bot?: boolean;
  first_name?: string;
  last_name?: string;
  username?: string;
  language_code?: string;
}

interface TelegramChat { id: number; type?: string; title?: string }

export interface TelegramMessage {
  message_id?: number;
  chat: TelegramChat;
  from?: TelegramUser;
  text?: string;
  caption?: string;
  contact?: { phone_number: string; user_id?: number };
  photo?: { file_id: string; width: number; height: number; file_size?: number }[];
  document?: { file_id: string; mime_type?: string; file_size?: number };
  forward_origin?: { sender_user?: TelegramUser };
}

export interface TelegramCallback {
  id: string;
  from: TelegramUser;
  data?: string;
  message?: { message_id: number; chat: TelegramChat };
}

export interface TelegramUpdate {
  update_id: number;
  message?: TelegramMessage;
  callback_query?: TelegramCallback;
  my_chat_member?: { chat: TelegramChat; from: TelegramUser; new_chat_member: { status: string } };
}

export function telegramApi(token: string, username: string, fetchImpl: typeof fetch = fetch): TelegramApi {
  const call = async <T>(method: string, body: unknown, signal: AbortSignal = AbortSignal.timeout(20_000)): Promise<T> => {
    const res = await fetchImpl(`https://api.telegram.org/bot${token}/${method}`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(body),
      signal,
    });
    const data = (await res.json()) as { ok: boolean; result: T; description?: string; error_code?: number; parameters?: { retry_after?: number } };
    if (!data.ok) throw new TelegramError(`Telegram ${method}: ${data.description ?? res.status}`, data.error_code ?? res.status, data.parameters?.retry_after);
    return data.result;
  };
  return {
    username: username.replace(/^@/, ""),
    sendMessage: async (chat_id, text, reply_markup) => {
      const sent = await call<{ message_id: number }>("sendMessage", { chat_id, text, reply_markup, parse_mode: "HTML" });
      return sent.message_id;
    },
    call: (method, params) => call(method, params),
    download: async (file_id, maxBytes) => {
      const file = await call<{ file_path?: string; file_size?: number }>("getFile", { file_id });
      if (!file.file_path || (file.file_size ?? 0) > maxBytes) return null;
      const res = await fetchImpl(`https://api.telegram.org/file/bot${token}/${file.file_path}`, { signal: AbortSignal.timeout(60_000) });
      if (!res.ok) throw new TelegramError(`Telegram file: ${res.status}`, res.status);
      const bytes = Buffer.from(await res.arrayBuffer());
      return bytes.length > maxBytes ? null : bytes;
    },
    getUpdates: (offset, timeout, signal) =>
      call<TelegramUpdate[]>("getUpdates", { offset, timeout, allowed_updates: ["message", "callback_query", "my_chat_member"] },
        AbortSignal.any([signal, AbortSignal.timeout((timeout + 15) * 1000)])),
  };
}

const BOT_TEXT = {
  askContact: "Salom! <b>qalamly</b> ga kirish uchun pastdagi tugma orqali telefon raqamingizni yuboring.",
  button: "📱 Raqamni yuborish",
  notOwn: "Iltimos, oʻz raqamingizni pastdagi tugma orqali yuboring.",
  mismatch: "Bu raqam qalamly da kiritilgan raqamga mos kelmadi. Qaytadan urinib koʻring.",
  expired: "Bu soʻrovning muddati tugagan. qalamly da qaytadan boshlang.",
  noRequest: "Faol soʻrov topilmadi. qalamly oynasidagi «Telegram bot» tugmasi orqali kiring.",
  chatId: (id: string, group: boolean) =>
    `${group ? "Bu guruhning" : "Sizning"} chat ID: <code>${id}</code>\n\nUni qalamly admin panelida (Sozlamalar → Telegram xabarlari) kiriting — yangi toʻlov va donatlar haqida xabarlar shu yerga keladi.`,
  code: (code: string) => `Tasdiqlash kodingiz: <code>${code}</code>\n\nKod qalamly ga avtomatik kiritiladi yoki uni qoʻlda yozing. Kodni hech kimga bermang.`,
};

export class TelegramFlow {
  constructor(private readonly db: Db, private readonly api: TelegramApi, private readonly log: FastifyBaseLogger, private readonly bot: QalamlyBot) {}

  private get(id: string): RequestRow | undefined {
    const row = this.db.prepare("SELECT * FROM telegram_requests WHERE id = ?").get(id) as RequestRow | undefined;
    if (row && row.status !== "used" && row.status !== "expired" && row.expires_at < nowIso()) {
      this.db.prepare("UPDATE telegram_requests SET status = 'expired' WHERE id = ?").run(id);
      return { ...row, status: "expired" };
    }
    return row;
  }

  /** Handle one bot update: here /chatid, /start <id> and the contact shared for it; the rest is the bot's. */
  async handleUpdate(u: TelegramUpdate): Promise<void> {
    const msg = u.message;
    if (!msg) return this.bot.handle(u);
    const chatId = String(msg.chat.id);
    // /chatid (also /chatid@bot in a group): the chat learns its own id, for the admin panel.
    if (/^\/chatid(?:@\w+)?(?:\s|$)/i.test(msg.text ?? "")) {
      await this.api.sendMessage(chatId, BOT_TEXT.chatId(chatId, msg.chat.type === "group" || msg.chat.type === "supergroup"));
      return;
    }
    // A request's id is 24 characters; a shorter word after /start is a link's label.
    const start = /^\/start\s+([\w-]{20,})\s*$/.exec(msg.text ?? "");
    if (start) {
      const req = this.get(start[1] as string);
      if (!req) return void await this.api.sendMessage(chatId, BOT_TEXT.noRequest);
      if (req.status === "expired" || req.status === "used") return void await this.api.sendMessage(chatId, BOT_TEXT.expired);
      this.db.prepare("UPDATE telegram_requests SET status = 'opened', chat_id = ? WHERE id = ? AND status IN ('pending','opened')")
        .run(chatId, req.id);
      await this.api.sendMessage(chatId, BOT_TEXT.askContact, {
        keyboard: [[{ text: BOT_TEXT.button, request_contact: true }]],
        resize_keyboard: true,
        one_time_keyboard: true,
      });
      return;
    }
    if (msg.contact) {
      // Only the sender's own contact proves the number is theirs.
      if (!msg.from || msg.contact.user_id !== msg.from.id) return void await this.api.sendMessage(chatId, BOT_TEXT.notOwn);
      const req = this.db.prepare(
        "SELECT * FROM telegram_requests WHERE chat_id = ? AND status = 'opened' AND expires_at > ? ORDER BY created_at DESC LIMIT 1",
      ).get(chatId, nowIso()) as RequestRow | undefined;
      if (!req) return this.bot.handle(u);
      if (normalizePhone(msg.contact.phone_number) !== req.phone) return void await this.api.sendMessage(chatId, BOT_TEXT.mismatch);
      const code = sixDigits();
      this.db.prepare("UPDATE telegram_requests SET status = 'verified', code = ?, telegram_user_id = ? WHERE id = ?")
        .run(code, String(msg.from.id), req.id);
      await this.api.sendMessage(chatId, BOT_TEXT.code(code), this.bot.menuFor(msg.from));
      return;
    }
    return this.bot.handle(u);
  }

  /** Long-poll the Bot API until `signal` aborts. */
  async run(signal: AbortSignal): Promise<void> {
    let offset = 0;
    let failures = 0;
    signal.addEventListener("abort", () => this.bot.stop(), { once: true });
    void this.bot.setup();
    while (!signal.aborted) {
      try {
        const updates = await this.api.getUpdates(offset, 25, signal);
        failures = 0;
        for (const u of updates) {
          offset = u.update_id + 1;
          await this.handleUpdate(u).catch((err: unknown) => this.log.error({ err }, "telegram update failed"));
        }
      } catch (err) {
        if (signal.aborted) return;
        // A dropped connection is retried at once; a longer outage backs off, up to 30 s.
        failures++;
        const wait = Math.min(1000 * 2 ** (failures - 1), 30_000);
        this.log.warn({ err, failures, retryInMs: wait }, "telegram polling failed; retrying");
        await new Promise((r) => setTimeout(r, wait));
      }
    }
  }

  routes(app: FastifyInstance, s: Services) {
    const startBody = z.object({ phone: z.string().max(32), mode: z.enum(["login", "signup"]) });
    const verifyBody = z.object({
      code: z.string().regex(/^\d{6}$/),
      mode: z.enum(["login", "signup"]),
      name: z.string().trim().max(80).optional(),
    });

    app.post("/auth/telegram/start", { config: AUTH_RATE_LIMIT }, async (req) => {
      const body = parseBody(startBody, req.body);
      const phone = normalizePhone(body.phone);
      if (!phone) throw new AppError("BAD_PHONE", 400);
      // The bot proves the number is the person's own, so either tab works: an account that exists
      // is opened, and one that does not is created. (People new to qalamly often press "Kirish".)
      const recent = this.db.prepare("SELECT COUNT(*) AS n FROM telegram_requests WHERE phone = ? AND created_at > ?")
        .get(phone, isoIn(-3600_000)) as { n: number };
      if (recent.n >= MAX_REQUESTS_PER_HOUR) throw new AppError("TG_TOO_MANY", 429);
      const id = randomId(18);
      this.db.prepare(
        "INSERT INTO telegram_requests (id, phone, mode, status, created_at, expires_at) VALUES (?, ?, ?, 'pending', ?, ?)",
      ).run(id, phone, body.mode, nowIso(), isoIn(REQUEST_TTL_MS));
      return { id, botUrl: `https://t.me/${this.api.username}?start=${id}`, botUsername: this.api.username, phone };
    });

    app.get<{ Params: { id: string } }>("/auth/telegram/:id", async (req) => {
      const r = this.get(req.params.id);
      if (!r || r.status === "used" || r.status === "expired") return { status: "expired" };
      return r.status === "verified" ? { status: "verified", code: r.code } : { status: r.status };
    });

    app.post<{ Params: { id: string } }>("/auth/telegram/:id/verify", { config: AUTH_RATE_LIMIT }, async (req, reply) => {
      const body = parseBody(verifyBody, req.body);
      const r = this.get(req.params.id);
      if (!r || r.status === "used" || r.status === "expired") throw new AppError("TG_EXPIRED", 410);
      if (r.status !== "verified" || !r.code) throw new AppError("TG_NOT_VERIFIED", 400);
      if (!safeEqual(body.code, r.code)) {
        // Counted outside any transaction, so a wrong guess is never rolled back.
        const attempts = r.attempts + 1;
        const status = attempts >= MAX_CODE_ATTEMPTS ? "expired" : r.status;
        this.db.prepare("UPDATE telegram_requests SET attempts = ?, status = ? WHERE id = ?").run(attempts, status, r.id);
        if (status === "expired") throw new AppError("TG_TOO_MANY", 429);
        throw new AppError("TG_BAD_CODE", 400);
      }
      const user = tx(this.db, () => {
        // Use the request exactly once, even if two verifications race.
        const used = this.db.prepare("UPDATE telegram_requests SET status = 'used' WHERE id = ? AND status = 'verified'").run(r.id);
        if (Number(used.changes) === 0) throw new AppError("TG_EXPIRED", 410);
        const existing = s.users.byLogin({ kind: "phone", value: r.phone });
        if (existing) return s.users.link(existing.id, { telegram_id: r.telegram_user_id });
        return s.users.create({ phone: r.phone, telegram_id: r.telegram_user_id, name: body.name || null }, { method: "telegram", ...clientOf(req) });
      });
      return signIn(s, req, reply, user);
    });
  }
}

/** Routes when no bot is configured: Telegram sign-in answers TG_NOT_CONFIGURED. */
export function telegramDisabledRoutes(app: FastifyInstance) {
  const off = async () => {
    throw new AppError("TG_NOT_CONFIGURED", 503);
  };
  app.post("/auth/telegram/start", off);
  app.get("/auth/telegram/:id", off);
  app.post("/auth/telegram/:id/verify", off);
}
