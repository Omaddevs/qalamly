// The bot's admin side (Uzbek only, like the web panel). /admin asks for the panel's password, then:
//   📊 Statistika · 💳 Toʻlovlar (the ones waiting; new ones arrive by themselves, payments.ts)
//   📨 Xabar yuborish (arrives from the bot) · ↪️ Forward (keeps its source): to everyone who started
//   the bot and has not blocked it, after a preview and a confirmation, with progress and a stop button
//   👮 Adminlar (add by Telegram id or a forwarded message, remove) · 🚪 Chiqish

import type { FastifyBaseLogger } from "fastify";
import { AdminGate } from "../admin/auth.js";
import type { TelegramApi, TelegramCallback, TelegramMessage } from "../auth/telegram.js";
import { tashkentDayStart } from "../billing/check.js";
import { fmtSom } from "../billing/payments.js";
import { nowIso } from "../db.js";
import { AppError, errorMessage } from "../errors.js";
import type { Services } from "../services.js";
import { broadcast, type Progress } from "./broadcast.js";
import type { BotState, States } from "./bot.js";
import { esc, PANEL_URL } from "./texts.js";
import type { BotUsers } from "./users.js";

const DAY = 24 * 3600_000;
/** Wrong passwords one Telegram account may send in an hour (the gate has its own limit for all). */
const MAX_TRIES = 5;

const btn = (text: string, data: string) => ({ text, callback_data: `adm:${data}` });
const PANEL = {
  inline_keyboard: [
    [btn("📊 Statistika", "stats"), btn("💳 Toʻlovlar", "pays")],
    [btn("📨 Xabar yuborish", "bc:copy"), btn("↪️ Forward xabar", "bc:forward")],
    [btn("👮 Adminlar", "admins"), { text: "🌐 Web panel", url: PANEL_URL }],
    [btn("🚪 Admin rejimidan chiqish", "logout")],
  ],
};
const toPanel = [btn("🛠 Admin panel", "panel")];

export const whoIs = (u: { id: number; username?: string; first_name?: string }) => (u.username ? `@${u.username}` : u.first_name || String(u.id));

export class BotAdmin {
  private readonly gate: AdminGate;
  private readonly tries = new Map<string, number[]>();
  /** A message waiting for «Yuborish», by admin. */
  private readonly drafts = new Map<string, { mode: "copy" | "forward"; messageId: number }>();
  private running: AbortController | null = null;

  constructor(
    private readonly s: Services, private readonly api: TelegramApi, private readonly users: BotUsers,
    private readonly states: States, private readonly log: FastifyBaseLogger,
  ) {
    this.gate = new AdminGate(s);
  }

  /** Stop a running broadcast (the server is shutting down). */
  stop(): void {
    this.running?.abort();
  }

  private audit(action: string, who: string, detail: object = {}): void {
    this.s.db.prepare("INSERT INTO admin_audit (at, action, user_id, detail) VALUES (?, ?, NULL, ?)")
      .run(nowIso(), action, JSON.stringify({ ...detail, via: "bot", admin: who }));
  }

  private panel(chat: string, lead = "🛠 <b>Admin panel</b>") {
    return this.api.sendMessage(chat, lead, PANEL);
  }

  /** /admin */
  async open(id: string): Promise<void> {
    if (this.users.isAdmin(id)) return void await this.panel(id);
    const recent = (this.tries.get(id) ?? []).filter((t) => Date.now() - t < 3600_000);
    if (recent.length >= MAX_TRIES) return void await this.api.sendMessage(id, "⛔️ Juda koʻp notoʻgʻri urinish. Bir soatdan keyin qayta urinib koʻring.");
    this.states.set(id, { k: "password" });
    await this.api.sendMessage(id, "🔐 Admin panel parolini yuboring.\nBekor qilish: /cancel");
  }

  /** A message sent while one of the admin's questions was open. */
  async onMessage(msg: TelegramMessage, state: BotState, id: string): Promise<void> {
    if (state.k === "password") return this.password(msg, id);
    if (!this.users.isAdmin(id) || !msg.from) return this.states.clear(id);
    const who = whoIs(msg.from);
    if (state.k === "reason") {
      const reason = (msg.text ?? "").trim();
      if (reason.length < 2 || reason.length > 300) {
        return void await this.api.sendMessage(id, "Sababni matn bilan yozing (2–300 belgi): xaridor aynan shuni oʻqiydi.\nBekor qilish: /cancel");
      }
      this.states.clear(id);
      return void await this.api.sendMessage(id, this.s.paymentAlerts?.reject(state.id, reason, who) ?? "—");
    }
    if (state.k === "addAdmin") {
      const given = (msg.text ?? "").trim();
      const newId = msg.forward_origin?.sender_user ? String(msg.forward_origin.sender_user.id) : /^\d{5,15}$/.test(given) ? given : null;
      if (!newId) {
        return void await this.api.sendMessage(id, "Telegram ID raqamini yuboring yoki oʻsha odamning xabarini forward qiling. Forward ishlamasa, u odam profilini yashirgan: ID raqamini soʻrang (botga /chatid yuborsa, koʻradi).\nBekor qilish: /cancel");
      }
      this.states.clear(id);
      this.users.addAdmin(newId);
      this.audit("bot.admin_add", who, { telegramId: newId });
      await this.api.sendMessage(id, `✅ <code>${newId}</code> admin qilindi. Botda /admin yuborsa, panel ochiladi.`);
      return this.adminsView(id);
    }
    if (state.k === "broadcast") {
      this.states.clear(id);
      this.drafts.set(id, { mode: state.mode, messageId: msg.message_id ?? 0 });
      await this.api.sendMessage(id, `${state.mode === "forward" ? "↪️ Yuqoridagi xabar manbasi bilan" : "📨 Yuqoridagi xabar bot nomidan"} <b>${this.users.reachable().length}</b> kishiga yuboriladi.\n\nTasdiqlaysizmi?`, {
        inline_keyboard: [[btn("✅ Yuborish", "bc:go"), btn("❌ Bekor qilish", "bc:cancel")]],
      });
    }
  }

  private async password(msg: TelegramMessage, id: string): Promise<void> {
    this.states.clear(id);
    // The password must not stay in the chat.
    if (msg.message_id) void this.api.call("deleteMessage", { chat_id: id, message_id: msg.message_id }).catch(() => undefined);
    try {
      await this.gate.verify((msg.text ?? "").trim());
    } catch (err) {
      if (!(err instanceof AppError)) throw err;
      if (err.code === "ADMIN_BAD_PASSWORD") {
        this.tries.set(id, [...(this.tries.get(id) ?? []).filter((t) => Date.now() - t < 3600_000), Date.now()]);
      }
      this.log.warn({ telegramId: id, code: err.code }, "bot: admin sign-in refused");
      return void await this.api.sendMessage(id, `❌ ${esc(errorMessage(err.code, "uz", err.params))}`);
    }
    this.tries.delete(id);
    this.users.addAdmin(id);
    this.audit("admin.login", msg.from ? whoIs(msg.from) : id);
    await this.panel(id, "✅ Siz endi bot adminisiz. Yangi toʻlovlar shu yerga ham keladi.\n\n🛠 <b>Admin panel</b>");
  }

  private async adminsView(chat: string): Promise<void> {
    const rows = this.users.admins();
    const line = (a: (typeof rows)[number]) => `• <code>${a.telegram_id}</code> ${esc(a.name ?? "")}${a.username ? ` (@${esc(a.username)})` : ""}`;
    await this.api.sendMessage(chat, `👮 <b>Bot adminlari</b> (${rows.length})\n\n${rows.map(line).join("\n")}\n\nPanel paroli oʻzgarsa, hamma qaytadan kiradi.`, {
      inline_keyboard: [
        ...rows.filter((a) => a.telegram_id !== chat).map((a) => [btn(`❌ ${(a.name ?? a.telegram_id).slice(0, 40)}`, `admdel:${a.telegram_id}`)]),
        [btn("➕ Admin qoʻshish", "admadd")], toPanel,
      ],
    });
  }

  private stats(): string {
    const one = (sql: string, ...args: string[]) => this.s.db.prepare(sql).get(...args) as Record<string, number>;
    const day = tashkentDayStart();
    const ago = (days: number) => new Date(Date.now() - days * DAY).toISOString();
    const u = one(`SELECT COUNT(*) AS total, COALESCE(SUM(created_at >= ?), 0) AS today, COALESCE(SUM(created_at >= ?), 0) AS week,
      COALESCE(SUM(last_seen_at >= ?), 0) AS active FROM users`, day, ago(7), ago(1));
    const b = one(`SELECT COALESCE(SUM(last_seen_at IS NOT NULL), 0) AS total, COALESCE(SUM(blocked_at IS NOT NULL), 0) AS blocked,
      COALESCE(SUM(last_seen_at IS NOT NULL AND created_at >= ?), 0) AS today FROM bot_users`, day);
    const subs = one(`SELECT COALESCE(SUM(product = 'word'), 0) AS word, COALESCE(SUM(product = 'excel'), 0) AS excel,
      COALESCE(SUM(product = 'powerpoint'), 0) AS powerpoint
      FROM subscriptions WHERE expires_at > ?`, nowIso());
    const money = one(`SELECT COUNT(*) AS n, COALESCE(SUM(pay_amount), 0) AS som, COALESCE(SUM(CASE WHEN reviewed_at >= ? THEN pay_amount END), 0) AS today
      FROM payments WHERE status = 'approved' AND reviewed_at >= ?`, day, ago(30));
    const pending = one("SELECT COUNT(*) AS n FROM payments WHERE status = 'pending'");
    return [
      "📊 <b>Statistika</b>",
      "",
      `👥 Hisoblar: <b>${u.total}</b> · bugun +${u.today} · 7 kun +${u.week}`,
      `Oxirgi 24 soatda faol: ${u.active}`,
      "",
      `🤖 Botdan foydalanganlar: <b>${b.total}</b> · bugun +${b.today} · bloklagan ${b.blocked}`,
      "",
      `📦 Faol obunalar: Word ${subs.word} · Excel ${subs.excel} · PowerPoint ${subs.powerpoint}`,
      `💰 Tushum, 30 kun: <b>${fmtSom(money.som ?? 0)} soʻm</b> (${money.n} ta) · bugun ${fmtSom(money.today ?? 0)} soʻm`,
      `⏳ Tekshirilmagan toʻlovlar: ${pending.n}`,
      `🆘 Javobsiz yordam xabarlari: ${this.s.inbox.unanswered()}`,
    ].join("\n");
  }

  private async send(chat: string, who: string, draft: { mode: "copy" | "forward"; messageId: number }): Promise<void> {
    const ctrl = new AbortController();
    this.running = ctrl;
    try {
      const ids = this.users.reachable();
      const stop = { inline_keyboard: [[btn("⏹ Toʻxtatish", "bc:stop")]] };
      const status = await this.api.sendMessage(chat, `📤 Yuborilmoqda: 0 / ${ids.length}`, stop);
      const edit = (text: string, reply_markup: object) =>
        this.api.call("editMessageText", { chat_id: chat, message_id: status, text, parse_mode: "HTML", reply_markup }).catch(() => undefined);
      let last = Date.now();
      const res = await broadcast(ids, (to) => this.api.call(draft.mode === "forward" ? "forwardMessage" : "copyMessage", {
        chat_id: to, from_chat_id: chat, message_id: draft.messageId,
      }), {
        signal: ctrl.signal,
        onGone: (to) => this.users.setBlocked(to, true),
        onProgress: (p: Progress) => {
          if (Date.now() - last < 3000) return;
          last = Date.now();
          void edit(`📤 Yuborilmoqda: ${p.done} / ${p.total}`, stop);
        },
      });
      this.audit("bot.broadcast", who, { mode: draft.mode, total: res.total, sent: res.sent, stopped: res.stopped });
      await edit([
        res.stopped ? "⏹ <b>Yuborish toʻxtatildi</b>" : "✅ <b>Yuborish tugadi</b>",
        `Yetib bordi: ${res.sent} / ${res.total}`, `Botni bloklagan: ${res.gone}`, `Xato: ${res.failed}`,
      ].join("\n"), { inline_keyboard: [toPanel] });
    } finally {
      this.running = null;
    }
  }

  async onCallback(q: TelegramCallback): Promise<void> {
    const id = String(q.from.id);
    const ack = (text?: string) => this.api.call("answerCallbackQuery", { callback_query_id: q.id, ...(text ? { text } : {}) }).catch(() => undefined);
    if (!this.users.isAdmin(id)) return void await ack("Avval /admin orqali kiring.");
    const who = whoIs(q.from);
    const data = String(q.data).slice("adm:".length);
    const dropButtons = () => q.message
      ? this.api.call("editMessageReplyMarkup", { chat_id: q.message.chat.id, message_id: q.message.message_id, reply_markup: { inline_keyboard: [] } }).catch(() => undefined)
      : undefined;

    if (data === "bc:stop") {
      this.running?.abort();
      return void await ack("Toʻxtatilmoqda…");
    }
    if (data === "bc:go") {
      const draft = this.drafts.get(id);
      if (!draft) return void await ack("Xabar topilmadi, qaytadan boshlang.");
      if (this.running) return void await ack("Hozir boshqa yuborish ketmoqda.");
      this.drafts.delete(id);
      // In the background: the bot goes on answering everyone else.
      this.send(id, who, draft).catch((err: unknown) => {
        this.log.error({ err }, "bot: broadcast failed");
        this.api.sendMessage(id, "⚠️ Yuborish xato bilan toʻxtadi.").catch(() => undefined);
      });
      await ack();
      return void await dropButtons();
    }
    if (data === "bc:copy" || data === "bc:forward") {
      if (this.running) return void await ack("Hozir boshqa yuborish ketmoqda.");
      await ack();
      const mode = data === "bc:copy" ? "copy" : "forward";
      this.states.set(id, { k: "broadcast", mode });
      return void await this.api.sendMessage(id, `${mode === "copy"
        ? "📨 Yuboriladigan xabarni joʻnating: matn, rasm, video yoki fayl. U bot nomidan boradi."
        : "↪️ Xabarni shu yerga forward qiling (kanaldan ham boʻladi). U manbasi bilan boradi."}\nBekor qilish: /cancel`);
    }
    await ack();
    if (data === "panel") return void await this.panel(id);
    if (data === "stats") return void await this.api.sendMessage(id, this.stats(), { inline_keyboard: [[btn("🔄 Yangilash", "stats")], toPanel] });
    if (data === "pays") return this.s.paymentAlerts?.sendPending(id);
    if (data === "admins") return this.adminsView(id);
    if (data === "admadd") {
      this.states.set(id, { k: "addAdmin" });
      return void await this.api.sendMessage(id, "➕ Yangi adminning Telegram ID raqamini yuboring yoki uning xabarini shu yerga forward qiling.\nBekor qilish: /cancel");
    }
    if (data.startsWith("admdel:")) {
      const gone = data.slice("admdel:".length);
      this.users.removeAdmin(gone);
      this.audit("bot.admin_remove", who, { telegramId: gone });
      return this.adminsView(id);
    }
    if (data === "bc:cancel") {
      this.drafts.delete(id);
      await dropButtons();
      return void await this.api.sendMessage(id, "Bekor qilindi.");
    }
    if (data === "logout") {
      this.users.removeAdmin(id);
      await this.api.sendMessage(id, "🚪 Admin rejimidan chiqdingiz. Toʻlov xabarlari endi sizga kelmaydi.");
    }
  }
}
