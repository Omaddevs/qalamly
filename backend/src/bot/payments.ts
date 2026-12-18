// New payments in Telegram: to the payments chat (admin panel → Sozlamalar) and to every bot admin,
// with what the AI check found and buttons, so a payment can be decided without opening the panel:
//   ✅ Tasdiqlash → «Ha, pul tushgan» → the month and its units are added
//   ❌ Rad etish  → a ready reason, or «Boshqa sabab» (the admin's next message to the bot)
//   ↩️ Bekor qilish, on one the AI check approved by itself
// Only a bot admin (/admin) may press them, also in a group. Whoever decides, here or in the panel,
// every copy of the message then shows the result. The receipt picture is NOT sent to Telegram (the
// privacy policy says so): the button opens the panel, where it is.

import type { FastifyBaseLogger } from "fastify";
import type { TelegramApi, TelegramCallback } from "../auth/telegram.js";
import { checkOut, fmtSom, type PaymentRow, type Payments } from "../billing/payments.js";
import { PRODUCT_LABEL, TIER_LABEL } from "../billing/products.js";
import type { Db } from "../db.js";
import { AppError, errorMessage } from "../errors.js";
import type { AppSettings } from "../settings.js";
import { esc, PANEL_URL } from "./texts.js";
import type { BotUsers } from "./users.js";

/** Reasons offered with one tap; the buyer reads them as written. */
export const REJECT_REASONS = [
  "Toʻlov kartaga tushmagan",
  "Chekdagi summa mos emas",
  "Chek aniq emas, qaytadan yuboring",
  "Bu chek avval boshqa toʻlovga yuborilgan",
] as const;
const UNDO_REASON = REJECT_REASONS[0];
const ICON = { ok: "🟢", warn: "🟡", bad: "🔴" } as const;
/** Copies of one payment's message kept for updating. */
const MAX_COPIES = 60;

interface Copy { chat: string; msg: number }
type Button = { text: string; callback_data: string } | { text: string; url: string };
type Keyboard = { inline_keyboard: Button[][] };

const panelRow: Button[] = [{ text: "🧾 Chekni panelda koʻrish", url: PANEL_URL }];

export class PaymentAlerts {
  log: FastifyBaseLogger | null = null;

  constructor(
    private readonly s: { db: Db; telegram: TelegramApi; settings: AppSettings; payments: Payments; botUsers: BotUsers },
  ) {}

  private text(p: PaymentRow, who?: string): string {
    const u = this.s.db.prepare("SELECT name, email, phone FROM users WHERE id = ?").get(p.user_id) as
      { name: string | null; email: string | null; phone: string | null } | undefined;
    const prev = this.s.db.prepare("SELECT COUNT(*) AS n FROM payments WHERE user_id = ? AND status = 'approved' AND id <> ?").get(p.user_id, p.id) as { n: number };
    const auto = p.status === "approved" && p.decided_by === "auto";
    const check = checkOut(p);
    const by = who ? ` · ${esc(who)}` : "";
    const title = p.status === "pending" ? "💳 <b>Yangi toʻlov</b>"
      : auto ? "✅ <b>Avtomatik tasdiqlandi</b>"
      : p.status === "approved" ? `✅ <b>Toʻlov tasdiqlandi</b>${by}`
      : `❌ <b>Toʻlov rad etildi</b>${by}`;
    const card = (JSON.parse(p.card) as { number: string }).number.slice(-4);
    const checkLines = !check || check.state === "off" ? []
      : check.state === "error" ? ["", `🤖 ${esc(check.error)} — qoʻlda tekshiring.`]
      : ["", "🤖 <b>AI tekshiruvi</b>", ...check.flags.map((f) => `${ICON[f.level]} ${esc(f.text)}`),
        ...(p.status === "pending" && check.auto && !check.auto.ok ? ["", `Avto-tasdiq yoʻq: ${esc(check.auto.why.slice(0, 3).join("; "))}`] : [])];
    return [
      `${title} · ${esc(p.method.toUpperCase())} •••• ${esc(card)}`,
      "",
      `📦 <b>${PRODUCT_LABEL[p.product]} · ${TIER_LABEL[p.tier] ?? esc(p.tier)}</b> — <b>${fmtSom(p.pay_amount)} soʻm</b> (${p.units} birlik, ${p.days} kun)`,
      `👤 ${esc(u?.name || u?.email || u?.phone || p.user_id)}${u?.name && (u.phone || u.email) ? ` · ${esc(u.phone || u.email)}` : ""}`,
      `🧮 Avvalgi toʻlovlari: ${prev.n || "yoʻq"}`,
      p.note && `📝 ${esc(p.note)}`,
      ...checkLines,
      "",
      p.status === "rejected" ? `Sabab: ${esc(p.reason)}`
        : auto ? "Pul kartaga tushmagan boʻlsa, bekor qiling."
        : p.status === "pending" ? "Pul kartaga tushganini tekshiring." : null,
    ].filter((x) => x !== null).join("\n").trim();
  }

  private keyboard(p: PaymentRow): Keyboard {
    const rows: Button[][] = p.status === "pending"
      ? [[{ text: "✅ Tasdiqlash", callback_data: `pay:ok:${p.id}` }, { text: "❌ Rad etish", callback_data: `pay:no:${p.id}` }]]
      : p.status === "approved" && p.decided_by === "auto" ? [[{ text: "↩️ Bekor qilish", callback_data: `pay:undo:${p.id}` }]] : [];
    return { inline_keyboard: [...rows, panelRow] };
  }

  private back = (p: PaymentRow): Button[] => [{ text: "↩️ Orqaga", callback_data: `pay:back:${p.id}` }];

  private copies(id: string): Copy[] {
    const row = this.s.db.prepare("SELECT bot_messages FROM payments WHERE id = ?").get(id) as { bot_messages: string | null } | undefined;
    return row?.bot_messages ? JSON.parse(row.bot_messages) as Copy[] : [];
  }

  /** Send a payment to the team (or only to `to`). Never throws. */
  async announce(id: string, to?: string): Promise<void> {
    const p = this.s.payments.byId(id);
    if (!p) return;
    const team = this.s.settings.paymentsChat()?.id;
    const chats = to ? [to] : [...new Set([...(team ? [team] : []), ...this.s.botUsers.admins().map((a) => a.telegram_id)])];
    const sent: Copy[] = [];
    for (const chat of chats) {
      try {
        sent.push({ chat, msg: await this.s.telegram.sendMessage(chat, this.text(p), this.keyboard(p)) });
      } catch (err) {
        this.log?.warn({ err, id }, "payments: telegram notify failed");
      }
    }
    if (!sent.length) return;
    this.s.db.prepare("UPDATE payments SET bot_messages = ? WHERE id = ?").run(JSON.stringify([...this.copies(id), ...sent].slice(-MAX_COPIES)), id);
    // Decided while the copies were being sent: they must not keep the old buttons.
    const now = this.s.payments.byId(id);
    if (now && now.status !== p.status) await this.refresh(now);
  }

  /** After a decision, here or in the panel: every copy shows it. Never throws. */
  async refresh(p: PaymentRow, who?: string): Promise<void> {
    for (const c of this.copies(p.id)) {
      await this.s.telegram.call("editMessageText", {
        chat_id: c.chat, message_id: c.msg, text: this.text(p, who), parse_mode: "HTML", reply_markup: this.keyboard(p),
      }).catch((err: unknown) => this.log?.debug({ err, id: p.id }, "payments: telegram copy not updated"));
    }
  }

  /** The payments waiting for a decision, oldest first, sent to one admin. */
  async sendPending(chat: string): Promise<void> {
    const { n } = this.s.db.prepare("SELECT COUNT(*) AS n FROM payments WHERE status = 'pending'").get() as { n: number };
    const rows = this.s.db.prepare("SELECT id FROM payments WHERE status = 'pending' ORDER BY created_at LIMIT 10").all() as { id: string }[];
    await this.s.telegram.sendMessage(chat, n
      ? `💳 <b>Tekshirilishi kutilayotgan toʻlovlar: ${n}</b>${n > rows.length ? `\nEng eski ${rows.length} tasi quyida.` : ""}`
      : "💳 Tekshirilishi kutilayotgan toʻlov yoʻq.");
    for (const r of rows) await this.announce(r.id, chat);
  }

  private audit(action: string, p: PaymentRow, who: string, detail: object): void {
    this.s.db.prepare("INSERT INTO admin_audit (at, action, user_id, detail) VALUES (?, ?, ?, ?)")
      .run(new Date().toISOString(), action, p.user_id, JSON.stringify({ payment: p.id, product: p.product, ...detail, via: "bot", admin: who }));
  }

  /** Reject with a reason; returns what to tell the admin. */
  reject(id: string, reason: string, who: string): string {
    try {
      const p = this.s.payments.reject(id, reason, who);
      this.audit("payment.reject", p, who, { reason });
      return "❌ Rad etildi.";
    } catch (err) {
      return this.explain(err);
    }
  }

  private explain(err: unknown): string {
    if (!(err instanceof AppError)) throw err;
    return `⚠️ ${errorMessage(err.code, "uz", err.params)}${err.code === "RECEIPT_TX_USED" ? " Baribir tasdiqlash uchun panelni oching." : ""}`;
  }

  /** A button under a payment. `askReason` waits for the admin's own reason in the bot. */
  async onCallback(q: TelegramCallback, who: string, askReason: (id: string) => Promise<void>): Promise<void> {
    const ack = (text?: string) => this.s.telegram.call("answerCallbackQuery", {
      callback_query_id: q.id, ...(text ? { text: text.slice(0, 190), show_alert: true } : {}),
    }).catch(() => undefined);
    if (!this.s.botUsers.isAdmin(String(q.from.id))) return void await ack("Bu tugmalar bot adminlari uchun. Botga shaxsiy chatda /admin yuboring.");
    const [, action = "", id = "", arg = ""] = String(q.data).split(":");
    const p = this.s.payments.byId(id);
    if (!p) return void await ack("Toʻlov topilmadi.");
    const show = async (kb: Keyboard) => {
      if (!q.message) return;
      await this.s.telegram.call("editMessageReplyMarkup", { chat_id: q.message.chat.id, message_id: q.message.message_id, reply_markup: kb })
        .catch(() => undefined);
    };
    const undo = action === "undo" || action === "undo2";
    if (action !== "back" && (undo ? !(p.status === "approved" && p.decided_by === "auto") : p.status !== "pending")) {
      await ack("Bu toʻlov allaqachon koʻrib chiqilgan.");
      return show(this.keyboard(p));
    }
    switch (action) {
      case "back":
        await ack();
        return show(this.keyboard(p));
      case "ok":
        await ack();
        return show({ inline_keyboard: [[{ text: `✅ Ha, ${fmtSom(p.pay_amount)} soʻm tushgan`, callback_data: `pay:yes:${id}` }], panelRow, this.back(p)] });
      case "no":
        await ack();
        return show({ inline_keyboard: [
          ...REJECT_REASONS.map((text, i) => [{ text, callback_data: `pay:rs:${id}:${i}` }]),
          [{ text: "✍️ Boshqa sabab", callback_data: `pay:rx:${id}` }], this.back(p),
        ] });
      case "undo":
        await ack();
        return show({ inline_keyboard: [[{ text: `Ha, bekor qilinsin (${p.units} birlik, ${p.days} kun olinadi)`, callback_data: `pay:undo2:${id}` }], this.back(p)] });
      case "yes":
      case "undo2": {
        let said: string;
        try {
          if (undo) {
            this.s.payments.revoke(id, UNDO_REASON, who);
            this.audit("payment.revoke", p, who, { decidedBy: p.decided_by, reason: UNDO_REASON, units: p.units, days: p.days });
            said = "↩️ Bekor qilindi, obunadan ayirildi.";
          } else {
            this.s.payments.approve(id, "admin", false, who);
            this.audit("payment.approve", p, who, { tier: p.tier, amount: p.pay_amount, units: p.units, days: p.days });
            said = `✅ Tasdiqlandi: ${PRODUCT_LABEL[p.product]}, ${p.units} birlik, ${p.days} kun.`;
          }
        } catch (err) {
          said = this.explain(err);
        }
        return void await ack(said);
      }
      case "rs": {
        const reason = REJECT_REASONS[Number(arg)];
        return void await ack(reason ? this.reject(id, reason, who) : undefined);
      }
      case "rx":
        await ack();
        return askReason(id);
      default:
        return void await ack();
    }
  }
}
