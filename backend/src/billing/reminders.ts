// Reminders before a subscription ends. Nothing renews by itself (each month is a card transfer), so
// a buyer linked to Telegram is told twice: about 3 days before the end and again on the last day.
// subscriptions.remind_key remembers what was sent ("<expires_at>|<stage>"): a new end date (a
// payment, the admin) makes the old key stale, so the next month is reminded again. The add-in shows
// the same thing as a card under the header (ExpiryNotice), for everyone.

import type { TelegramApi } from "../auth/telegram.js";
import type { Db } from "../db.js";
import { PRODUCT_LABEL, type Product } from "./products.js";

const DAY_MS = 24 * 3600_000;
/** The first reminder, this many days before the end. */
export const REMIND_DAYS = 3;

interface Due {
  user_id: string;
  product: Product;
  expires_at: string;
  units_left: number;
  remind_key: string | null;
  telegram_id: string;
}

/** 3 while more than a day is left, then 1. */
export const remindStage = (msLeft: number): 1 | 3 => (msLeft <= DAY_MS ? 1 : 3);

export function reminderText(product: Product, expiresAt: string, unitsLeft: number, msLeft: number): string {
  const days = Math.ceil(msLeft / DAY_MS);
  const when = days <= 1 ? "24 soat ichida tugaydi" : `${days} kundan keyin tugaydi`;
  return [
    `⏳ <b>${PRODUCT_LABEL[product]}</b> obunangiz ${when} (${expiresAt.slice(0, 10)}).`,
    `Qolgan: ${unitsLeft} AI birlik.`,
    "",
    "Muddat tugamasdan uzaytirsangiz, qolgan kunlar va birliklar saqlanadi: add-in → Hisob → Obuna.",
  ].join("\n");
}

/** Send the reminders that are due; returns how many were sent. Runs every hour (index.ts). */
export async function sendExpiryReminders(db: Db, telegram: TelegramApi | null, now = Date.now()): Promise<number> {
  if (!telegram) return 0;
  const nowStr = new Date(now).toISOString();
  const rows = db.prepare(`
    SELECT s.user_id, s.product, s.expires_at, s.units_left, s.remind_key, u.telegram_id
    FROM subscriptions s JOIN users u ON u.id = s.user_id
    WHERE s.expires_at > ? AND s.expires_at <= ? AND u.telegram_id IS NOT NULL AND u.blocked_at IS NULL
  `).all(nowStr, new Date(now + REMIND_DAYS * DAY_MS).toISOString()) as unknown as Due[];
  let sent = 0;
  for (const r of rows) {
    const msLeft = Date.parse(r.expires_at) - now;
    const key = `${r.expires_at}|${remindStage(msLeft)}`;
    if (r.remind_key === key) continue;
    // Mark first: a failed send is not retried every hour (the add-in still shows the card).
    db.prepare("UPDATE subscriptions SET remind_key = ? WHERE user_id = ? AND product = ? AND expires_at = ?")
      .run(key, r.user_id, r.product, r.expires_at);
    try {
      await telegram.sendMessage(r.telegram_id, reminderText(r.product, r.expires_at, r.units_left, msLeft));
      sent++;
    } catch {
      /* the user blocked the bot, or Telegram is down: nothing more to do */
    }
  }
  return sent;
}
