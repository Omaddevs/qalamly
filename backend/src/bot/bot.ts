// The qalamly bot beyond sign-in (auth/telegram.ts): what @qalamaii_bot does, as far as it fits an
// Office add-in.
//   /start           language → what qalamly is → the menu
//   ⬇️ Oʻrnatish      how to install, with the site
//   💳 Obunam         each app's subscription and AI units (needs the account: the phone number is shared once)
//   🔤 Kirill ↔ Lotin  text sent to the bot comes back in the other script, offline
//   🆘 Yordam         text and pictures go to the same support conversation as the add-in's
//   💰 Narxlar, 🌐 Til
//   /admin           admin.ts; payments with buttons: payments.ts
// What the bot is waiting for (a text, a reason …) is kept in memory: a restart only forgets that.

import { createHash } from "node:crypto";
import type { FastifyBaseLogger } from "fastify";
import type { TelegramApi, TelegramCallback, TelegramMessage, TelegramUpdate, TelegramUser } from "../auth/telegram.js";
import { normalizePhone, type UserRow } from "../auth/users.js";
import { fmtSom } from "../billing/payments.js";
import { DAILY_CHARS, PERIOD_DAYS, periodPlans, PRODUCTS, PRODUCT_LABEL, TIERS, TIER_LABEL } from "../billing/products.js";
import { AppError, errorMessage, type Lang } from "../errors.js";
import { IMAGE_MAX_MB, readPicture, type Picture } from "../inbox/inbox.js";
import type { Services } from "../services.js";
import { convert, detectScript, SCRIPTS, type Script } from "./alifbo.js";
import { BotAdmin, whoIs } from "./admin.js";
import {
  BOT_LANGS, CONTACT_URL, dateTk, esc, isLang, langFromTelegram, langKeyboard, mainKeyboard, menuItem, SITE, t, type MenuItem, type TextKey,
} from "./texts.js";
import type { BotUserRow, BotUsers } from "./users.js";

export type BotState =
  | { k: "alifbo"; text?: string }
  | { k: "support" }
  | { k: "newAccount"; phone: string }
  | { k: "password" }
  | { k: "addAdmin" }
  | { k: "broadcast"; mode: "copy" | "forward" }
  | { k: "reason"; id: string };

const STATE_TTL_MS = 30 * 60_000;
/** Telegram's limit is 4096 characters a message. */
const MAX_TEXT = 4000;

/** What each person was asked for last. */
export class States {
  private readonly map = new Map<string, { state: BotState; at: number }>();

  get(id: string): BotState | undefined {
    const s = this.map.get(id);
    if (s && Date.now() - s.at > STATE_TTL_MS) this.map.delete(id);
    return this.map.get(id)?.state;
  }
  set(id: string, state: BotState): void {
    const now = Date.now();
    for (const [k, v] of this.map) if (now - v.at > STATE_TTL_MS) this.map.delete(k);
    this.map.set(id, { state, at: now });
  }
  clear(id: string): void {
    this.map.delete(id);
  }
}

const SCRIPT_LABEL: Record<Script, string> = { cyr: "Кирилл", new: "Lotin: ö ğ ş ç", old: "Lotin: oʻ gʻ sh ch" };
const COMMANDS: Record<string, MenuItem> = { obuna: "sub", alifbo: "alifbo", yordam: "support", help: "support", til: "lang", lang: "lang", narxlar: "prices" };

/** Cut a long text at line or word ends, each piece within Telegram's limit. */
export function pieces(text: string, max = MAX_TEXT): string[] {
  const out: string[] = [];
  let rest = text;
  while (rest.length > max) {
    const cut = Math.max(rest.lastIndexOf("\n", max), rest.lastIndexOf(" ", max));
    const at = cut > max / 2 ? cut : max;
    out.push(rest.slice(0, at));
    rest = rest.slice(at).trimStart();
  }
  if (rest) out.push(rest);
  return out;
}

export class QalamlyBot {
  private readonly states = new States();
  private readonly users: BotUsers;
  private readonly admin: BotAdmin;

  constructor(private readonly s: Services, private readonly api: TelegramApi, private readonly log: FastifyBaseLogger) {
    this.users = s.botUsers;
    this.admin = new BotAdmin(s, api, this.users, this.states, log);
  }

  stop(): void {
    this.admin.stop();
  }

  private langOf(bu: BotUserRow | undefined, from: TelegramUser): Lang {
    return isLang(bu?.lang) ? bu.lang : langFromTelegram(from.language_code);
  }

  /** The menu under the message field, in the person's language (sign-in shows it after the code). */
  menuFor(from: TelegramUser): object {
    return mainKeyboard(this.langOf(this.users.seen(from), from));
  }

  private account(id: string): UserRow | undefined {
    return this.s.db.prepare("SELECT * FROM users WHERE telegram_id = ?").get(id) as UserRow | undefined;
  }

  private say(chat: string, lang: Lang, key: TextKey, markup?: object, vars?: Record<string, string | number>) {
    return this.api.sendMessage(chat, t(lang, key, vars), markup);
  }

  /* ───────── updates ───────── */

  async handle(u: TelegramUpdate): Promise<void> {
    const from = u.callback_query?.from ?? u.message?.from;
    try {
      if (u.my_chat_member) {
        const m = u.my_chat_member;
        // Only someone already known: a block is nothing to remember about a stranger.
        if (m.chat.type === "private") this.users.setBlocked(String(m.from.id), m.new_chat_member.status === "kicked");
      } else if (u.callback_query) await this.onCallback(u.callback_query);
      else if (u.message?.from && !u.message.from.is_bot && (u.message.chat.type ?? "private") === "private") await this.onMessage(u.message, u.message.from);
    } catch (err) {
      this.log.error({ err }, "bot: update failed");
      const isPrivate = (u.callback_query?.message?.chat.type ?? u.message?.chat.type ?? "private") === "private";
      if (from && isPrivate) {
        const id = String(from.id);
        await this.say(id, this.langOf(this.users.byId(id), from), "error").catch(() => undefined);
      }
    }
  }

  private async onMessage(msg: TelegramMessage, from: TelegramUser): Promise<void> {
    const bu = this.users.seen(from);
    const id = bu.telegram_id;
    const lang = this.langOf(bu, from);
    const text = (msg.text ?? "").trim();

    const cmd = /^\/([a-z_]+)(?:@\w+)?(?:\s|$)/i.exec(text)?.[1]?.toLowerCase();
    if (cmd) {
      this.states.clear(id);
      if (cmd === "cancel") return void await this.say(id, lang, "cancelled", mainKeyboard(lang));
      if (cmd === "admin") return this.admin.open(id);
      const item = COMMANDS[cmd];
      if (item) return this.onMenu(id, lang, item);
      if (cmd === "start" && !isLang(bu.lang)) return void await this.api.sendMessage(id, t(lang, "pickLang"), langKeyboard);
      return void await this.say(id, lang, cmd === "start" ? "intro" : "menu", mainKeyboard(lang));
    }
    const item = menuItem(text);
    if (item) {
      this.states.clear(id);
      return this.onMenu(id, lang, item);
    }
    if (msg.contact) return this.onContact(msg.contact.phone_number, id, lang);

    const state = this.states.get(id);
    switch (state?.k) {
      case "alifbo":
        if (!text) return void await this.say(id, lang, "askText");
        this.states.set(id, { k: "alifbo", text: msg.text });
        return this.sendScript(id, msg.text as string);
      case "support":
        return this.onSupport(msg, id, lang);
      case "password":
      case "addAdmin":
      case "broadcast":
      case "reason":
        return this.admin.onMessage(msg, state, id);
      default:
        return void await this.say(id, lang, "menu", mainKeyboard(lang));
    }
  }

  private async onCallback(q: TelegramCallback): Promise<void> {
    const data = String(q.data ?? "");
    const id = String(q.from.id);
    if (data.startsWith("pay:")) {
      return this.s.paymentAlerts?.onCallback(q, whoIs(q.from), async (payment) => {
        this.states.set(id, { k: "reason", id: payment });
        await this.api.sendMessage(id, "✍️ Rad etish sababini yozing: xaridor aynan shu matnni oʻqiydi.\nBekor qilish: /cancel");
      });
    }
    const bu = this.users.seen(q.from);
    if (data.startsWith("adm:")) return this.admin.onCallback(q);
    await this.api.call("answerCallbackQuery", { callback_query_id: q.id }).catch(() => undefined);
    const lang = this.langOf(bu, q.from);

    const picked = data.startsWith("lang:") ? data.slice(5) : null;
    if (isLang(picked)) {
      const first = !bu.lang;
      this.users.setLang(id, picked);
      if (q.message) {
        await this.api.call("editMessageReplyMarkup", { chat_id: q.message.chat.id, message_id: q.message.message_id, reply_markup: { inline_keyboard: [] } })
          .catch(() => undefined);
      }
      return void await this.say(id, picked, first ? "intro" : "langSaved", mainKeyboard(picked));
    }
    const to = data.startsWith("ab:") ? (data.slice(3) as Script) : null;
    if (to && SCRIPTS.includes(to)) {
      const state = this.states.get(id);
      if (state?.k === "alifbo" && state.text) return this.sendScript(id, state.text, to);
      this.states.set(id, { k: "alifbo" });
      return void await this.say(id, lang, "askText");
    }
    if (data === "acc:new") return this.createAccount(id, lang);
  }

  /* ───────── the menu ───────── */

  private async onMenu(id: string, lang: Lang, item: MenuItem): Promise<void> {
    switch (item) {
      case "lang":
        return void await this.api.sendMessage(id, t(lang, "pickLang"), langKeyboard);
      case "install":
        return void await this.say(id, lang, "installText", { inline_keyboard: [[{ text: t(lang, "openSite"), url: `${SITE}/#ornatis` }]] });
      case "prices":
        return void await this.api.sendMessage(id, this.pricesText(lang));
      case "alifbo":
        this.states.set(id, { k: "alifbo" });
        return void await this.say(id, lang, "askText");
    }
    const user = this.account(id);
    const write = { inline_keyboard: [[{ text: t(lang, "writeTeam"), url: CONTACT_URL }]] };
    if (user?.blocked_at) return void await this.say(id, lang, "blocked", write);
    if (!user) {
      await this.say(id, lang, "needPhone", {
        keyboard: [[{ text: t(lang, "sendPhone"), request_contact: true }]], resize_keyboard: true, one_time_keyboard: true,
      });
      return;
    }
    if (item === "support") {
      this.states.set(id, { k: "support" });
      return void await this.say(id, lang, "askSupport");
    }
    await this.api.sendMessage(id, this.subText(user, lang), mainKeyboard(lang));
  }

  private pricesText(lang: Lang): string {
    const plans = this.s.settings.plans();
    return [
      t(lang, "pricesTitle", { days: PERIOD_DAYS }),
      ...PRODUCTS.flatMap((p) => [
        "", `<b>${PRODUCT_LABEL[p]}</b>`,
        ...TIERS.flatMap((tier) => {
          const [, quarter, year] = periodPlans(plans[p].tiers[tier]);
          return [
            t(lang, "priceLine", { tier: TIER_LABEL[tier], price: fmtSom(plans[p].tiers[tier].price), units: plans[p].tiers[tier].monthlyUnits }),
            t(lang, "priceLong", { m3: fmtSom(quarter?.price ?? 0), m12: fmtSom(year?.price ?? 0) }),
          ];
        }),
        t(lang, "priceDaily", { tr: fmtSom(DAILY_CHARS.translate), sp: fmtSom(DAILY_CHARS.spellcheck) }),
        t(lang, "priceFree", { n: plans[p].freeWeekly }),
      ]),
      "", t(lang, "pricesHow"),
    ].join("\n");
  }

  private subText(user: UserRow, lang: Lang): string {
    const { products } = this.s.quota.state(user);
    const pending = this.s.payments.mine(user.id).filter((p) => p.status === "pending").length;
    return [
      t(lang, "subTitle"), "",
      ...PRODUCTS.map((p) => {
        const { subscription: sub, free, daily } = products[p];
        if (!sub?.active) return t(lang, "subFree", { app: PRODUCT_LABEL[p], left: free.remaining });
        const line = t(lang, "subActive", { app: PRODUCT_LABEL[p], date: dateTk(sub.expiresAt), units: sub.unitsLeft });
        return daily
          ? `${line}\n${t(lang, "subDaily", {
            tu: fmtSom(daily.translate.used), tl: fmtSom(daily.translate.limit),
            su: fmtSom(daily.spellcheck.used), sl: fmtSom(daily.spellcheck.limit),
          })}`
          : line;
      }),
      ...(pending ? [t(lang, "subPending", { n: pending })] : []),
      "", t(lang, "subHow"),
    ].join("\n");
  }

  /** The text in the other script (Cyrillic ↔ common Latin), or in `to` when a button asked for one. */
  private async sendScript(id: string, text: string, to?: Script): Promise<void> {
    const from = detectScript(text);
    const target = to ?? (from === "cyr" ? "old" : "cyr");
    const buttons = { inline_keyboard: SCRIPTS.filter((x) => x !== target).map((x) => [{ text: SCRIPT_LABEL[x], callback_data: `ab:${x}` }]) };
    const parts = pieces(convert(text, from, target));
    for (const [i, part] of parts.entries()) await this.api.sendMessage(id, esc(part), i === parts.length - 1 ? buttons : undefined);
  }

  /* ───────── the account ───────── */

  /** The person's own number (checked by TelegramFlow): it connects the account that has it. */
  private async onContact(number: string, id: string, lang: Lang): Promise<void> {
    if (this.account(id)) return void await this.say(id, lang, "linked", mainKeyboard(lang));
    const phone = normalizePhone(number);
    if (!phone) {
      await this.say(id, lang, "badPhone", { inline_keyboard: [[{ text: t(lang, "writeTeam"), url: CONTACT_URL }]] });
      return void await this.say(id, lang, "menu", mainKeyboard(lang));
    }
    const user = this.s.users.byLogin({ kind: "phone", value: phone });
    if (!user) {
      // Not made by itself: someone who signs in with e-mail or Google would get a second, empty account.
      this.states.set(id, { k: "newAccount", phone });
      await this.say(id, lang, "noAccount", { inline_keyboard: [[{ text: t(lang, "newAccount"), callback_data: "acc:new" }]] }, { phone });
      return void await this.say(id, lang, "menu", mainKeyboard(lang));
    }
    // Telegram vouches for the number, which also signs into this account: whoever has it now is its owner.
    this.s.db.prepare("UPDATE users SET telegram_id = ? WHERE id = ?").run(id, user.id);
    this.log.info({ userId: user.id }, "bot: account linked");
    await this.say(id, lang, "linked", mainKeyboard(lang));
    await this.onMenu(id, lang, "sub");
  }

  private async createAccount(id: string, lang: Lang): Promise<void> {
    const state = this.states.get(id);
    this.states.clear(id);
    if (this.account(id)) return void await this.say(id, lang, "linked", mainKeyboard(lang));
    if (state?.k !== "newAccount") return void await this.say(id, lang, "startAgain", mainKeyboard(lang));
    // Made in the add-in meanwhile: it is the same number, so the same person.
    if (this.s.users.byLogin({ kind: "phone", value: state.phone })) return this.onContact(state.phone, id, lang);
    this.s.users.create({ phone: state.phone, telegram_id: id, name: this.users.byId(id)?.name ?? null }, { method: "telegram" });
    await this.say(id, lang, "created", mainKeyboard(lang));
  }

  /* ───────── support ───────── */

  private async onSupport(msg: TelegramMessage, id: string, lang: Lang): Promise<void> {
    const user = this.account(id);
    if (!user || user.blocked_at) {
      this.states.clear(id);
      return this.onMenu(id, lang, "support");
    }
    const max = IMAGE_MAX_MB * 1024 * 1024;
    const photo = [...(msg.photo ?? [])].sort((a, b) => b.width - a.width).find((p) => (p.file_size ?? 0) <= max);
    const file = photo ?? (msg.document?.mime_type?.startsWith("image/") && (msg.document.file_size ?? 0) <= max ? msg.document : undefined);
    const text = (msg.text ?? msg.caption ?? "").slice(0, 4096);
    if (!file && (!text.trim() || msg.photo || msg.document)) return void await this.say(id, lang, "supportOnly");
    try {
      let picture: Picture | null = null;
      if (file) {
        const bytes = await this.api.download(file.file_id, max);
        if (!bytes) return void await this.say(id, lang, "supportOnly");
        picture = readPicture({ data: bytes.toString("base64"), w: photo?.width, h: photo?.height });
      }
      this.s.inbox.userSend(user, text, { app: null, platform: "Telegram", version: null }, picture);
    } catch (err) {
      if (!(err instanceof AppError)) throw err;
      return void await this.api.sendMessage(id, esc(errorMessage(err.code, lang, err.params)));
    }
    this.states.set(id, { k: "support" });
    await this.say(id, lang, "supportSent");
  }

  /* ───────── setup ───────── */

  /** The commands and the texts of the bot's profile, in each language; only when they changed. */
  async setup(): Promise<void> {
    const jobs = BOT_LANGS.flatMap(({ id }): [string, object][] => {
      const code = id === "uz" ? {} : { language_code: id };
      return [
        ["setMyCommands", { commands: [
          { command: "start", description: t(id, "cmdStart") }, { command: "obuna", description: t(id, "cmdSub") },
          { command: "alifbo", description: t(id, "cmdAlifbo") }, { command: "yordam", description: t(id, "cmdHelp") },
          { command: "til", description: t(id, "cmdLang") },
        ], ...code }],
        ["setMyDescription", { description: t(id, "intro").replace(/<[^>]+>/g, "").slice(0, 512), ...code }],
        ["setMyShortDescription", { short_description: t(id, "short").slice(0, 120), ...code }],
      ];
    });
    const hash = createHash("sha256").update(JSON.stringify(jobs)).digest("hex").slice(0, 16);
    if (this.s.settings.get<{ hash: string }>("bot_setup")?.hash === hash) return;
    try {
      for (const [method, params] of jobs) await this.api.call(method, params);
      this.s.settings.set("bot_setup", { hash });
    } catch (err) {
      this.log.warn({ err }, "bot: commands not set; trying again at the next start");
    }
  }
}
