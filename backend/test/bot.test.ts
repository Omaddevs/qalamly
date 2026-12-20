import { readFileSync } from "node:fs";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import type { TelegramMessage, TelegramUser } from "../src/auth/telegram.js";
import { pieces } from "../src/bot/bot.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
const PNG = Buffer.from("89504e470d0a1a0a0000000d4948445200000001000000010806000000", "hex");
const VALI: TelegramUser = { id: 5, first_name: "Vali", language_code: "uz" };
const BOSS: TelegramUser = { id: 9, first_name: "Boss", username: "boss" };
let t: TestApp;
let n = 0;

const msg = (from: TelegramUser, m: Partial<TelegramMessage>) =>
  t.telegram.handleUpdate({ update_id: ++n, message: { message_id: n, chat: { id: from.id, type: "private" }, from, ...m } });
const tap = (from: TelegramUser, data: string, chat: { id: number; type: string } = { id: from.id, type: "private" }, message_id = 1) =>
  t.telegram.handleUpdate({ update_id: ++n, callback_query: { id: String(n), from, data, message: { message_id, chat } } });
const last = () => t.tg.sent.at(-1)!;
const alertText = () => t.tg.calls.filter((c) => c.method === "answerCallbackQuery").at(-1)?.params.text;
const phoneUser = (phone = "+998901234567") => t.s.users.create({ phone, name: "Vali" }, { method: "telegram" });
const becomeAdmin = async () => {
  await msg(BOSS, { text: "/admin" });
  await msg(BOSS, { text: PASS });
};

beforeEach(async () => { t = await makeApp({ ADMIN_PASSWORD: PASS }); });
afterEach(() => t.app.close());

describe("the menu", () => {
  it("asks the language first, then introduces qalamly in it", async () => {
    await msg(VALI, { text: "/start" });
    expect(last().text).toContain("Tilni tanlang");
    await tap(VALI, "lang:ru");
    expect(last().text).toContain("Здравствуйте");
    await msg(VALI, { text: "/start" });
    expect(last().text).toContain("Здравствуйте");
  });

  it("converts text between the scripts, with buttons for the others", async () => {
    await msg(VALI, { text: "🔤 Kirill ↔ Lotin" });
    await msg(VALI, { text: "Ўзбекистон <гўзал>" });
    expect(last().text).toBe("Oʻzbekiston &lt;goʻzal&gt;");
    await tap(VALI, "ab:new");
    expect(last().text).toBe("Özbekiston &lt;gözal&gt;");
    await msg(VALI, { text: "Salom" });
    expect(last().text).toBe("Салом");
  });

  it("shows the prices the admin set, and nothing in groups", async () => {
    await msg(VALI, { text: "💰 Narxlar" });
    expect(last().text).toContain("49 000 soʻm, 65 AI birlik");
    expect(last().text).toContain("kuniga 30 000 belgi tarjima va 30 000 belgi imlo tekshiruvi");
    const before = t.tg.sent.length;
    await t.telegram.handleUpdate({ update_id: ++n, message: { chat: { id: -100, type: "supergroup" }, from: VALI, text: "salom" } });
    expect(t.tg.sent.length).toBe(before);
  });
});

describe("the account", () => {
  it("is linked by the person's own number; then the subscription shows", async () => {
    const u = phoneUser();
    t.s.subs.extend(u.id, "word", 30, 90);
    await msg(VALI, { text: "/obuna" });
    expect(last().text).toContain("hisobingizni ulang");
    await msg(VALI, { contact: { phone_number: "998901234567", user_id: 6 } });
    expect(t.s.users.byId(u.id)?.telegram_id).toBeNull();
    await msg(VALI, { contact: { phone_number: "998901234567", user_id: 5 } });
    expect(t.s.users.byId(u.id)?.telegram_id).toBe("5");
    expect(last().text).toMatch(/Word<\/b>: \d\d\.\d\d\.\d{4} gacha, 90 AI birlik/);
    expect(last().text).toContain("Bugun: tarjima 0 / 30 000, imlo 0 / 30 000 belgi");
    expect(last().text).toMatch(/Excel<\/b>: obuna yoʻq/);
  });

  it("is made only when asked, so an e-mail account is not doubled by mistake", async () => {
    await msg(VALI, { contact: { phone_number: "+998901234567", user_id: 5 } });
    expect(t.s.users.byLogin({ kind: "phone", value: "+998901234567" })).toBeUndefined();
    await tap(VALI, "acc:new");
    expect(t.s.users.byLogin({ kind: "phone", value: "+998901234567" })).toMatchObject({ telegram_id: "5", name: "Vali", signup_method: "telegram" });
    await tap(VALI, "acc:new");
    expect(last().text).toContain("ulandi");
  });
});

describe("support from the bot", () => {
  it("joins the add-in's conversation, and the answer comes back to the bot", async () => {
    const u = phoneUser();
    await msg(VALI, { contact: { phone_number: "998901234567", user_id: 5 } });
    await msg(VALI, { text: "/yordam" });
    await msg(VALI, { text: "Excel ochilmayapti" });
    t.tg.file = PNG;
    await msg(VALI, { caption: "mana", photo: [{ file_id: "a", width: 90, height: 90 }, { file_id: "b", width: 800, height: 600 }] });
    const rows = t.s.inbox.messages(u.id);
    expect(rows.map((m) => [m.body, m.platform, m.image_mime, m.image_w])).toEqual([["Excel ochilmayapti", "Telegram", null, null], ["mana", "Telegram", "image/png", 800]]);
    const res = await t.s.inbox.adminSend(t.s.users.byId(u.id)!, "Yangilang", false);
    expect(res.telegram).toBe(true);
    expect(last()).toMatchObject({ chatId: "5" });
    await msg(VALI, { text: "/cancel" });
    await msg(VALI, { text: "bu endi yordamga bormaydi" });
    expect(t.s.inbox.messages(u.id)).toHaveLength(3);
  });

  it("is refused to a blocked account", async () => {
    const u = phoneUser();
    await msg(VALI, { contact: { phone_number: "998901234567", user_id: 5 } });
    await msg(VALI, { text: "/yordam" });
    t.s.db.prepare("UPDATE users SET blocked_at = '2026-01-01' WHERE id = ?").run(u.id);
    await msg(VALI, { text: "salom" });
    expect(last().text).toContain("bloklangan");
    expect(t.s.inbox.messages(u.id)).toHaveLength(0);
  });
});

describe("bot admins", () => {
  it("get in with the panel's password, which is deleted from the chat; a new password ends them", async () => {
    await msg(BOSS, { text: "/admin" });
    await msg(BOSS, { text: "notoʻgʻri" });
    expect(t.s.botUsers.isAdmin("9")).toBe(false);
    await tap(BOSS, "adm:stats");
    expect(last().text).not.toContain("Statistika");
    await becomeAdmin();
    expect(t.s.botUsers.isAdmin("9")).toBe(true);
    expect(t.tg.calls.filter((c) => c.method === "deleteMessage")).toHaveLength(2);
    await tap(BOSS, "adm:stats");
    expect(last().text).toContain("Hisoblar: <b>0</b>");

    const auth = t.s.settings.get<{ hash: string; version: number }>("admin_auth")!;
    t.s.settings.set("admin_auth", { ...auth, version: auth.version + 1 });
    expect(t.s.botUsers.isAdmin("9")).toBe(false);
  });

  it("five wrong passwords close the door for an hour", async () => {
    for (let i = 0; i < 5; i++) {
      await msg(VALI, { text: "/admin" });
      await msg(VALI, { text: "x" });
    }
    await msg(VALI, { text: "/admin" });
    expect(last().text).toContain("Bir soatdan keyin");
    await msg(VALI, { text: PASS });
    expect(t.s.botUsers.isAdmin("5")).toBe(false);
  });

  it("send a message to everyone after confirming; who blocked the bot is skipped next time", async () => {
    await msg(VALI, { text: "/start" });
    await msg({ id: 6, first_name: "Ali" }, { text: "/start" });
    await becomeAdmin();
    t.tg.gone.add("6");
    await tap(BOSS, "adm:bc:copy");
    await msg(BOSS, { text: "Yangilik!" });
    expect(last().text).toContain("<b>3</b> kishiga");
    expect(t.tg.calls.some((c) => c.method === "copyMessage")).toBe(false);
    await tap(BOSS, "adm:bc:go");
    await expect.poll(() => t.tg.calls.filter((c) => c.method === "editMessageText").at(-1)?.params.text).toContain("Yetib bordi: 2 / 3");
    expect(t.s.botUsers.reachable()).toEqual(["5", "9"]);
  });
});

describe("payments in the bot", () => {
  const HUMO = { humo: { number: "9860123456789012", holder: "Ali", enabled: true } };
  let userId: string;
  const pay = async (fill = "") => {
    const { body } = await register(t.app, `x${++n}@example.com`);
    userId = body.user.id;
    const res = await t.app.inject({
      method: "POST", url: "/billing/payments", headers: { authorization: `Bearer ${body.accessToken}` },
      payload: { product: "word", method: "humo", receipt: { data: Buffer.concat([PNG, Buffer.from(fill)]).toString("base64") } },
    });
    return (res.json() as { payment: { id: string } }).payment.id;
  };
  beforeEach(async () => {
    t.s.settings.set("payment_cards", HUMO);
    t.s.settings.set("payments_chat", { chatId: "-100777" });
    await becomeAdmin();
  });

  it("reach the chat and the admins; only an admin decides, and every copy shows it", async () => {
    const id = await pay();
    await expect.poll(() => t.tg.sent.filter((m) => m.text.startsWith("💳 <b>Yangi toʻlov")).map((m) => m.chatId)).toEqual(["-100777", "9"]);
    const group = { id: -100777, type: "supergroup" };
    await tap(VALI, `pay:yes:${id}`, group);
    expect(alertText()).toContain("adminlari uchun");
    expect(t.s.payments.byId(id)?.status).toBe("pending");

    await tap(BOSS, `pay:ok:${id}`, group);
    expect(t.s.payments.byId(id)?.status).toBe("pending");
    await tap(BOSS, `pay:yes:${id}`, group);
    expect(t.s.payments.byId(id)).toMatchObject({ status: "approved", decided_by: "admin" });
    expect(t.s.subs.get(userId, "word")?.units_left).toBe(65);
    await expect.poll(() => t.tg.calls.filter((c) => c.method === "editMessageText").map((c) => c.params.chat_id)).toEqual(["-100777", "9"]);
    expect(t.tg.calls.filter((c) => c.method === "editMessageText").at(-1)?.params.text).toContain("tasdiqlandi</b> · @boss");

    // A second tap changes nothing.
    await tap(BOSS, `pay:yes:${id}`, group);
    expect(alertText()).toContain("allaqachon");
    expect(t.s.subs.get(userId, "word")?.units_left).toBe(65);
    const log = t.s.db.prepare("SELECT detail FROM admin_audit WHERE action = 'payment.approve'").all() as { detail: string }[];
    expect(log.map((r) => JSON.parse(r.detail))).toEqual([expect.objectContaining({ payment: id, via: "bot", admin: "@boss" })]);
  });

  it("are rejected with the admin's own words", async () => {
    const id = await pay("b");
    await tap(BOSS, `pay:rx:${id}`);
    await msg(BOSS, { text: "Summa kam" });
    expect(t.s.payments.byId(id)).toMatchObject({ status: "rejected", reason: "Summa kam" });
  });

  it("approved by the AI check alone can be taken back", async () => {
    const id = await pay("c");
    t.s.payments.approve(id, "auto");
    await tap(BOSS, `pay:undo:${id}`);
    expect(t.s.payments.byId(id)?.status).toBe("approved");
    await tap(BOSS, `pay:undo2:${id}`);
    expect(t.s.payments.byId(id)).toMatchObject({ status: "rejected", reason: "Toʻlov kartaga tushmagan" });
    expect(t.s.subs.get(userId, "word")?.units_left).toBe(0);
  });
});

it("cuts long texts at spaces", () => {
  const text = "salom dunyo ".repeat(800).trim();
  const out = pieces(text);
  expect(out.every((p) => p.length <= 4000)).toBe(true);
  expect(out.map((p) => p.trim()).join(" ")).toBe(text);
});

it("uses the add-in's own converter", () => {
  const read = (p: string) => readFileSync(new URL(p, import.meta.url), "utf8");
  expect(read("../src/bot/alifbo.ts").endsWith(read("../../src/modules/transliteration/alifbo.ts"))).toBe(true);
});
