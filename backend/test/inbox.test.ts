import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
let t: TestApp;
let admin: string;
let auth: Record<string, string>;
let userId: string;

const adminCall = (method: "GET" | "POST" | "PUT" | "DELETE", url: string, payload?: object) =>
  t.app.inject({ method, url, headers: { cookie: admin }, ...(payload ? { payload } : {}) });
const me = (method: "GET" | "POST", url: string, payload?: object, headers: Record<string, string> = auth) =>
  t.app.inject({ method, url, headers, ...(payload ? { payload } : {}) });
const note = (over: object = {}) => adminCall("POST", "/admin/notifications", { audience: "all", kind: "update", title: "Yangi imkoniyat", body: "Excel uchun formulalar.", ...over });

beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS, PAYMENTS_CHAT_ID: "777" });
  const login = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  admin = `qalamly_adm=${login.cookies.find((x) => x.name === "qalamly_adm")?.value}`;
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
  userId = body.user.id;
});
afterEach(() => t.app.close());

describe("notifications", () => {
  it("need an account and the admin session", async () => {
    expect((await me("GET", "/me/inbox", undefined, {})).statusCode).toBe(401);
    expect((await t.app.inject({ method: "POST", url: "/admin/notifications", payload: {} })).statusCode).toBe(401);
  });

  it("reach everyone, show unread, and count reads", async () => {
    const sent = await note({ link: { url: "https://qalamly.uz/yangi", label: "Batafsil" } });
    expect(sent.statusCode).toBe(201);
    expect(sent.json().notification.reach).toBe(1);
    const inbox = (await me("GET", "/me/inbox")).json();
    expect(inbox.unread).toBe(1);
    expect(inbox.notifications[0]).toMatchObject({ kind: "update", title: "Yangi imkoniyat", read: false, link: { url: "https://qalamly.uz/yangi", label: "Batafsil" } });
    expect((await me("POST", "/me/notifications/read", { all: true })).json().marked).toBe(1);
    expect((await me("GET", "/me/inbox")).json().unread).toBe(0);
    const list = (await adminCall("GET", "/admin/notifications")).json();
    expect(list.items[0]).toMatchObject({ reads: 1, reach: 1, audience: "all" });
  });

  it("follow the group: paid, free, one app, one account", async () => {
    const other = (await register(t.app, "vali@example.com")).body;
    await note({ audience: "paid", title: "Faqat obunachilarga" });
    await note({ audience: "free", title: "Bepul foydalanuvchilarga" });
    await note({ app: "excel", title: "Excel uchun" });
    await note({ audience: "user", userId: other.user.id, title: "Shaxsiy" });
    const titles = (h: Record<string, string> = auth) => me("GET", "/me/inbox", undefined, h).then((r) => r.json().notifications.map((n: { title: string }) => n.title));
    expect(await titles()).toEqual(["Bepul foydalanuvchilarga"]);
    expect(await titles({ ...auth, "x-qalam-app": "excel" })).toEqual(["Excel uchun", "Bepul foydalanuvchilarga"]);
    expect(await titles({ authorization: `Bearer ${other.accessToken}` })).toEqual(["Shaxsiy", "Bepul foydalanuvchilarga"]);
    await adminCall("POST", `/admin/users/${userId}/subscription`, { action: "add", product: "word", months: 1 });
    expect(await titles()).toEqual(["Faqat obunachilarga"]);
    expect((await adminCall("GET", "/admin/notifications/audience?audience=paid")).json().count).toBe(1);
    expect((await adminCall("GET", "/admin/notifications/audience?audience=free")).json().count).toBe(1);
  });

  it("can be taken back, and reading someone else's does nothing", async () => {
    const other = (await register(t.app, "vali@example.com")).body;
    const id = (await note({ audience: "user", userId: other.user.id })).json().notification.id;
    expect((await me("POST", "/me/notifications/read", { ids: [id] })).json().marked).toBe(0);
    expect((await adminCall("DELETE", `/admin/notifications/${id}`)).statusCode).toBe(200);
    expect((await me("GET", "/me/inbox", undefined, { authorization: `Bearer ${other.accessToken}` })).json().notifications).toEqual([]);
  });

  it("refuse an empty title, a plain-http link, an unknown account", async () => {
    expect((await note({ title: "   " })).statusCode).toBe(400);
    expect((await note({ link: { url: "http://example.com", label: "x" } })).statusCode).toBe(400);
    expect((await note({ audience: "user", userId: "nobody" })).statusCode).toBe(404);
  });

  it("a personal one goes to Telegram when asked and linked", async () => {
    t.s.db.prepare("UPDATE users SET telegram_id = '555' WHERE id = ?").run(userId);
    const res = await note({ audience: "user", userId, telegram: true, title: "Salom <b>", body: "Matn" });
    expect(res.json().notification.telegram).toBe(true);
    expect(t.tg.sent.find((m) => m.chatId === "555")?.text).toContain("Salom &lt;b&gt;");
  });
});

describe("support", () => {
  it("a user's message reaches the team, which answers; both sides see unread and read", async () => {
    const sent = await me("POST", "/me/support", { text: "  Salom!\n\n\n\nToʻlov oʻtmadi\u0007  " }, { ...auth, "x-qalam-app": "excel", "x-qalam-client": "platform=Mac; version=16.92" });
    expect(sent.statusCode).toBe(201);
    expect(sent.json().message).toMatchObject({ author: "user", body: "Salom!\n\nToʻlov oʻtmadi" });
    expect(t.tg.sent.find((m) => m.chatId === "777")?.text).toContain("Yordam: yangi xabar");

    expect((await adminCall("GET", "/admin/badges")).json()).toMatchObject({ support: 1, payments: 0, donations: 0 });
    const threads = (await adminCall("GET", "/admin/support?status=unread")).json();
    expect(threads.items[0]).toMatchObject({ unread: 1, lastAuthor: "user", user: { id: userId } });

    const open = (await adminCall("GET", `/admin/support/${userId}`)).json();
    expect(open.messages[0]).toMatchObject({ app: "excel", platform: "Mac", version: "16.92" });
    expect((await adminCall("GET", "/admin/badges")).json().support).toBe(0);
    expect((await me("GET", "/me/support")).json().thread.teamReadAt).toBeTruthy();

    const answer = await adminCall("POST", `/admin/support/${userId}`, { text: "Tekshirib koʻramiz." });
    expect(answer.json()).toMatchObject({ telegram: false, thread: { userUnread: 1 } });
    const inbox = (await me("GET", "/me/inbox")).json();
    expect(inbox.support).toMatchObject({ unread: 1, lastAuthor: "admin" });
    const chat = (await me("GET", "/me/support")).json();
    expect(chat.messages.map((m: { author: string }) => m.author)).toEqual(["user", "admin"]);
    const newer = (await me("GET", `/me/support?after=${chat.messages[0].id}`)).json();
    expect(newer.messages).toHaveLength(1);
    await me("POST", "/me/support/read");
    expect((await me("GET", "/me/inbox")).json().support.unread).toBe(0);
    expect((await adminCall("GET", `/admin/support/${userId}`)).json().thread.userReadAt).toBeTruthy();
  });

  it("the team can start a conversation, close it, and a new message opens it again", async () => {
    t.s.db.prepare("UPDATE users SET telegram_id = '555' WHERE id = ?").run(userId);
    const first = await adminCall("POST", `/admin/support/${userId}`, { text: "Salom, savolingiz bormi?", telegram: true });
    expect(first.json().telegram).toBe(true);
    expect(t.tg.sent.find((m) => m.chatId === "555")?.text).toContain("Qalamly jamoasidan javob");
    expect((await adminCall("POST", `/admin/support/${userId}/status`, { status: "closed" })).json().thread.status).toBe("closed");
    expect((await adminCall("GET", "/admin/support?status=closed")).json().total).toBe(1);
    await me("POST", "/me/support", { text: "Ha, bor" });
    expect((await me("GET", "/me/support")).json().thread.status).toBe("open");
  });

  it("refuses empty and too long messages and caps a day's messages", async () => {
    expect((await me("POST", "/me/support", { text: " \n " })).statusCode).toBe(400);
    expect((await me("POST", "/me/support", { text: "a".repeat(2001) })).statusCode).toBe(400);
    const now = new Date().toISOString();
    const ins = t.s.db.prepare("INSERT INTO support_messages (user_id, author, body, created_at) VALUES (?, 'user', 'x', ?)");
    for (let i = 0; i < 40; i++) ins.run(userId, now);
    const res = await me("POST", "/me/support", { text: "Yana" });
    expect(res.statusCode).toBe(429);
    expect(res.json().error.code).toBe("SUPPORT_LIMIT");
  });

  it("deleting the account removes its conversation", async () => {
    await me("POST", "/me/support", { text: "Salom" });
    await adminCall("DELETE", `/admin/users/${userId}`, { confirm: userId });
    expect((await adminCall("GET", "/admin/support?status=all")).json().total).toBe(0);
  });

  describe("pictures", () => {
    const PNG = Buffer.from("89504e470d0a1a0a0000000d4948445200000001000000010806000000", "hex");
    const png = (extra = "") => Buffer.concat([PNG, Buffer.from(extra)]).toString("base64");

    it("a screenshot goes with or without text; only its own conversation can fetch it", async () => {
      const res = await me("POST", "/me/support", { text: "", image: { data: png("a"), w: 1280, h: 800 } });
      expect(res.statusCode).toBe(201);
      const m = res.json().message;
      expect(m).toMatchObject({ body: "", image: { mime: "image/png", w: 1280, h: 800 } });
      expect(t.tg.sent.find((x) => x.chatId === "777")?.text).toContain("Rasm biriktirilgan");
      expect((await adminCall("GET", "/admin/support?status=all")).json().items[0].lastText).toBe("📷 Rasm");

      const own = await me("GET", `/me/support/images/${m.id}`);
      expect(own.statusCode).toBe(200);
      expect(own.headers["content-type"]).toBe("image/png");
      expect(own.rawPayload.subarray(0, 8)).toEqual(PNG.subarray(0, 8));
      const other = (await register(t.app, "vali@example.com")).body;
      expect((await me("GET", `/me/support/images/${m.id}`, undefined, { authorization: `Bearer ${other.accessToken}` })).statusCode).toBe(404);
      expect((await adminCall("GET", `/admin/support/images/${m.id}`)).statusCode).toBe(200);
    });

    it("the team can send one back", async () => {
      const res = await adminCall("POST", `/admin/support/${userId}`, { text: "Mana bu yerni bosing", image: { data: png("b") } });
      expect(res.json().message.image).toMatchObject({ mime: "image/png" });
      const chat = (await me("GET", "/me/support")).json();
      expect(chat.messages[0].image).toBeTruthy();
    });

    it("refuses what is not a picture, and a message with neither text nor picture", async () => {
      const bad = await me("POST", "/me/support", { image: { data: Buffer.from("%PDF-1.4 hello").toString("base64") } });
      expect(bad.json().error.code).toBe("IMAGE_TYPE");
      expect((await me("POST", "/me/support", { text: "  " })).statusCode).toBe(400);
    });

    it("caps a day's pictures", async () => {
      const now = new Date().toISOString();
      const ins = t.s.db.prepare("INSERT INTO support_messages (user_id, author, body, created_at, image_mime) VALUES (?, 'user', '', ?, 'image/png')");
      for (let i = 0; i < 15; i++) ins.run(userId, now);
      expect((await me("POST", "/me/support", { image: { data: png("c") } })).json().error.code).toBe("SUPPORT_IMAGE_LIMIT");
      expect((await me("POST", "/me/support", { text: "Matn baribir boradi" })).statusCode).toBe(201);
    });
  });
});
