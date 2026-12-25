import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, refreshCookie, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
let t: TestApp;
let cookie: string;

async function adminLogin(password = PASS) {
  const res = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password } });
  const c = res.cookies.find((x) => x.name === "qalamly_adm");
  return { res, cookie: c ? `qalamly_adm=${c.value}` : "" };
}
const get = (url: string) => t.app.inject({ method: "GET", url, headers: { cookie } });
const send = (method: "POST" | "PATCH" | "PUT" | "DELETE", url: string, payload?: unknown) =>
  t.app.inject({ method, url, headers: { cookie }, ...(payload !== undefined ? { payload: payload as object } : {}) });

beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS });
  ({ cookie } = await adminLogin());
});
afterEach(() => t.app.close());

describe("admin sign-in", () => {
  it("needs the password and an admin cookie", async () => {
    const wrong = await adminLogin("nope");
    expect(wrong.res.statusCode).toBe(401);
    expect(wrong.res.json().error.code).toBe("ADMIN_BAD_PASSWORD");
    expect((await t.app.inject({ method: "GET", url: "/admin/users" })).statusCode).toBe(401);
    expect((await get("/admin/me")).statusCode).toBe(200);
    const c = (await adminLogin()).res.cookies.find((x) => x.name === "qalamly_adm");
    expect(c).toMatchObject({ httpOnly: true, sameSite: "Strict", path: "/admin" });
  });

  it("does not accept a user's access token", async () => {
    const { body } = await register(t.app);
    const res = await t.app.inject({ method: "GET", url: "/admin/users", headers: { authorization: `Bearer ${body.accessToken}`, cookie: `qalamly_adm=${body.accessToken}` } });
    expect(res.statusCode).toBe(401);
  });

  it("is off without ADMIN_PASSWORD", async () => {
    const off = await makeApp();
    const res = await off.app.inject({ method: "POST", url: "/admin/login", payload: { password: "anything" } });
    expect(res.json().error.code).toBe("ADMIN_OFF");
    await off.app.close();
  });

  it("changing the password ends other admin sessions", async () => {
    const other = (await adminLogin()).cookie;
    const res = await send("POST", "/admin/password", { current: PASS, next: "yangi-parol-456" });
    expect(res.statusCode).toBe(200);
    expect((await t.app.inject({ method: "GET", url: "/admin/me", headers: { cookie: other } })).statusCode).toBe(401);
    cookie = (await adminLogin("yangi-parol-456")).cookie;
    expect((await get("/admin/me")).statusCode).toBe(200);
  });

  it("refuses changes from a foreign origin", async () => {
    const res = await t.app.inject({ method: "POST", url: "/admin/users", headers: { cookie, origin: "https://evil.example" }, payload: { login: "x@y.uz" } });
    expect(res.statusCode).toBe(403);
  });
});

describe("accounts", () => {
  it("lists, searches and opens accounts", async () => {
    const { body } = await register(t.app);
    await register(t.app, "90 111 22 33");
    const all = (await get("/admin/users")).json();
    expect(all.total).toBe(2);
    expect(all.counts).toMatchObject({ all: 2, paid: 0, blocked: 0 });
    expect(JSON.stringify(all)).not.toContain("password_hash");
    const found = (await get("/admin/users?q=ali%40")).json();
    expect(found.items.map((u: { id: string }) => u.id)).toEqual([body.user.id]);
    const one = (await get(`/admin/users/${body.user.id}`)).json();
    expect(one.user).toMatchObject({ email: "ali@example.com", plan: "free", blocked: false });
    expect(one.sessions).toHaveLength(1);
    expect(one.methods).toEqual(["password"]);
  });

  it("knows where an account comes from: signup method, OS, Office app and platform, country", async () => {
    const { body } = await register(t.app);
    const ua = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko)";
    // An older add-in sends no X-Qalam-Client: nothing is guessed.
    await t.app.inject({ method: "GET", url: "/me", headers: { authorization: `Bearer ${body.accessToken}` } });
    expect((await get(`/admin/users/${body.user.id}`)).json().user.signup).toMatchObject({ method: "password", app: null });
    await t.app.inject({
      method: "GET", url: "/me",
      headers: {
        authorization: `Bearer ${body.accessToken}`, "user-agent": ua, "x-qalam-app": "excel",
        "x-qalam-client": "platform=Mac; version=16.92; tz=Asia/Tashkent; lang=uz-UZ",
      },
    });
    const one = (await get(`/admin/users/${body.user.id}`)).json();
    expect(one.user.signup).toMatchObject({ method: "password", app: "excel", platform: "Mac" });
    expect(one.user.env).toMatchObject({ app: "excel", platform: "Mac", officeVersion: "16.92", timezone: "Asia/Tashkent", country: "UZ" });
    expect(one.canMessage).toBe(false);

    const made = (await send("POST", "/admin/users", { login: "90 222 33 44" })).json();
    expect((await get(`/admin/users/${made.user.id}`)).json().user.signup.method).toBe("admin");

    const stats = (await get("/admin/users/stats?days=7")).json();
    expect(stats.totals).toMatchObject({ users: 2, today: 2, period: 2 });
    expect(stats.series).toHaveLength(7);
    expect(stats.byHour.reduce((a: number, b: number) => a + b, 0)).toBe(2);
    expect(stats.methods).toEqual(expect.arrayContaining([{ key: "password", n: 1 }, { key: "admin", n: 1 }]));
    expect(stats.apps).toEqual(expect.arrayContaining([{ key: "excel", n: 1 }]));
    expect(stats.countries).toEqual(expect.arrayContaining([{ key: "UZ", n: 1 }]));

    const excel = (await get("/admin/users?app=excel")).json();
    expect(excel.items.map((u: { id: string }) => u.id)).toEqual([body.user.id]);
    expect((await get("/admin/users?platform=Mac")).json().total).toBe(1);
    expect((await get("/admin/users?app=word")).json().total).toBe(0);
  });

  it("sends a Telegram message only to accounts linked to Telegram, and logs it", async () => {
    const { body } = await register(t.app);
    const none = await send("POST", `/admin/users/${body.user.id}/message`, { text: "Salom" });
    expect(none.json().error.code).toBe("NO_TELEGRAM");
    t.s.db.prepare("UPDATE users SET telegram_id = '777' WHERE id = ?").run(body.user.id);
    expect((await get(`/admin/users/${body.user.id}`)).json().canMessage).toBe(true);
    const ok = await send("POST", `/admin/users/${body.user.id}/message`, { text: "Obunangiz <b>tayyor</b>" });
    expect(ok.statusCode).toBe(200);
    expect(t.tg.sent.at(-1)).toMatchObject({ chatId: "777" });
    expect(t.tg.sent.at(-1)?.text).toContain("Obunangiz &lt;b&gt;tayyor&lt;/b&gt;");
    const log = (await get(`/admin/users/${body.user.id}`)).json().audit;
    expect(log[0]).toMatchObject({ action: "user.message", detail: { text: "Obunangiz <b>tayyor</b>" } });
  });

  it("gives an app's subscription by hand, sets it and ends it", async () => {
    const { body } = await register(t.app);
    const res = await send("POST", `/admin/users/${body.user.id}/subscription`, { action: "add", product: "excel", tier: "standard", months: 2 });
    const u = res.json().user;
    expect(u.plan).toBe("pro");
    expect(u.subscriptions.word).toBeNull();
    expect(u.subscriptions.excel).toMatchObject({ active: true, unitsLeft: 320 });
    expect(Math.round((Date.parse(u.subscriptions.excel.expiresAt) - Date.now()) / 86_400_000)).toBe(60);
    // The add-in sees it too.
    const me = await t.app.inject({ method: "GET", url: "/me", headers: { authorization: `Bearer ${body.accessToken}` } });
    expect(me.json().user.subscriptions.excel).toMatchObject({ active: true, unitsLeft: 320 });
    const set = await send("POST", `/admin/users/${body.user.id}/subscription`, { action: "set", product: "excel", expiresAt: "2099-01-01T00:00:00Z", units: 5 });
    expect(set.json().user.subscriptions.excel).toMatchObject({ unitsLeft: 5, expiresAt: "2099-01-01T00:00:00.000Z" });
    const end = await send("POST", `/admin/users/${body.user.id}/subscription`, { action: "end", product: "excel" });
    expect(end.json().user).toMatchObject({ plan: "free", planExpiresAt: null, subscriptions: { excel: { active: false, unitsLeft: 0 } } });
    const log = (await get("/admin/audit?action=user.plan")).json();
    expect(log.items).toHaveLength(3);
  });

  it("blocks: sessions end, sign-in and requests are refused", async () => {
    const { res, body } = await register(t.app);
    const rt = refreshCookie(res);
    expect((await send("POST", `/admin/users/${body.user.id}/block`, { reason: "spam" })).json().user).toMatchObject({ blocked: true, blockedReason: "spam" });

    const me = await t.app.inject({ method: "GET", url: "/me", headers: { authorization: `Bearer ${body.accessToken}` } });
    expect(me.statusCode).toBe(403);
    expect(me.json().error.code).toBe("ACCOUNT_BLOCKED");
    const refresh = await t.app.inject({ method: "POST", url: "/auth/refresh", headers: { cookie: rt } });
    expect(refresh.statusCode).toBe(401);
    const login = await t.app.inject({ method: "POST", url: "/auth/login", payload: { login: "ali@example.com", password: "parol1234" } });
    expect(login.statusCode).toBe(403);
    expect(login.json().error.code).toBe("ACCOUNT_BLOCKED");

    await send("DELETE", `/admin/users/${body.user.id}/block`);
    const again = await t.app.inject({ method: "POST", url: "/auth/login", payload: { login: "ali@example.com", password: "parol1234" } });
    expect(again.statusCode).toBe(200);
  });

  it("sets a personal limit and resets today's usage", async () => {
    const { body } = await register(t.app);
    const auth = { authorization: `Bearer ${body.accessToken}` };
    await t.app.inject({ method: "POST", url: "/ai/write", headers: auth, payload: { operation: "generate", instructions: "Salom" } });
    await send("PATCH", `/admin/users/${body.user.id}`, { dailyUnits: 100, note: "VIP mijoz" });
    let sub = (await t.app.inject({ method: "GET", url: "/me/subscription", headers: auth })).json();
    expect(sub.usage.limit).toBe(100);
    await send("POST", `/admin/users/${body.user.id}/reset-usage`);
    sub = (await t.app.inject({ method: "GET", url: "/me/subscription", headers: auth })).json();
    expect(sub.usage.used).toBe(0);
  });

  it("edits the profile and keeps logins unique", async () => {
    const a = await register(t.app);
    await register(t.app, "vali@example.com");
    const taken = await send("PATCH", `/admin/users/${a.body.user.id}`, { email: "vali@example.com" });
    expect(taken.json().error.code).toBe("LOGIN_TAKEN");
    const ok = await send("PATCH", `/admin/users/${a.body.user.id}`, { name: "Ali Valiyev", phone: "901234567" });
    expect(ok.json().user).toMatchObject({ name: "Ali Valiyev", phone: "+998901234567" });
    const last = await send("POST", `/admin/users/${a.body.user.id}/unlink`, { method: "password" });
    expect(last.json().error.code).toBe("LAST_LOGIN_METHOD");
  });

  it("resets the password", async () => {
    const { body } = await register(t.app);
    await send("POST", `/admin/users/${body.user.id}/password`, { password: "yangiparol9" });
    const login = await t.app.inject({ method: "POST", url: "/auth/login", payload: { login: "ali@example.com", password: "yangiparol9" } });
    expect(login.statusCode).toBe(200);
  });

  it("creates and deletes accounts, and logs both", async () => {
    const created = await send("POST", "/admin/users", { login: "new@example.com", password: "parol1234", products: ["word"] });
    const id = created.json().user.id;
    expect(created.json().user.plan).toBe("pro");
    expect((await send("DELETE", `/admin/users/${id}`, { confirm: "wrong" })).statusCode).toBe(400);
    expect((await send("DELETE", `/admin/users/${id}`, { confirm: id })).statusCode).toBe(200);
    expect((await get(`/admin/users/${id}`)).statusCode).toBe(404);
    const log = (await get("/admin/audit?action=user.")).json();
    expect(log.items.map((r: { action: string }) => r.action)).toEqual(["user.delete", "user.create"]);
  });

  it("exports CSV without formula injection", async () => {
    await t.app.inject({ method: "POST", url: "/auth/register", payload: { login: "x@example.com", password: "parol1234", name: "=HYPERLINK(1)" } });
    const res = await get("/admin/users.csv");
    expect(res.headers["content-type"]).toContain("text/csv");
    expect(res.body).toContain("'=HYPERLINK(1)");
  });
});

describe("dashboard and settings", () => {
  it("counts accounts and AI use", async () => {
    const { body } = await register(t.app);
    await t.app.inject({ method: "POST", url: "/ai/write", headers: { authorization: `Bearer ${body.accessToken}` }, payload: { operation: "generate", instructions: "Salom" } });
    const o = (await get("/admin/overview?days=7")).json();
    expect(o.totals).toMatchObject({ users: 1, today: 1, period: 1 });
    expect(o.ai.requests).toBe(1);
    expect(o.series).toHaveLength(7);
    expect(o.series.at(-1)).toMatchObject({ signups: 1, requests: 1 });
    expect(o.top[0].id).toBe(body.user.id);
  });

  it("settings saved before the three plans keep their free units and take the default plans", async () => {
    t.s.settings.set("plans", { word: { price: 39_000, monthlyUnits: 120, freeDaily: 9 } });
    const plans = (await get("/admin/settings")).json().plans;
    expect(plans.word).toEqual({ ...(await get("/admin/settings")).json().defaultPlans.word, freeWeekly: 9 });
    expect(plans.word.tiers.basic).toEqual({ price: 49_000, monthlyUnits: 65 });
  });

  it("changes each app's price and allowances", async () => {
    const { body } = await register(t.app);
    const tiers = {
      basic: { price: 39_000, monthlyUnits: 60 },
      standard: { price: 89_000, monthlyUnits: 150 },
      pro: { price: 179_000, monthlyUnits: 320 },
    };
    const plans = { word: { tiers, freeWeekly: 15 }, excel: { tiers: { ...tiers, pro: { price: 249_000, monthlyUnits: 450 } }, freeWeekly: 4 }, powerpoint: { tiers, freeWeekly: 5 } };
    // The old shape (one price per app) is refused.
    expect((await send("PUT", "/admin/settings/plans", { word: { price: 1, monthlyUnits: 1, freeWeekly: 1 }, excel: plans.excel })).statusCode).toBe(400);
    expect((await send("PUT", "/admin/settings/plans", plans)).statusCode).toBe(200);
    expect((await get("/admin/settings")).json().plans).toEqual(plans);
    const auth = { authorization: `Bearer ${body.accessToken}` };
    const sub = (await t.app.inject({ method: "GET", url: "/me/subscription", headers: auth })).json();
    expect(sub.usage.limit).toBe(15);
    const excel = (await t.app.inject({ method: "GET", url: "/me/subscription", headers: { ...auth, "x-qalam-app": "excel" } })).json();
    expect(excel.usage).toMatchObject({ product: "excel", limit: 4 });
  });
});
