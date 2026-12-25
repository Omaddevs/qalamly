import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, refreshCookie, register, type TestApp } from "./helpers.js";

let t: TestApp;
beforeEach(async () => {
  t = await makeApp();
});
afterEach(() => t.app.close());

describe("register / login", () => {
  it("creates an account and signs in", async () => {
    const { res, body } = await register(t.app);
    expect(res.statusCode).toBe(200);
    expect(body.accessToken).toMatch(/^ey/);
    expect(body.user).toMatchObject({ email: "ali@example.com", name: "Ali", plan: "free", isGuest: false, linked: { password: true } });
    expect(res.cookies.find((c) => c.name === "qalam_rt")?.httpOnly).toBe(true);
    expect(JSON.stringify(body)).not.toContain("password_hash");
  });

  it("normalises phone logins", async () => {
    const { body } = await register(t.app, "90 123 45 67");
    expect(body.user).toMatchObject({ phone: "+998901234567", email: null });
    const login = await t.app.inject({ method: "POST", url: "/auth/login", payload: { login: "+998 (90) 123-45-67", password: "parol1234" } });
    expect(login.statusCode).toBe(200);
  });

  it("answers the codes the add-in reacts to, in the requested language", async () => {
    await register(t.app);
    const again = await register(t.app, "ALI@example.com");
    expect(again.res.statusCode).toBe(409);
    expect(again.res.json().error.code).toBe("ACCOUNT_EXISTS");

    const missing = await t.app.inject({
      method: "POST", url: "/auth/login", headers: { "x-lang": "en" }, payload: { login: "no@example.com", password: "whatever1" },
    });
    expect(missing.statusCode).toBe(404);
    expect(missing.json().error).toEqual({ code: "ACCOUNT_NOT_FOUND", message: "No account found. Create one first." });

    const wrong = await t.app.inject({ method: "POST", url: "/auth/login", payload: { login: "ali@example.com", password: "notmypass" } });
    expect(wrong.statusCode).toBe(401);
    expect(wrong.json().error.code).toBe("BAD_CREDENTIALS");
  });

  it("validates input", async () => {
    const weak = await t.app.inject({ method: "POST", url: "/auth/register", payload: { login: "a@b.uz", password: "short" } });
    expect(weak.json().error.code).toBe("WEAK_PASSWORD");
    const bad = await t.app.inject({ method: "POST", url: "/auth/register", payload: { login: "not-a-login", password: "parol1234" } });
    expect(bad.json().error.code).toBe("BAD_LOGIN");
    const junk = await t.app.inject({ method: "POST", url: "/auth/login", headers: { "content-type": "application/json" }, payload: "{oops" });
    expect(junk.statusCode).toBe(400);
    expect(junk.json().error.code).toBe("BAD_REQUEST");
  });
});

describe("refresh / logout", () => {
  it("rotates the refresh token and returns the user", async () => {
    const { res } = await register(t.app);
    const first = refreshCookie(res);
    const r1 = await t.app.inject({ method: "POST", url: "/auth/refresh", headers: { cookie: first } });
    expect(r1.statusCode).toBe(200);
    expect(r1.json().user.email).toBe("ali@example.com");
    expect(refreshCookie(r1)).not.toBe(first);
  });

  it("revokes the whole chain when an old refresh token is reused", async () => {
    const { res } = await register(t.app);
    const first = refreshCookie(res);
    const r1 = await t.app.inject({ method: "POST", url: "/auth/refresh", headers: { cookie: first } });
    const second = refreshCookie(r1);
    const reuse = await t.app.inject({ method: "POST", url: "/auth/refresh", headers: { cookie: first } });
    expect(reuse.statusCode).toBe(401);
    const after = await t.app.inject({ method: "POST", url: "/auth/refresh", headers: { cookie: second } });
    expect(after.statusCode).toBe(401);
  });

  it("signs out", async () => {
    const { res } = await register(t.app);
    const cookie = refreshCookie(res);
    const out = await t.app.inject({ method: "POST", url: "/auth/logout", headers: { cookie } });
    expect(out.statusCode).toBe(204);
    const r = await t.app.inject({ method: "POST", url: "/auth/refresh", headers: { cookie } });
    expect(r.json().error.code).toBe("NO_SESSION");
  });
});

describe("me", () => {
  it("needs a valid access token", async () => {
    expect((await t.app.inject({ url: "/me" })).statusCode).toBe(401);
    expect((await t.app.inject({ url: "/me", headers: { authorization: "Bearer nope" } })).statusCode).toBe(401);
    const { body } = await register(t.app);
    const me = await t.app.inject({ url: "/me", headers: { authorization: `Bearer ${body.accessToken}` } });
    expect(me.json().user.id).toBe(body.user.id);
    const sub = await t.app.inject({ url: "/me/subscription", headers: { authorization: `Bearer ${body.accessToken}` } });
    expect(sub.json()).toMatchObject({ plan: "free", usage: { used: 0, limit: 6, remaining: 6 } });
  });
});

describe("telegram", () => {
  async function start(mode: "login" | "signup" = "signup") {
    const res = await t.app.inject({ method: "POST", url: "/auth/telegram/start", payload: { phone: "901234567", mode } });
    return res;
  }
  const status = async (id: string) => (await t.app.inject({ url: `/auth/telegram/${id}` })).json();

  it("signs up after the bot confirms the user's own number", async () => {
    const res = await start();
    expect(res.statusCode).toBe(200);
    const { id, botUrl } = res.json();
    expect(botUrl).toBe(`https://t.me/qalam_test_bot?start=${id}`);
    expect(await status(id)).toEqual({ status: "pending" });

    await t.telegram.handleUpdate({ update_id: 1, message: { chat: { id: 77 }, from: { id: 5 }, text: `/start ${id}` } });
    expect(await status(id)).toEqual({ status: "opened" });

    // Someone else's contact is refused.
    await t.telegram.handleUpdate({ update_id: 2, message: { chat: { id: 77 }, from: { id: 5 }, contact: { phone_number: "998901234567", user_id: 9 } } });
    expect((await status(id)).status).toBe("opened");

    await t.telegram.handleUpdate({ update_id: 3, message: { chat: { id: 77 }, from: { id: 5 }, contact: { phone_number: "+998901234567", user_id: 5 } } });
    const st = await status(id);
    expect(st.status).toBe("verified");
    expect(t.tg.sent.at(-1)?.text).toContain(st.code);

    const wrong = await t.app.inject({ method: "POST", url: `/auth/telegram/${id}/verify`, payload: { code: st.code === "000000" ? "111111" : "000000", mode: "signup" } });
    expect(wrong.json().error.code).toBe("TG_BAD_CODE");

    const ok = await t.app.inject({ method: "POST", url: `/auth/telegram/${id}/verify`, payload: { code: st.code, mode: "signup", name: "Vali" } });
    expect(ok.statusCode).toBe(200);
    expect(ok.json().user).toMatchObject({ phone: "+998901234567", name: "Vali", linked: { telegram: true } });

    // A request works once.
    const again = await t.app.inject({ method: "POST", url: `/auth/telegram/${id}/verify`, payload: { code: st.code, mode: "signup" } });
    expect(again.json().error.code).toBe("TG_EXPIRED");
  });

  // The bot proves the number, so the tab does not matter: "Kirish" creates a missing account,
  // and "Roʻyxatdan oʻtish" opens one that exists.
  async function verifyWith(mode: "login" | "signup", updateId: number) {
    const { id } = (await start(mode)).json();
    await t.telegram.handleUpdate({ update_id: updateId, message: { chat: { id: 77 }, from: { id: 5 }, text: `/start ${id}` } });
    await t.telegram.handleUpdate({ update_id: updateId + 1, message: { chat: { id: 77 }, from: { id: 5 }, contact: { phone_number: "+998901234567", user_id: 5 } } });
    const { code } = await status(id);
    return t.app.inject({ method: "POST", url: `/auth/telegram/${id}/verify`, payload: { code, mode } });
  }

  it("creates the account from the sign-in tab, then opens the same one from either tab", async () => {
    const first = await verifyWith("login", 10);
    expect(first.statusCode).toBe(200);
    const userId = first.json().user.id;
    expect(first.json().user).toMatchObject({ phone: "+998901234567", linked: { telegram: true } });
    const second = await verifyWith("signup", 20);
    expect(second.statusCode).toBe(200);
    expect(second.json().user.id).toBe(userId);
  });

  it("opens an account made with a password on the same number", async () => {
    const made = await register(t.app, "901234567");
    const res = await verifyWith("signup", 30);
    expect(res.statusCode).toBe(200);
    expect(res.json().user.id).toBe(made.res.json().user.id);
  });

  it("locks the request after too many wrong codes", async () => {
    const { id } = (await start()).json();
    await t.telegram.handleUpdate({ update_id: 1, message: { chat: { id: 1 }, from: { id: 2 }, text: `/start ${id}` } });
    await t.telegram.handleUpdate({ update_id: 2, message: { chat: { id: 1 }, from: { id: 2 }, contact: { phone_number: "998901234567", user_id: 2 } } });
    const { code } = await status(id);
    const bad = code === "000000" ? "111111" : "000000";
    const codes: string[] = [];
    for (let i = 0; i < 5; i++) {
      const r = await t.app.inject({ method: "POST", url: `/auth/telegram/${id}/verify`, payload: { code: bad, mode: "signup" } });
      codes.push(r.json().error.code);
    }
    expect(codes).toEqual(["TG_BAD_CODE", "TG_BAD_CODE", "TG_BAD_CODE", "TG_BAD_CODE", "TG_TOO_MANY"]);
    expect((await status(id)).status).toBe("expired");
  });
});

describe("google", () => {
  it("reports that it is not configured inside the Office dialog", async () => {
    const res = await t.app.inject({ url: "/auth/google?mode=login&lang=en&client=office&origin=https%3A%2F%2Flocalhost%3A3000" });
    expect(res.headers["content-type"]).toContain("text/html");
    expect(res.body).toContain("GOOGLE_NOT_CONFIGURED");
    expect(res.body).toContain("messageParent");
    // Answers the add-in's origin across domains, and says so on screen if that fails.
    expect(res.body).toContain('var target = "https://localhost:3000"');
    expect(res.body).toContain("Google sign-in is not enabled yet.");
    expect(res.headers["cross-origin-opener-policy"]).toBe("unsafe-none");
  });

  it("never answers an origin outside CORS_ORIGINS", async () => {
    const res = await t.app.inject({ url: "/auth/google?mode=login&origin=https%3A%2F%2Fevil.example" });
    expect(res.body).toContain("var target = null");
  });

  it("signs up with a verified Google account", async () => {
    const g = await makeApp({ GOOGLE_CLIENT_ID: "cid", GOOGLE_CLIENT_SECRET: "secret" });
    g.s.fetch = (async (url: string) =>
      new Response(JSON.stringify(String(url).includes("token")
        ? { access_token: "at" }
        : { sub: "g-1", email: "Zarina@Gmail.com", email_verified: true, name: "Zarina</script><img src=x onerror=alert(1)>" }), { status: 200 })) as typeof fetch;
    const start = await g.app.inject({ url: "/auth/google?mode=signup&lang=uz" });
    expect(start.statusCode).toBe(302);
    const state = new URL(start.headers.location as string).searchParams.get("state");
    const cb = await g.app.inject({ url: `/auth/google/callback?state=${state}&code=abc` });
    expect(cb.body).toContain("accessToken");
    expect(cb.body).toContain("zarina@gmail.com");
    // A hostile profile name can't break out of the script block.
    expect(cb.body).not.toContain("Zarina</script>");
    expect(cb.body).toContain("Zarina\\u003c/script>");
    // The state can't be used twice.
    const replay = await g.app.inject({ url: `/auth/google/callback?state=${state}&code=abc` });
    expect(replay.body).toContain("GOOGLE_FAILED");
    await g.app.close();
  });

  it("creates the account from the sign-in tab too: Google has proved who it is", async () => {
    const g = await makeApp({ GOOGLE_CLIENT_ID: "cid", GOOGLE_CLIENT_SECRET: "secret" });
    g.s.fetch = (async (url: string) =>
      new Response(JSON.stringify(String(url).includes("token")
        ? { access_token: "at" }
        : { sub: "g-2", email: "new@gmail.com", email_verified: true, name: "Nodira" }), { status: 200 })) as typeof fetch;
    const signIn = async () => {
      const start = await g.app.inject({ url: "/auth/google?mode=login&lang=uz" });
      const state = new URL(start.headers.location as string).searchParams.get("state");
      return (await g.app.inject({ url: `/auth/google/callback?state=${state}&code=abc` })).body;
    };
    const first = await signIn();
    expect(first).toContain("accessToken");
    expect(first).toContain("new@gmail.com");
    expect(await signIn()).toContain("accessToken");
    const n = g.s.db.prepare("SELECT COUNT(*) AS n FROM users WHERE google_sub = 'g-2'").get() as { n: number };
    expect(n.n).toBe(1);
    await g.app.close();
  });
});

describe("google in the user's browser", () => {
  const googleApp = async (sub = "g-b") => {
    const g = await makeApp({ GOOGLE_CLIENT_ID: "cid", GOOGLE_CLIENT_SECRET: "secret" });
    g.s.fetch = (async (url: string) =>
      new Response(JSON.stringify(String(url).includes("token")
        ? { access_token: "at" }
        : { sub, email: "browser@gmail.com", email_verified: true, name: "Bek" }), { status: 200 })) as typeof fetch;
    return g;
  };
  /** The pane starts a request, the browser opens its page and signs in at Google. */
  const throughGoogle = async (g: TestApp, lang = "uz") => {
    const start = await g.app.inject({ method: "POST", url: "/auth/browser/start", payload: { lang } });
    expect(start.statusCode).toBe(200);
    const req = start.json() as { id: string; secret: string; code: string; url: string };
    const pageRes = await g.app.inject({ url: new URL(req.url).pathname });
    const go = await g.app.inject({ url: `/auth/google?browser=${req.id}&lang=${lang}` });
    const state = new URL(go.headers.location as string).searchParams.get("state");
    const cb = await g.app.inject({ url: `/auth/google/callback?state=${state}&code=abc` });
    return { req, page: pageRes, cb };
  };
  const status = (g: TestApp, id: string, secret: string) =>
    g.app.inject({ method: "POST", url: `/auth/browser/${id}/status`, payload: { secret } });
  const finish = (g: TestApp, id: string, secret: string) =>
    g.app.inject({ method: "POST", url: `/auth/browser/${id}/finish`, payload: { secret } });

  it("is refused while Google is off", async () => {
    const res = await t.app.inject({ method: "POST", url: "/auth/browser/start", payload: {} });
    expect(res.json().error.code).toBe("GOOGLE_NOT_CONFIGURED");
  });

  it("shows the pane's code, then hands the session to the pane, once", async () => {
    const g = await googleApp();
    const start = await g.app.inject({ method: "POST", url: "/auth/browser/start", payload: { lang: "en" } });
    const req = start.json() as { id: string; secret: string; code: string };
    expect((await status(g, req.id, req.secret)).json()).toEqual({ status: "pending" });
    expect((await finish(g, req.id, req.secret)).json().error.code).toBe("SIGNIN_EXPIRED");

    const pageRes = await g.app.inject({ url: `/auth/browser/${req.id}` });
    expect(pageRes.headers["content-type"]).toContain("text/html");
    expect(pageRes.body).toContain(`<b>${req.code}</b>`);
    expect(pageRes.body).toContain("Continue with Google");
    // The secret is the pane's alone: never on the page.
    expect(pageRes.body).not.toContain(req.secret);

    const go = await g.app.inject({ url: `/auth/google?browser=${req.id}&lang=en` });
    const state = new URL(go.headers.location as string).searchParams.get("state");
    const cb = await g.app.inject({ url: `/auth/google/callback?state=${state}&code=abc` });
    expect(cb.body).toContain("Signed in");
    // No session in the browser: no token on the page, no cookie.
    expect(cb.body).not.toContain("accessToken");
    expect(cb.cookies.find((c) => c.name === "qalam_rt")).toBeUndefined();

    expect((await status(g, req.id, req.secret)).json()).toEqual({ status: "done" });
    expect((await status(g, req.id, "x".repeat(40))).json().error.code).toBe("SIGNIN_EXPIRED");
    expect((await finish(g, req.id, "x".repeat(40))).json().error.code).toBe("SIGNIN_EXPIRED");

    const done = await finish(g, req.id, req.secret);
    expect(done.statusCode).toBe(200);
    expect(done.json().user).toMatchObject({ email: "browser@gmail.com" });
    expect(done.cookies.find((c) => c.name === "qalam_rt")?.httpOnly).toBe(true);

    expect((await finish(g, req.id, req.secret)).json().error.code).toBe("SIGNIN_EXPIRED");
    expect((await status(g, req.id, req.secret)).json()).toEqual({ status: "expired" });
    await g.app.close();
  });

  it("tells the pane when the account is blocked", async () => {
    const g = await googleApp("g-blocked");
    const first = await throughGoogle(g);
    expect((await finish(g, first.req.id, first.req.secret)).statusCode).toBe(200);
    g.s.db.prepare("UPDATE users SET blocked_at = ? WHERE google_sub = 'g-blocked'").run(new Date().toISOString());
    const second = await throughGoogle(g);
    expect(second.cb.statusCode).toBe(400);
    const st = (await status(g, second.req.id, second.req.secret)).json();
    expect(st).toMatchObject({ status: "failed", error: { code: "ACCOUNT_BLOCKED" } });
    await g.app.close();
  });

  it("refuses an unknown or expired request in the browser", async () => {
    const g = await googleApp();
    const unknown = await g.app.inject({ url: "/auth/google?browser=nope&lang=uz" });
    expect(unknown.body).toContain("eskirgan");
    const start = await g.app.inject({ method: "POST", url: "/auth/browser/start", payload: {} });
    const req = start.json() as { id: string; secret: string };
    g.s.db.prepare("UPDATE browser_requests SET expires_at = ? WHERE id = ?").run(new Date(Date.now() - 1000).toISOString(), req.id);
    expect((await g.app.inject({ url: `/auth/browser/${req.id}` })).body).toContain("eskirgan");
    expect((await status(g, req.id, req.secret)).json()).toEqual({ status: "expired" });
    await g.app.close();
  });
});
