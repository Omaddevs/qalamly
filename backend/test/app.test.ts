import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { loadConfig } from "../src/config.js";
import { hashPassword, verifyPassword } from "../src/lib/crypto.js";
import { makeApp, type TestApp } from "./helpers.js";
import { aiKeyWatch } from "../src/ai/keyWatch.js";

let t: TestApp;
beforeEach(async () => {
  t = await makeApp();
});
afterEach(() => t.app.close());

describe("app", () => {
  it("health reports which features are on", async () => {
    const res = await t.app.inject({ url: "/health" });
    expect(res.json()).toMatchObject({ status: "ok", features: { ai: true, telegram: true, google: false } });
  });

  it("health says the AI is off while Anthropic refuses the key or the balance is spent", async () => {
    aiKeyWatch.outOfCredit();
    try {
      expect((await t.app.inject({ url: "/health" })).json().features).toMatchObject({ ai: false, aiProblem: "credit" });
    } finally {
      aiKeyWatch.accepted();
    }
    expect((await t.app.inject({ url: "/health" })).json().features).toMatchObject({ ai: true, aiProblem: null });
  });

  it("allows the add-in's origin with credentials and nobody else", async () => {
    const ok = await t.app.inject({ method: "OPTIONS", url: "/auth/login", headers: { origin: "https://localhost:3000", "access-control-request-method": "POST" } });
    expect(ok.headers["access-control-allow-origin"]).toBe("https://localhost:3000");
    expect(ok.headers["access-control-allow-credentials"]).toBe("true");
    const evil = await t.app.inject({ method: "OPTIONS", url: "/auth/login", headers: { origin: "https://evil.example", "access-control-request-method": "POST" } });
    expect(evil.headers["access-control-allow-origin"]).toBeUndefined();
  });

  it("answers unknown routes in the common error format", async () => {
    const res = await t.app.inject({ url: "/nope", headers: { "x-lang": "ru" } });
    expect(res.statusCode).toBe(404);
    expect(res.json()).toEqual({ error: { code: "NOT_FOUND", message: "Не найдено." } });
  });

  it("sends security headers", async () => {
    const res = await t.app.inject({ url: "/health" });
    expect(res.headers["x-content-type-options"]).toBe("nosniff");
    expect(res.headers["content-security-policy"]).toContain("default-src 'none'");
  });

  it("rate-limits password attempts", async () => {
    const codes = new Set<number>();
    for (let i = 0; i < 12; i++) {
      const r = await t.app.inject({ method: "POST", url: "/auth/login", payload: { login: "x@y.uz", password: "parol1234" } });
      codes.add(r.statusCode);
    }
    expect(codes.has(429)).toBe(true);
  });
});

describe("config", () => {
  it("refuses a short JWT secret with a clear message", () => {
    expect(() => loadConfig({ JWT_SECRET: "short" })).toThrow(/JWT_SECRET must be at least 32/);
  });

  it("refuses localhost defaults in production", () => {
    const secret = "x".repeat(40);
    expect(() => loadConfig({ NODE_ENV: "production", JWT_SECRET: secret })).toThrow(/PUBLIC_URL[\s\S]*CORS_ORIGINS/);
    const ok = loadConfig({
      NODE_ENV: "production", JWT_SECRET: secret,
      PUBLIC_URL: "https://api.qalam.uz", CORS_ORIGINS: "https://addin.qalam.uz",
    });
    expect(ok.publicUrl).toBe("https://api.qalam.uz");
  });
});

describe("passwords", () => {
  it("hash with scrypt and verify", async () => {
    const h = await hashPassword("parol1234");
    expect(h).toMatch(/^scrypt\$32768\$8\$1\$/);
    expect(await verifyPassword("parol1234", h)).toBe(true);
    expect(await verifyPassword("parol1235", h)).toBe(false);
  });
});
