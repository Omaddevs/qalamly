import { describe, expect, it, vi } from "vitest";
import { ApiClient } from "../api/client";
import { AuthService, getAccessToken } from "./authService";

const ok = { ok: true as const, baseUrl: "https://api.example.com/api/v1" };
const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
const user = { id: "u1", name: "Ali", email: "ali@example.com", phone: null };

describe("AuthService", () => {
  it("signs in with cookies, keeps the access token in memory and returns the user", async () => {
    const fetchMock = vi.fn(async () => json({ accessToken: "acc-1", user }));
    const auth = new AuthService(new ApiClient(ok, fetchMock as unknown as typeof fetch));
    await expect(auth.login("ali@example.com", "secret123", "uz")).resolves.toEqual(user);
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe("https://api.example.com/api/v1/auth/login");
    expect(init.credentials).toBe("include");
    expect(JSON.parse(init.body as string)).toEqual({ login: "ali@example.com", password: "secret123" });
    expect(getAccessToken()).toBe("acc-1");
  });

  it("passes the server's error code through (e.g. ACCOUNT_EXISTS)", async () => {
    const auth = new AuthService(new ApiClient(ok, (async () => json({ error: { code: "ACCOUNT_EXISTS", message: "bor" } }, 409)) as typeof fetch));
    await expect(auth.register("ali@example.com", "secret123", "", "uz")).rejects.toMatchObject({ code: "ACCOUNT_EXISTS" });
  });

  it("treats a guest session or a failed refresh as signed out", async () => {
    const guest = new AuthService(new ApiClient(ok, (async () => json({ accessToken: "g", user: { ...user, isGuest: true } })) as typeof fetch));
    await expect(guest.restore("uz")).resolves.toBeNull();
    const none = new AuthService(new ApiClient(ok, (async () => json({}, 401)) as typeof fetch));
    await expect(none.restore("uz")).resolves.toBeNull();
  });

  it("sends one refresh for parallel restores (a second use of the old cookie would end the session)", async () => {
    const fetchMock = vi.fn(async () => json({ accessToken: "acc-2", user }));
    const auth = new AuthService(new ApiClient(ok, fetchMock as unknown as typeof fetch));
    const [a, b] = await Promise.all([auth.restore("uz"), auth.restore("uz")]);
    expect(a).toEqual(user);
    expect(b).toEqual(user);
    expect(fetchMock).toHaveBeenCalledTimes(1);
    await auth.restore("uz"); // a later restore goes out again
    expect(fetchMock).toHaveBeenCalledTimes(2);
  });

  it("does nothing over the network when no server is configured", async () => {
    const fetchMock = vi.fn();
    const auth = new AuthService(new ApiClient({ ok: false, reason: "not_configured" }, fetchMock as unknown as typeof fetch));
    await expect(auth.restore("uz")).resolves.toBeNull();
    await expect(auth.login("a@b.co", "12345678", "uz")).rejects.toMatchObject({ kind: "not_configured" });
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("forgets the access token on logout", async () => {
    const fetchMock = vi.fn(async () => json({ accessToken: "acc-2", user }));
    const auth = new AuthService(new ApiClient(ok, fetchMock as unknown as typeof fetch));
    await auth.login("ali@example.com", "secret123", "uz");
    await auth.logout("uz");
    expect(getAccessToken()).toBeNull();
  });

  it("validates the Google dialog's message before trusting it", () => {
    const auth = new AuthService(new ApiClient(ok, vi.fn() as unknown as typeof fetch));
    expect(auth.acceptDialogSession(JSON.stringify({ accessToken: "g-1", user }))).toEqual(user);
    expect(getAccessToken()).toBe("g-1");
    expect(() => auth.acceptDialogSession("<script>")).toThrow();
    expect(() => auth.acceptDialogSession(JSON.stringify({ accessToken: 5, user }))).toThrow();
    expect(() => auth.acceptDialogSession(JSON.stringify({ error: { code: "ACCOUNT_NOT_FOUND" } }))).toThrowError(/ACCOUNT_NOT_FOUND/);
  });
});
