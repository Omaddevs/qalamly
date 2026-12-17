import { describe, expect, it, vi } from "vitest";
import { ApiClient } from "../api/client";
import { AuthService, DeviceLimitError, getAccessToken, type AuthEvent } from "./authService";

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

  it("sends this device's id with every request", async () => {
    const fetchMock = vi.fn(async () => json({ accessToken: "acc-1", user }));
    await new AuthService(new ApiClient(ok, fetchMock as unknown as typeof fetch)).login("ali@example.com", "secret123", "uz");
    const [, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    const id = (init.headers as Record<string, string>)["X-Qalam-Device"];
    expect(id).toMatch(/^[A-Za-z0-9_-]{16,64}$/);
    await new AuthService(new ApiClient(ok, fetchMock as unknown as typeof fetch)).login("ali@example.com", "secret123", "uz");
    const [, again] = fetchMock.mock.calls[1] as unknown as [string, RequestInit];
    expect((again.headers as Record<string, string>)["X-Qalam-Device"]).toBe(id);
  });

  it("turns DEVICE_LIMIT into the device picker, and claims with the ticket", async () => {
    const device = { id: "fam1", app: "word", platform: "Mac", os: "macOS", browser: null, signedInAt: "2026-12-01T00:00:00Z", lastUsedAt: "2026-12-17T00:00:00Z", current: false };
    const fetchMock = vi.fn()
      .mockResolvedValueOnce(json({ error: { code: "DEVICE_LIMIT", message: "band", data: { ticket: "t".repeat(40), app: "word", limit: 1, remove: 1, devices: [device], swaps: { used: 1, max: 5, resetAt: null }, expiresAt: "2030-01-01T00:00:00Z" } } }, 409))
      .mockResolvedValueOnce(json({ accessToken: "acc-9", user }));
    const auth = new AuthService(new ApiClient(ok, fetchMock as unknown as typeof fetch));
    const events: AuthEvent[] = [];
    auth.onEvent((e) => events.push(e));
    const err = await auth.login("ali@example.com", "secret123", "uz").catch((e: unknown) => e);
    expect(err).toBeInstanceOf(DeviceLimitError);
    expect(events).toHaveLength(1);
    const limit = (events[0] as Extract<AuthEvent, { type: "limit" }>).limit;
    expect(limit).toMatchObject({ kind: "signin", app: "word", remove: 1, message: "band", swaps: { used: 1, max: 5 } });
    expect(limit.devices[0]?.id).toBe("fam1");
    await expect(auth.claimDevices(limit, ["fam1"], "uz")).resolves.toEqual(user);
    const [url, init] = fetchMock.mock.calls[1] as unknown as [string, RequestInit];
    expect(url).toBe("https://api.example.com/api/v1/auth/devices/claim");
    expect(JSON.parse(init.body as string)).toEqual({ ticket: "t".repeat(40), remove: ["fam1"] });
    expect(getAccessToken()).toBe("acc-9");
  });

  it("says so when this device was removed from the account", async () => {
    const auth = new AuthService(new ApiClient(ok, (async () => json({ error: { code: "DEVICE_REMOVED", message: "chiqarildi" } }, 401)) as typeof fetch));
    const events: AuthEvent[] = [];
    auth.onEvent((e) => events.push(e));
    await expect(auth.restore("uz")).resolves.toBeNull();
    expect(events).toEqual([{ type: "removed", message: "chiqarildi" }]);
  });

  it("opens the picker from the Google dialog's answer too", async () => {
    const auth = new AuthService(new ApiClient(ok, vi.fn() as unknown as typeof fetch));
    const msg = JSON.stringify({ error: { code: "DEVICE_LIMIT", message: "band", data: { ticket: "x".repeat(40), app: "excel", devices: [], swaps: { used: 0, max: 0 } } } });
    expect(() => auth.acceptDialogSession(msg)).toThrow(DeviceLimitError);
  });
});
