import { describe, expect, it, vi } from "vitest";
import { parseApiBaseUrl } from "./config";
import { ApiClient, ApiError } from "./client";

describe("parseApiBaseUrl", () => {
  it("is not configured when empty", () => {
    expect(parseApiBaseUrl("")).toEqual({ ok: false, reason: "not_configured" });
    expect(parseApiBaseUrl(undefined)).toEqual({ ok: false, reason: "not_configured" });
  });
  it("accepts https and strips trailing slashes", () => {
    expect(parseApiBaseUrl("https://api.example.com/v1/")).toEqual({ ok: true, baseUrl: "https://api.example.com/v1" });
  });
  it("allows http only for localhost", () => {
    expect(parseApiBaseUrl("http://localhost:8000")).toMatchObject({ ok: true });
    expect(parseApiBaseUrl("http://api.example.com")).toEqual({ ok: false, reason: "insecure_url" });
  });
  it("rejects garbage", () => {
    expect(parseApiBaseUrl("not a url")).toEqual({ ok: false, reason: "invalid_url" });
  });
});

describe("ApiClient", () => {
  const ok = { ok: true as const, baseUrl: "https://api.example.com" };

  it("throws not_configured without a backend and never calls fetch", async () => {
    const fetchMock = vi.fn();
    const client = new ApiClient({ ok: false, reason: "not_configured" }, fetchMock);
    await expect(client.request("health")).rejects.toMatchObject({ kind: "not_configured" });
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("sends JSON with bearer token and parses the response", async () => {
    const fetchMock = vi.fn(async () => new Response(JSON.stringify({ status: "ok" }), { status: 200 }));
    const client = new ApiClient(ok, fetchMock as unknown as typeof fetch);
    await expect(client.request("/health", { method: "POST", body: { a: 1 }, accessToken: "t" })).resolves.toEqual({ status: "ok" });
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe("https://api.example.com/health");
    expect(init.body).toBe('{"a":1}');
    expect((init.headers as Record<string, string>).Authorization).toBe("Bearer t");
  });

  it("maps HTTP errors", async () => {
    const client = new ApiClient(ok, (async () => new Response("no", { status: 503 })) as typeof fetch);
    const err = await client.request("x").catch((e: unknown) => e);
    expect(err).toBeInstanceOf(ApiError);
    expect(err).toMatchObject({ kind: "http", status: 503 });
  });

  it("maps network errors", async () => {
    const client = new ApiClient(ok, (async () => { throw new TypeError("Failed to fetch"); }) as typeof fetch);
    await expect(client.request("x")).rejects.toMatchObject({ kind: "network" });
  });
});
