import { describe, expect, it, vi } from "vitest";
import { checkBackend } from "./health";

describe("checkBackend", () => {
  it("is notConfigured without a URL and sends nothing", async () => {
    const fetchMock = vi.fn();
    await expect(checkBackend({ ok: false, reason: "not_configured" }, fetchMock)).resolves.toBe("notConfigured");
    expect(fetchMock).not.toHaveBeenCalled();
  });
  it("is connected when /health answers", async () => {
    const fetchMock = vi.fn(async () => new Response("{}", { status: 200 }));
    await expect(checkBackend({ ok: true, baseUrl: "https://api.example.com" }, fetchMock as unknown as typeof fetch)).resolves.toBe("connected");
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe("https://api.example.com/health");
  });
  it("is unreachable on errors", async () => {
    const fetchMock = vi.fn(async () => new Response("", { status: 502 }));
    await expect(checkBackend({ ok: true, baseUrl: "https://api.example.com" }, fetchMock as unknown as typeof fetch)).resolves.toBe("unreachable");
  });
});
