// Backend (FastAPI) configuration. The frontend only knows the backend URL;
// it never holds AI/translation provider keys.

export type ApiConfigResult =
  | { ok: true; baseUrl: string }
  | { ok: false; reason: "not_configured" | "invalid_url" | "insecure_url" };

const LOCAL_HOSTS = new Set(["localhost", "127.0.0.1", "[::1]"]);

export function parseApiBaseUrl(raw: string | undefined | null): ApiConfigResult {
  const value = (raw ?? "").trim();
  if (!value) return { ok: false, reason: "not_configured" };
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    return { ok: false, reason: "invalid_url" };
  }
  if (url.protocol !== "https:" && !(url.protocol === "http:" && LOCAL_HOSTS.has(url.hostname))) {
    return { ok: false, reason: "insecure_url" };
  }
  return { ok: true, baseUrl: url.toString().replace(/\/+$/, "") };
}

export function getApiConfig(): ApiConfigResult {
  return parseApiBaseUrl(import.meta.env.VITE_API_BASE_URL);
}
