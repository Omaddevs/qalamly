import { clientApp, clientEnvHeader, deviceId } from "./app";
import { getApiConfig, type ApiConfigResult } from "./config";

export type ApiErrorKind = "not_configured" | "network" | "timeout" | "http" | "invalid_response";

export class ApiError extends Error {
  constructor(
    public readonly kind: ApiErrorKind,
    message: string,
    public readonly status?: number,
    /** Machine-readable code from the server's error body, e.g. ACCOUNT_EXISTS. */
    public readonly code?: string,
    /** Human-readable message from the server, already in the requested language. */
    public readonly serverMessage?: string,
    /** More from the server about the error (e.g. the devices to choose from on DEVICE_LIMIT). */
    public readonly data?: Record<string, unknown>,
  ) {
    super(message);
    this.name = "ApiError";
  }
}

export interface RequestOptions {
  method?: "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
  body?: unknown;
  timeoutMs?: number;
  signal?: AbortSignal;
  /** Bearer token from the (future) auth service. Never a provider API key. */
  accessToken?: string;
  /** Send and accept cookies (the httpOnly refresh-token cookie used by the auth endpoints). */
  withCredentials?: boolean;
  /** Interface language, so server messages come back in it. */
  lang?: string;
}

/** Thin JSON client for the qalamly backend (backend/). */
export class ApiClient {
  constructor(
    private readonly config: ApiConfigResult = getApiConfig(),
    private readonly fetchImpl: typeof fetch = (...args) => fetch(...args),
  ) {}

  get isConfigured(): boolean {
    return this.config.ok;
  }

  async request<T>(path: string, options: RequestOptions = {}): Promise<T> {
    if (!this.config.ok) {
      throw new ApiError("not_configured", `Backend is not configured (${this.config.reason}).`);
    }
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), options.timeoutMs ?? 30_000);
    options.signal?.addEventListener("abort", () => controller.abort(), { once: true });

    const headers: Record<string, string> = { Accept: "application/json", "X-Qalam-App": clientApp(), "X-Qalam-Client": clientEnvHeader(), "X-Qalam-Device": deviceId() };
    if (options.body !== undefined) headers["Content-Type"] = "application/json";
    if (options.accessToken) headers.Authorization = `Bearer ${options.accessToken}`;
    if (options.lang) headers["X-Lang"] = options.lang;

    let response: Response;
    try {
      response = await this.fetchImpl(`${this.config.baseUrl}/${path.replace(/^\/+/, "")}`, {
        method: options.method ?? "GET",
        headers,
        body: options.body !== undefined ? JSON.stringify(options.body) : undefined,
        signal: controller.signal,
        credentials: options.withCredentials ? "include" : "same-origin",
      });
    } catch (err) {
      if (controller.signal.aborted) throw new ApiError("timeout", "Request timed out or was cancelled.");
      throw new ApiError("network", err instanceof Error ? err.message : "Network error");
    } finally {
      clearTimeout(timeout);
    }

    if (!response.ok) {
      const body = (await response.json().catch(() => null)) as { error?: { code?: unknown; message?: unknown; data?: unknown } } | null;
      const code = typeof body?.error?.code === "string" ? body.error.code : undefined;
      const message = typeof body?.error?.message === "string" ? body.error.message.slice(0, 300) : undefined;
      const data = body?.error?.data && typeof body.error.data === "object" ? body.error.data as Record<string, unknown> : undefined;
      throw new ApiError("http", `Request failed with status ${response.status}.`, response.status, code, message, data);
    }
    try {
      return (await response.json()) as T;
    } catch {
      throw new ApiError("invalid_response", "Response was not valid JSON.", response.status);
    }
  }
}
