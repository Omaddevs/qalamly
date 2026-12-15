import { getApiConfig, type ApiConfigResult } from "./config";

export type ApiErrorKind = "not_configured" | "network" | "timeout" | "http" | "invalid_response";

export class ApiError extends Error {
  constructor(
    public readonly kind: ApiErrorKind,
    message: string,
    public readonly status?: number,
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
}

/** Thin JSON client for the OfficeAI FastAPI backend. */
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

    const headers: Record<string, string> = { Accept: "application/json" };
    if (options.body !== undefined) headers["Content-Type"] = "application/json";
    if (options.accessToken) headers.Authorization = `Bearer ${options.accessToken}`;

    let response: Response;
    try {
      response = await this.fetchImpl(`${this.config.baseUrl}/${path.replace(/^\/+/, "")}`, {
        method: options.method ?? "GET",
        headers,
        body: options.body !== undefined ? JSON.stringify(options.body) : undefined,
        signal: controller.signal,
      });
    } catch (err) {
      if (controller.signal.aborted) throw new ApiError("timeout", "Request timed out or was cancelled.");
      throw new ApiError("network", err instanceof Error ? err.message : "Network error");
    } finally {
      clearTimeout(timeout);
    }

    if (!response.ok) throw new ApiError("http", `Request failed with status ${response.status}.`, response.status);
    try {
      return (await response.json()) as T;
    } catch {
      throw new ApiError("invalid_response", "Response was not valid JSON.", response.status);
    }
  }
}
