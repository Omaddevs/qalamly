import { ApiClient } from "./client";
import type { ApiConfigResult } from "./config";

export type BackendStatus = "checking" | "connected" | "notConfigured" | "unreachable";

/** Optional server features, as GET /health reports them. Unknown until the first check. */
export interface BackendFeatures {
  ai: boolean;
  google: boolean;
  telegram: boolean;
}

function featuresOf(body: unknown): BackendFeatures | null {
  const f = (body as { features?: Record<string, unknown> } | null)?.features;
  if (!f || typeof f !== "object") return null;
  return { ai: f.ai === true, google: f.google === true, telegram: f.telegram === true };
}

/** Connectivity check with the server's feature list: no request at all without a backend URL. */
export async function checkBackendDetails(
  config: ApiConfigResult, fetchImpl?: typeof fetch,
): Promise<{ status: BackendStatus; features: BackendFeatures | null }> {
  if (!config.ok) return { status: "notConfigured", features: null };
  try {
    const body = await new ApiClient(config, fetchImpl).request<unknown>("health", { timeoutMs: 8000 });
    return { status: "connected", features: featuresOf(body) };
  } catch {
    return { status: "unreachable", features: null };
  }
}

/** Real connectivity check: no request at all when no backend URL is configured. */
export async function checkBackend(config: ApiConfigResult, fetchImpl?: typeof fetch): Promise<BackendStatus> {
  return (await checkBackendDetails(config, fetchImpl)).status;
}
