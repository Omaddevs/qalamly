import { ApiClient } from "./client";
import type { ApiConfigResult } from "./config";

export type BackendStatus = "checking" | "connected" | "notConfigured" | "unreachable";

/** Real connectivity check: no request at all when no backend URL is configured. */
export async function checkBackend(config: ApiConfigResult, fetchImpl?: typeof fetch): Promise<BackendStatus> {
  if (!config.ok) return "notConfigured";
  try {
    await new ApiClient(config, fetchImpl).request("health", { timeoutMs: 8000 });
    return "connected";
  } catch {
    return "unreachable";
  }
}
