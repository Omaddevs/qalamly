import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import { getApiConfig } from "../services/api/config";
import { checkBackendDetails, type BackendFeatures, type BackendStatus } from "../services/api/health";

interface BackendValue {
  status: BackendStatus;
  configured: boolean;
  connected: boolean;
  /** Which optional features the server has on (null until known). */
  features: BackendFeatures | null;
  recheck: () => void;
}

/** How often to retry an unreachable server (ms). */
const RETRY_MS = 8000;

const BackendContext = createContext<BackendValue | null>(null);

export function BackendProvider({ children }: { children: ReactNode }) {
  const config = useMemo(() => getApiConfig(), []);
  const [status, setStatus] = useState<BackendStatus>(config.ok ? "checking" : "notConfigured");
  const [features, setFeatures] = useState<BackendFeatures | null>(null);

  const recheck = useCallback(() => {
    setStatus("checking");
    void checkBackendDetails(config).then((r) => {
      setStatus(r.status);
      if (r.features) setFeatures(r.features);
    });
  }, [config]);

  useEffect(() => {
    if (config.ok) recheck();
  }, [config, recheck]);

  // While the server can't be reached (not started yet, restarting, network down), keep
  // trying quietly, so the pane connects by itself as soon as the server is back.
  useEffect(() => {
    if (status !== "unreachable") return;
    const quiet = () => void checkBackendDetails(config).then((r) => {
      if (r.status !== "connected") return;
      setStatus(r.status);
      setFeatures(r.features);
    });
    const id = window.setInterval(quiet, RETRY_MS);
    window.addEventListener("focus", quiet);
    return () => {
      window.clearInterval(id);
      window.removeEventListener("focus", quiet);
    };
  }, [status, config]);

  const value = useMemo(
    () => ({ status, configured: config.ok, connected: status === "connected", features, recheck }),
    [status, config.ok, features, recheck],
  );
  return <BackendContext.Provider value={value}>{children}</BackendContext.Provider>;
}

export function useBackend(): BackendValue {
  const ctx = useContext(BackendContext);
  if (!ctx) throw new Error("useBackend must be used inside <BackendProvider>");
  return ctx;
}
