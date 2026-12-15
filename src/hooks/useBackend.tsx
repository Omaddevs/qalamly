import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import { getApiConfig } from "../services/api/config";
import { checkBackend, type BackendStatus } from "../services/api/health";

interface BackendValue {
  status: BackendStatus;
  configured: boolean;
  connected: boolean;
  recheck: () => void;
}

const BackendContext = createContext<BackendValue | null>(null);

export function BackendProvider({ children }: { children: ReactNode }) {
  const config = useMemo(() => getApiConfig(), []);
  const [status, setStatus] = useState<BackendStatus>(config.ok ? "checking" : "notConfigured");

  const recheck = useCallback(() => {
    setStatus("checking");
    void checkBackend(config).then(setStatus);
  }, [config]);

  useEffect(() => {
    if (config.ok) recheck();
  }, [config, recheck]);

  const value = useMemo(
    () => ({ status, configured: config.ok, connected: status === "connected", recheck }),
    [status, config.ok, recheck],
  );
  return <BackendContext.Provider value={value}>{children}</BackendContext.Provider>;
}

export function useBackend(): BackendValue {
  const ctx = useContext(BackendContext);
  if (!ctx) throw new Error("useBackend must be used inside <BackendProvider>");
  return ctx;
}
