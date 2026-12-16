import { useEffect, useState } from "react";
import { setClientApp, setClientEnv } from "../services/api/app";
import { initOffice, type HostInfo } from "../services/office/officeHost";

export function useOfficeHost(): HostInfo | null {
  const [info, setInfo] = useState<HostInfo | null>(null);
  useEffect(() => {
    let alive = true;
    void initOffice().then((result) => {
      setClientApp(result.app);
      setClientEnv({ platform: result.platform, version: result.version });
      if (alive) setInfo(result);
    });
    return () => {
      alive = false;
    };
  }, []);
  return info;
}
