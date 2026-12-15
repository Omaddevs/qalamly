import { useEffect, useState } from "react";
import { initOffice, type HostInfo } from "../services/office/officeHost";

export function useOfficeHost(): HostInfo | null {
  const [info, setInfo] = useState<HostInfo | null>(null);
  useEffect(() => {
    let alive = true;
    void initOffice().then((result) => alive && setInfo(result));
    return () => {
      alive = false;
    };
  }, []);
  return info;
}
