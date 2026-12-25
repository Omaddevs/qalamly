// How a signed-in device is called (DeviceGate.tsx, and src/legacy/account.ts).

import type { DeviceInfo } from "../../services/auth/authService";

type T = (key: "dv.online", params: { app: string }) => string;

export const appName = (app: string | null) => (app === "excel" ? "Excel" : app === "powerpoint" ? "PowerPoint" : "Word");

/** "Word · Mac", "Word Online · Chrome, Windows". */
export function deviceName(d: Pick<DeviceInfo, "app" | "platform" | "os" | "browser">, t: T): { title: string; sub: string | null } {
  const app = appName(d.app);
  switch (d.platform) {
    case "OfficeOnline":
      return { title: t("dv.online", { app }), sub: [d.browser, d.os].filter(Boolean).join(", ") || null };
    case "Mac":
      return { title: `${app} · Mac`, sub: null };
    case "PC":
      return { title: `${app} · Windows`, sub: null };
    case "iOS":
      return { title: `${app} · iPhone / iPad`, sub: null };
    case "Android":
      return { title: `${app} · Android`, sub: null };
    default:
      return { title: d.os ? `${app} · ${d.os}` : app, sub: d.browser };
  }
}
