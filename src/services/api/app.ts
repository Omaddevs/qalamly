// The Office app the add-in runs in, sent with every request (X-Qalam-App): the server charges
// AI use to that app's subscription or free allowance. Word until Office tells us otherwise.

export type ClientApp = "word" | "excel" | "powerpoint";

/** Each app's name, as Office writes it. */
export const APP_LABEL: Record<ClientApp, string> = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };

let app: ClientApp = "word";

export const setClientApp = (a: string | null | undefined) => {
  app = a === "excel" || a === "powerpoint" ? a : "word";
};

export const clientApp = (): ClientApp => app;

// Where the add-in runs, sent as X-Qalam-Client so the admin panel can show which Office platform,
// build and time zone (country) each account uses. Nothing that identifies the person.
let platform: string | null = null;
let version: string | null = null;
let known = false;

let markKnown: () => void = () => undefined;
const knownPromise = new Promise<void>((resolve) => {
  markKnown = resolve;
});

export const setClientEnv = (env: { platform: string | null; version: string | null }) => {
  platform = env.platform;
  version = env.version;
  known = true;
  markKnown();
};

export const clientPlatform = () => platform;

/**
 * Resolves once Office has said which app and platform this is (at most `ms` later), so a session
 * restored on start-up is counted for the right app and device. Outside Office it resolves at once.
 */
export function whenClientKnown(ms = 4000): Promise<void> {
  if (known || typeof Office === "undefined") return Promise.resolve();
  return Promise.race([knownPromise, new Promise<void>((r) => setTimeout(r, ms))]);
}

// This device, as the server counts devices for a subscription: a random id kept in the add-in's
// storage (X-Qalam-Device). Not tied to the person or the hardware; clearing storage makes a new one.
const DEVICE_KEY = "qalam.device";
let device: string | null = null;

export function deviceId(): string {
  if (device) return device;
  try {
    const saved = localStorage.getItem(DEVICE_KEY);
    if (saved && /^[A-Za-z0-9_-]{16,64}$/.test(saved)) return (device = saved);
  } catch {
    // no storage: an id for this session only
  }
  const bytes = new Uint8Array(16);
  crypto.getRandomValues(bytes);
  device = btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  try {
    localStorage.setItem(DEVICE_KEY, device);
  } catch {
    // kept in memory
  }
  return device;
}

/** Empty until Office has said where it runs, so an Excel request is never counted as Word. */
export function clientEnvHeader(): string {
  if (!known) return "";
  const parts: string[] = [];
  if (platform) parts.push(`platform=${platform}`);
  if (version) parts.push(`version=${version}`);
  try {
    const tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
    if (tz) parts.push(`tz=${tz}`);
  } catch {
    // no Intl time zone: the country stays unknown
  }
  if (typeof navigator !== "undefined" && navigator.language) parts.push(`lang=${navigator.language}`);
  // Header values must be ASCII.
  return parts.join("; ").replace(/[^\x20-\x7e]/g, "");
}
