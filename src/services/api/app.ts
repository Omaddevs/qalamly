// The Office app the add-in runs in, sent with every request (X-Qalam-App): the server charges
// AI use to that app's subscription or free allowance. Word until Office tells us otherwise.

export type ClientApp = "word" | "excel";

let app: ClientApp = "word";

export const setClientApp = (a: string | null | undefined) => {
  app = a === "excel" ? "excel" : "word";
};

export const clientApp = (): ClientApp => app;

// Where the add-in runs, sent as X-Qalam-Client so the admin panel can show which Office platform,
// build and time zone (country) each account uses. Nothing that identifies the person.
let platform: string | null = null;
let version: string | null = null;
let known = false;

export const setClientEnv = (env: { platform: string | null; version: string | null }) => {
  platform = env.platform;
  version = env.version;
  known = true;
};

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
