// When to remind that a subscription ends (ExpiryNotice.tsx, and src/legacy/notices.ts).

export const DAY_MS = 24 * 3600_000;
const WINDOW_DAYS = 3;
export const DISMISS_KEY = "qalam.expiryDismissed";

export type ExpiryStage = "soon" | "last" | "ended";

/** Which card to show for an end date, or none. */
export function expiryStage(expiresAt: string, now = Date.now()): ExpiryStage | null {
  const left = Date.parse(expiresAt) - now;
  if (Number.isNaN(left)) return null;
  if (left <= -WINDOW_DAYS * DAY_MS || left > WINDOW_DAYS * DAY_MS) return null;
  return left <= 0 ? "ended" : left <= DAY_MS ? "last" : "soon";
}
