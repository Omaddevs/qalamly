// Small rules of the support conversation, shared by InboxView.tsx and src/legacy/inbox.ts.

/** The team answers fastest in the Tashkent daytime. */
export const teamAwake = (now = new Date()) => {
  const h = (now.getUTCHours() + 5) % 24;
  return h >= 9 && h < 22;
};

export const dayKey = (iso: string) => new Date(iso).toDateString();

/** Height over width of a picture in a message, within what looks right in a bubble. */
export const imageRatio = (w: number | null, h: number | null) => (w && h ? Math.min(Math.max(h / w, 0.3), 2.2) : 0.62);
