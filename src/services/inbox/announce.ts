// What pops up under the header when something new arrives: the team answered in support, or a
// new notification came. Each is announced once per device (kept in localStorage), the newest
// only: five unread notifications make one card, not five. Old ones (a device opened after a
// long break) only light the bell.

import type { InboxState, Note } from "./inboxApi";

const KEY = "qalamly.inbox.seen";
const FRESH_MS = 3 * 24 * 3600_000;
const KEEP = 200;

export interface Seen {
  notes: string[];
  /** The support conversation's updatedAt last announced. */
  support: string | null;
}

export type Announcement = { kind: "support"; at: string } | { kind: "note"; note: Note };

export function loadSeen(): Seen {
  try {
    const v = JSON.parse(localStorage.getItem(KEY) ?? "null") as Partial<Seen> | null;
    return { notes: Array.isArray(v?.notes) ? v.notes.filter((x) => typeof x === "string") : [], support: typeof v?.support === "string" ? v.support : null };
  } catch {
    return { notes: [], support: null };
  }
}

export function saveSeen(seen: Seen): void {
  try {
    localStorage.setItem(KEY, JSON.stringify({ notes: seen.notes.slice(-KEEP), support: seen.support }));
  } catch {
    // storage off in this host: a card may show again after a reload
  }
}

/**
 * The card to show for this inbox state, and what counts as announced afterwards.
 * `quiet` parts (the user is looking at them already) are marked without a card.
 */
export function pickAnnouncement(state: InboxState, seen: Seen, now = Date.now(), quiet: { notes?: boolean; support?: boolean } = {}): { show: Announcement | null; seen: Seen } {
  const next: Seen = { notes: [...seen.notes], support: seen.support };
  let show: Announcement | null = null;

  const s = state.support;
  if (s.unread > 0 && s.lastAuthor === "admin" && s.updatedAt && s.updatedAt !== seen.support) {
    next.support = s.updatedAt;
    if (!quiet.support) show = { kind: "support", at: s.updatedAt };
  }

  const known = new Set(seen.notes);
  const fresh = state.notifications.filter((n) => !n.read && !known.has(n.id));
  for (const n of fresh) next.notes.push(n.id);
  const newest = fresh
    .filter((n) => now - Date.parse(n.createdAt) < FRESH_MS)
    .sort((a, b) => Date.parse(b.createdAt) - Date.parse(a.createdAt))[0];
  if (!show && newest && !quiet.notes) show = { kind: "note", note: newest };

  return { show, seen: next };
}
