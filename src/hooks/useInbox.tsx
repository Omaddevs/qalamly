// The inbox for the whole pane: notifications and the support conversation's state, asked for
// once a minute (more often while the user waits for the team or has the inbox open), when the
// pane comes back into view, and on demand. Something new shows a card under the header
// (InboxToast) and lights the bell (InboxBell).

import { createContext, useCallback, useContext, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { useAuth } from "./useAuth";
import { useI18n } from "../i18n";
import { loadSeen, pickAnnouncement, saveSeen, type Announcement } from "../services/inbox/announce";
import { getInbox, markNotesRead, type InboxState, type SupportThread } from "../services/inbox/inboxApi";

export type InboxTab = "notes" | "support";

interface InboxValue {
  state: InboxState | null;
  /** Unread notifications plus the team's unseen answers: the bell's number. */
  badge: number;
  announcement: Announcement | null;
  dismiss: () => void;
  refresh: () => void;
  /** The tab the user has open (null: the inbox is closed); nothing on it is announced. */
  setWatching: (tab: InboxTab | null) => void;
  markAllRead: () => Promise<void>;
  /** The support conversation changed here (a message sent, answers read). */
  setThread: (thread: SupportThread) => void;
}

const Ctx = createContext<InboxValue | null>(null);

const IDLE_MS = 60_000;
const WAITING_MS = 25_000;
const OPEN_MS = 15_000;

export function InboxProvider({ children }: { children: ReactNode }) {
  const { user } = useAuth();
  const { locale } = useI18n();
  const userId = user?.id ?? null;
  const [state, setState] = useState<InboxState | null>(null);
  const [announcement, setAnnouncement] = useState<Announcement | null>(null);
  const [watching, setWatchingState] = useState<InboxTab | null>(null);
  const watchingRef = useRef<InboxTab | null>(null);
  const busy = useRef(false);

  const apply = useCallback((next: InboxState) => {
    setState(next);
    const w = watchingRef.current;
    const { show, seen } = pickAnnouncement(next, loadSeen(), Date.now(), { notes: w === "notes", support: w === "support" });
    saveSeen(seen);
    if (show) setAnnouncement(show);
  }, []);

  const refresh = useCallback(() => {
    if (!userId || busy.current) return;
    busy.current = true;
    getInbox(locale)
      .then(apply)
      .catch(() => { /* keep the last state: the bell just shows less */ })
      .finally(() => { busy.current = false; });
  }, [userId, locale, apply]);

  useEffect(() => {
    if (!userId) {
      setState(null);
      setAnnouncement(null);
      return;
    }
    refresh();
  }, [userId, refresh]);

  const waiting = state?.support.lastAuthor === "user" && state.support.status === "open";
  const every = watching ? OPEN_MS : waiting ? WAITING_MS : IDLE_MS;
  useEffect(() => {
    if (!userId) return;
    const onVisible = () => { if (document.visibilityState === "visible") refresh(); };
    const id = window.setInterval(onVisible, every);
    document.addEventListener("visibilitychange", onVisible);
    window.addEventListener("focus", onVisible);
    return () => {
      window.clearInterval(id);
      document.removeEventListener("visibilitychange", onVisible);
      window.removeEventListener("focus", onVisible);
    };
  }, [userId, refresh, every]);

  const setWatching = useCallback((tab: InboxTab | null) => {
    watchingRef.current = tab;
    setWatchingState(tab);
    // Opening what the card is about makes the card pointless.
    if (tab) setAnnouncement((a) => (a && (a.kind === "support" ? tab === "support" : tab === "notes") ? null : a));
  }, []);

  const markAllRead = useCallback(async () => {
    setState((s) => (s ? { ...s, unread: 0, notifications: s.notifications.map((n) => ({ ...n, read: true })) } : s));
    try {
      await markNotesRead(locale, "all");
    } catch {
      refresh();
    }
  }, [locale, refresh]);

  const setThread = useCallback((thread: SupportThread) => {
    setState((s) => (s ? { ...s, support: thread } : s));
  }, []);

  const value = useMemo<InboxValue>(() => ({
    state,
    badge: (state?.unread ?? 0) + (state?.support.unread ?? 0),
    announcement,
    dismiss: () => setAnnouncement(null),
    refresh,
    setWatching,
    markAllRead,
    setThread,
  }), [state, announcement, refresh, setWatching, markAllRead, setThread]);

  return <Ctx.Provider value={value}>{children}</Ctx.Provider>;
}

export function useInbox(): InboxValue {
  const v = useContext(Ctx);
  if (!v) throw new Error("useInbox outside InboxProvider");
  return v;
}
