// Keeps the history the same on every device of the account: on for everyone unless the user
// turns it off in History (backend/src/me/history.ts). Changes made here wait in an outbox (localStorage, so they survive
// closing the pane) and go up a moment later; changes from other devices are pulled on start,
// when the pane comes back into view, and every minute while it is open.

import { useEffect, useSyncExternalStore } from "react";
import { ApiClient, ApiError } from "../api/client";
import { authService, getAccessToken } from "../auth/authService";
import { allLocal, applyRemote, localItem, onLocalChange, type LocalChange, type RemoteItem } from "./store";

export interface SyncState {
  /** null until the server said (or when signed out). */
  on: boolean | null;
  busy: boolean;
  /** When the last pull finished, ms. */
  lastSync: number | null;
  error: boolean;
}

const PULL_EVERY_MS = 60_000;
const PUSH_DELAY_MS = 1_500;
const BATCH = 25;
/** Items in one upload, by size (the server takes 16 MB; leave room). */
const BATCH_CHARS = 4_000_000;

const client = new ApiClient();
let owner: string | null = null;
let lang = "uz";
let state: SyncState = { on: null, busy: false, lastSync: null, error: false };
const subs = new Set<() => void>();
const set = (patch: Partial<SyncState>) => {
  state = { ...state, ...patch };
  subs.forEach((fn) => fn());
};

async function authed<T>(path: string, init: { method?: "GET" | "PUT" | "DELETE"; body?: unknown; timeoutMs?: number } = {}): Promise<T> {
  const send = () => client.request<T>(path, { ...init, accessToken: getAccessToken() ?? undefined, lang });
  try {
    return await send();
  } catch (err) {
    if (!(err instanceof ApiError && err.status === 401)) throw err;
    if (!(await authService.restore(lang))) throw err;
    return send();
  }
}

// ---- Outbox and cursor, per account ---------------------------------------------------------

/** Waiting changes by item id; t tells a change made during an upload from the one sent. */
type Outbox = Record<string, Pick<LocalChange, "store" | "deleted"> & { t?: number }>;
const outboxKey = (o: string) => `qalamly.hist.outbox.${o}`;
const cursorKey = (o: string) => `qalamly.hist.cursor.${o}`;
/** This device has sent what it kept before sync (its first upload for the account). */
const seededKey = (o: string) => `qalamly.hist.seeded.${o}`;

/** Puts everything this device keeps for the account into the outbox. */
async function seed(o: string): Promise<void> {
  const box = outbox(o);
  for (const { store, id } of await allLocal(o)) box[id] ??= { store };
  write(outboxKey(o), box);
  write(seededKey(o), true);
}
const read = <T,>(key: string, fallback: T): T => {
  try {
    return (JSON.parse(globalThis.localStorage?.getItem(key) ?? "null") as T | null) ?? fallback;
  } catch {
    return fallback;
  }
};
const write = (key: string, value: unknown) => {
  try {
    globalThis.localStorage?.setItem(key, JSON.stringify(value));
  } catch {
    /* storage full or blocked: the outbox lives until the pane closes */
  }
};
const outbox = (o: string) => read<Outbox>(outboxKey(o), {});

// ---- Push and pull --------------------------------------------------------------------------

let pushTimer: ReturnType<typeof setTimeout> | null = null;
let pushing: Promise<void> | null = null;
let pulling: Promise<void> | null = null;

function schedulePush() {
  if (pushTimer) clearTimeout(pushTimer);
  pushTimer = setTimeout(() => void push(), PUSH_DELAY_MS);
}

async function push(): Promise<void> {
  if (pushing) return pushing;
  const o = owner;
  if (!o || state.on !== true) return;
  pushing = (async () => {
    try {
      for (;;) {
        const box = outbox(o);
        const ids = Object.keys(box);
        if (!ids.length || owner !== o) return;
        const items: RemoteItem[] = [];
        const sent: string[] = [];
        let chars = 0;
        for (const id of ids.slice(0, BATCH)) {
          const entry = box[id];
          if (!entry) continue;
          const item = entry.deleted ? null : await localItem(entry.store, id);
          // Deleted here (or gone since): the server keeps a tombstone.
          const next: RemoteItem = item ?? { id, kind: entry.store === "chats" ? "chat" : "activity", app: "word", rev: Date.now(), deleted: true };
          const size = JSON.stringify(next).length;
          if (items.length && chars + size > BATCH_CHARS) break;
          chars += size;
          items.push(next);
          sent.push(id);
        }
        if (!items.length) return;
        await authed("me/history/items", { method: "PUT", body: { items }, timeoutMs: 60_000 });
        const now = outbox(o);
        for (const id of sent) if (JSON.stringify(now[id]) === JSON.stringify(box[id])) delete now[id];
        write(outboxKey(o), now);
      }
    } catch (err) {
      if (err instanceof ApiError && err.code === "HISTORY_SYNC_OFF") set({ on: false });
      else set({ error: true });
    } finally {
      pushing = null;
    }
  })();
  return pushing;
}

/** Takes in what changed on other devices. */
export async function pullHistory(): Promise<void> {
  if (pulling) return pulling;
  const o = owner;
  if (!o || state.on !== true) return;
  pulling = (async () => {
    set({ busy: true });
    try {
      let cursor = read<number>(cursorKey(o), 0);
      for (let page = 0; page < 50; page++) {
        const res = await authed<{ items: RemoteItem[]; cursor: number; more: boolean; reset?: boolean }>(`me/history?since=${cursor}`);
        if (owner !== o) return;
        if (res.reset) {
          cursor = 0;
          continue;
        }
        // A change made here and not sent yet is newer than the server's: keep ours.
        const pending = outbox(o);
        await applyRemote(o, res.items.filter((i) => !pending[i.id]));
        cursor = res.cursor;
        write(cursorKey(o), cursor);
        if (!res.more) break;
      }
      set({ lastSync: Date.now(), error: false });
    } catch (err) {
      if (err instanceof ApiError && err.code === "HISTORY_SYNC_OFF") set({ on: false });
      else set({ error: true });
    } finally {
      set({ busy: false });
      pulling = null;
    }
  })();
  return pulling;
}

/** Sends and takes in now (the "sync" button, the pane coming back into view). */
export async function syncNow(): Promise<void> {
  await push();
  await pullHistory();
}

/** Turns sync on (everything on this device goes up) or off (the server's copy is deleted). */
export async function setHistorySync(on: boolean): Promise<void> {
  const o = owner;
  if (!o) return;
  set({ busy: true, error: false });
  try {
    await authed("me/history/settings", { method: "PUT", body: { sync: on } });
    if (on) {
      await seed(o);
      write(cursorKey(o), 0);
      set({ on: true });
      await syncNow();
    } else {
      write(outboxKey(o), {});
      write(cursorKey(o), 0);
      set({ on: false });
    }
  } catch {
    set({ error: true });
    throw new Error("history sync");
  } finally {
    set({ busy: false });
  }
}

// ---- Start and stop with the account --------------------------------------------------------

let offLocal: (() => void) | null = null;
let timer: ReturnType<typeof setInterval> | null = null;
const onVisible = () => {
  if (document.visibilityState === "visible") void syncNow();
};

function stop() {
  offLocal?.();
  offLocal = null;
  if (timer) clearInterval(timer);
  timer = null;
  if (pushTimer) clearTimeout(pushTimer);
  pushTimer = null;
  if (typeof document !== "undefined") document.removeEventListener("visibilitychange", onVisible);
  owner = null;
  set({ on: null, busy: false, lastSync: null, error: false });
}

async function start(userId: string) {
  stop();
  owner = userId;
  // Changes made while sync's state is not known yet still wait in the outbox.
  offLocal = onLocalChange((c) => {
    if (c.owner !== owner || state.on === false) return;
    const box = outbox(c.owner);
    box[c.id] = { store: c.store, t: Date.now(), ...(c.deleted ? { deleted: true } : {}) };
    write(outboxKey(c.owner), box);
    schedulePush();
  });
  if (typeof document !== "undefined") document.addEventListener("visibilitychange", onVisible);
  timer = setInterval(() => {
    if (typeof document === "undefined" || document.visibilityState === "visible") void syncNow();
  }, PULL_EVERY_MS);
  try {
    const res = await authed<{ sync: boolean }>("me/history/settings");
    if (owner !== userId) return;
    set({ on: res.sync });
    if (res.sync && !read<boolean>(seededKey(userId), false)) await seed(userId);
    if (res.sync) await syncNow();
    else write(outboxKey(userId), {});
  } catch {
    if (owner === userId) set({ error: true });
  }
}

/** Runs the sync for the signed-in account (mounted once, in the app). */
export function useHistorySyncEngine(userId: string | null, locale: string): void {
  lang = locale;
  useEffect(() => {
    if (!userId || !client.isConfigured) {
      stop();
      return;
    }
    void start(userId);
    return stop;
  }, [userId]);
}

export function useHistorySync(): SyncState {
  return useSyncExternalStore(
    (fn) => {
      subs.add(fn);
      return () => void subs.delete(fn);
    },
    () => state,
    () => state,
  );
}
