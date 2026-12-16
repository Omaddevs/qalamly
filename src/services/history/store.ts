// The history: AI chat conversations and a log of what the other tools did (translations, writer
// results, formulas…). It is kept on this device, in the add-in's IndexedDB, per signed-in account
// and per app; when the user turns on sync (sync.ts) the server keeps a copy for the account's
// other devices. Without IndexedDB (tests, a locked-down browser) it lives in memory for the session.

import type { ChatMessage } from "../../modules/chat/types";

export type HistoryApp = "word" | "excel" | "web";

export interface ChatRecord {
  id: string;
  owner: string;
  app: HistoryApp;
  title: string;
  /** The user renamed it: the title no longer follows the first question. */
  renamed?: boolean;
  pinned?: boolean;
  createdAt: number;
  /** The last new message: the list's order. */
  updatedAt: number;
  /** The last change of any kind (also a rename or a pin): which copy wins when devices sync. */
  rev?: number;
  messages: ChatMessage[];
}

export type ActivityKind = "translate" | "writer" | "translit" | "scan" | "compare" | "formula" | "cellsTranslate";

export interface ActivityRecord {
  id: string;
  owner: string;
  app: HistoryApp;
  kind: ActivityKind;
  /** A short line saying what was done, e.g. "uz → en" or the writer's operation. */
  label: string;
  /** What went in (the text, the request), if any. */
  input?: string;
  /** What came out: the text to copy or put into the document again. */
  output: string;
  /** In Excel, a formula's explanation; elsewhere unused. */
  note?: string;
  /** The output only reports what was done in place (a whole document translated): nothing to reuse. */
  summary?: boolean;
  at: number;
}

type StoreName = "chats" | "activity";

/** Kept per account and app; the oldest (unpinned) go first. */
export const MAX_CHATS = 200;
export const MAX_ACTIVITY = 300;
/** One file's data above this is not kept (it would bloat the store); the message keeps its name. */
export const MAX_KEPT_FILE_CHARS = 4_000_000;
const MAX_ACTIVITY_CHARS = 60_000;

interface Backend {
  all<T>(store: StoreName): Promise<T[]>;
  put(store: StoreName, value: object): Promise<void>;
  remove(store: StoreName, ids: string[]): Promise<void>;
}

function memoryBackend(): Backend {
  const data: Record<StoreName, Map<string, object>> = { chats: new Map(), activity: new Map() };
  return {
    all: async <T,>(store: StoreName) => [...data[store].values()].map((v) => structuredClone(v) as T),
    put: async (store, value) => void data[store].set((value as { id: string }).id, structuredClone(value)),
    remove: async (store, ids) => ids.forEach((id) => data[store].delete(id)),
  };
}

const DB_NAME = "qalamly-history";

function idbBackend(idb: IDBFactory): Backend {
  let opening: Promise<IDBDatabase> | null = null;
  const open = () => (opening ??= new Promise<IDBDatabase>((resolve, reject) => {
    const req = idb.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains("chats")) db.createObjectStore("chats", { keyPath: "id" });
      if (!db.objectStoreNames.contains("activity")) db.createObjectStore("activity", { keyPath: "id" });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => {
      opening = null;
      reject(req.error ?? new Error("indexedDB"));
    };
  }));
  const run = async <T,>(store: StoreName, mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest | void): Promise<T> => {
    const db = await open();
    return new Promise<T>((resolve, reject) => {
      const tx = db.transaction(store, mode);
      const req = fn(tx.objectStore(store));
      tx.oncomplete = () => resolve((req ? req.result : undefined) as T);
      tx.onerror = () => reject(tx.error ?? new Error("indexedDB"));
      tx.onabort = () => reject(tx.error ?? new Error("indexedDB"));
    });
  };
  return {
    all: <T,>(store: StoreName) => run<T[]>(store, "readonly", (s) => s.getAll()),
    put: (store, value) => run<void>(store, "readwrite", (s) => void s.put(value)),
    remove: (store, ids) => run<void>(store, "readwrite", (s) => ids.forEach((id) => s.delete(id))),
  };
}

/** IndexedDB when it opens, else memory (and memory for good once it has failed). */
function autoBackend(): Backend {
  const memory = memoryBackend();
  const idb = typeof indexedDB === "undefined" ? null : idbBackend(indexedDB);
  let broken = !idb;
  const pick = async <T,>(fn: (b: Backend) => Promise<T>): Promise<T> => {
    if (!broken && idb) {
      try {
        return await fn(idb);
      } catch {
        broken = true;
      }
    }
    return fn(memory);
  };
  return {
    all: (store) => pick((b) => b.all(store)),
    put: (store, value) => pick((b) => b.put(store, value)),
    remove: (store, ids) => pick((b) => b.remove(store, ids)),
  };
}

let backend: Backend = autoBackend();
const listeners = new Set<() => void>();
const changed = () => listeners.forEach((fn) => fn());

/** A change made here (not one that came from the server), for sync.ts to send. */
export interface LocalChange { store: StoreName; id: string; owner: string; deleted?: boolean }
const localListeners = new Set<(c: LocalChange) => void>();
const local = (c: LocalChange) => localListeners.forEach((fn) => fn(c));
/** Chats that changed on another device (and came in here). */
const remoteListeners = new Set<(chatIds: Set<string>) => void>();
export function onRemoteChats(fn: (chatIds: Set<string>) => void): () => void {
  remoteListeners.add(fn);
  return () => void remoteListeners.delete(fn);
}
export function onLocalChange(fn: (c: LocalChange) => void): () => void {
  localListeners.add(fn);
  return () => void localListeners.delete(fn);
}

/** Tests: start from an empty in-memory store. */
export function resetHistoryForTests(): void {
  backend = memoryBackend();
  live.clear();
  current.clear();
}

/** Called after any change to the history. Returns the unsubscribe function. */
export function onHistoryChange(fn: () => void): () => void {
  listeners.add(fn);
  return () => void listeners.delete(fn);
}

let seq = 0;
export const newHistoryId = (prefix: string) => `${prefix}${Date.now().toString(36)}${(seq++).toString(36)}${Math.random().toString(36).slice(2, 6)}`;

// ---- Chats ----------------------------------------------------------------------------------

/** The chat's title: its first question, on one line. */
export function chatTitle(messages: readonly ChatMessage[], fallback: string): string {
  const first = messages.find((m) => m.role === "user");
  const text = (first?.text ?? "").replace(/\s+/g, " ").trim();
  const base = text || first?.attachments?.[0]?.name || fallback;
  return base.length > 80 ? `${base.slice(0, 79).trimEnd()}…` : base;
}

/**
 * What is kept of a conversation: no undo steps (the workbook may have changed by the time it is
 * opened again), no half-written answer, and no very large files (their names stay).
 */
export function storableMessages(messages: readonly ChatMessage[]): ChatMessage[] {
  return messages
    .filter((m) => m.role === "user" || m.text.trim() || m.actions?.length || m.excelActions?.length)
    .map((m) => {
      const { undo: _undo, ...rest } = m;
      void _undo;
      if (!rest.attachments?.length) return rest;
      const kept = rest.attachments.filter((a) => !("data" in a) || a.data.length <= MAX_KEPT_FILE_CHARS);
      const dropped = rest.attachments.filter((a) => !kept.includes(a)).map((a) => a.name);
      return {
        ...rest,
        attachments: kept.length ? kept : undefined,
        ...(dropped.length ? { droppedFiles: [...(rest.droppedFiles ?? []), ...dropped] } : {}),
      };
    });
}

export async function listChats(owner: string, app: HistoryApp): Promise<ChatRecord[]> {
  const all = await backend.all<ChatRecord>("chats");
  return all.filter((c) => c.owner === owner && c.app === app).sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function getChat(id: string): Promise<ChatRecord | null> {
  const all = await backend.all<ChatRecord>("chats");
  return all.find((c) => c.id === id) ?? null;
}

/** Save a conversation (new or updated); keeps its title, pin and creation time. */
export async function saveChat(input: { id: string; owner: string; app: HistoryApp; messages: readonly ChatMessage[]; fallbackTitle: string }): Promise<ChatRecord | null> {
  const messages = storableMessages(input.messages);
  if (!messages.length) return null;
  const all = await backend.all<ChatRecord>("chats");
  const prev = all.find((c) => c.id === input.id);
  const now = Date.now();
  const record: ChatRecord = {
    id: input.id,
    owner: input.owner,
    app: input.app,
    title: prev?.renamed ? prev.title : chatTitle(messages, input.fallbackTitle),
    ...(prev?.renamed ? { renamed: true } : {}),
    ...(prev?.pinned ? { pinned: true } : {}),
    createdAt: prev?.createdAt ?? now,
    updatedAt: now,
    rev: now,
    messages,
  };
  await backend.put("chats", record);
  local({ store: "chats", id: record.id, owner: record.owner });
  const mine = all.filter((c) => c.owner === input.owner && c.app === input.app && c.id !== input.id && !c.pinned)
    .sort((a, b) => b.updatedAt - a.updatedAt);
  const over = mine.slice(Math.max(0, MAX_CHATS - 1));
  if (over.length) await backend.remove("chats", over.map((c) => c.id));
  changed();
  return record;
}

export async function updateChat(id: string, patch: { title?: string; pinned?: boolean }): Promise<void> {
  const prev = await getChat(id);
  if (!prev) return;
  const title = patch.title?.replace(/\s+/g, " ").trim().slice(0, 120);
  await backend.put("chats", {
    ...prev,
    ...(title ? { title, renamed: true } : {}),
    ...(patch.pinned !== undefined ? { pinned: patch.pinned } : {}),
    rev: Math.max(Date.now(), (prev.rev ?? prev.updatedAt) + 1),
  });
  local({ store: "chats", id, owner: prev.owner });
  changed();
}

export async function deleteChats(ids: string[]): Promise<void> {
  const all = await backend.all<ChatRecord>("chats");
  await backend.remove("chats", ids);
  for (const c of all) if (ids.includes(c.id)) local({ store: "chats", id: c.id, owner: c.owner, deleted: true });
  for (const id of ids) live.delete(id);
  for (const [k, v] of current) if (ids.includes(v)) current.delete(k);
  changed();
}

// The conversation open in the chat, per account and app, so it is still there after a visit to
// another section, and the messages as they are on screen (with undo steps) for this session.
const current = new Map<string, string>();
const live = new Map<string, ChatMessage[]>();
const slot = (owner: string, app: HistoryApp) => `${owner}|${app}`;

export const currentChatId = (owner: string, app: HistoryApp): string | null => current.get(slot(owner, app)) ?? null;
export function setCurrentChat(owner: string, app: HistoryApp, id: string | null): void {
  if (id) current.set(slot(owner, app), id);
  else current.delete(slot(owner, app));
}
export const liveMessages = (id: string): ChatMessage[] | null => live.get(id) ?? null;
export const keepLive = (id: string, messages: ChatMessage[]): void => void live.set(id, messages);

// ---- Activity -------------------------------------------------------------------------------

const clip = (s: string | undefined) => (s && s.length > MAX_ACTIVITY_CHARS ? `${s.slice(0, MAX_ACTIVITY_CHARS)}…` : s);

export async function recordActivity(entry: Omit<ActivityRecord, "id" | "at">): Promise<void> {
  if (!entry.output.trim()) return;
  try {
    const record: ActivityRecord = {
      ...entry, id: newHistoryId("a"), at: Date.now(),
      output: clip(entry.output) as string,
      ...(entry.input ? { input: clip(entry.input) } : {}),
      ...(entry.note ? { note: clip(entry.note) } : {}),
    };
    await backend.put("activity", record);
    local({ store: "activity", id: record.id, owner: record.owner });
    const mine = (await listActivity(entry.owner, entry.app));
    const over = mine.slice(MAX_ACTIVITY);
    if (over.length) await backend.remove("activity", over.map((a) => a.id));
    changed();
  } catch {
    /* the history is a convenience: never break the tool over it */
  }
}

export async function listActivity(owner: string, app: HistoryApp): Promise<ActivityRecord[]> {
  const all = await backend.all<ActivityRecord>("activity");
  return all.filter((a) => a.owner === owner && a.app === app).sort((a, b) => b.at - a.at);
}

export async function deleteActivity(ids: string[]): Promise<void> {
  const all = await backend.all<ActivityRecord>("activity");
  await backend.remove("activity", ids);
  for (const a of all) if (ids.includes(a.id)) local({ store: "activity", id: a.id, owner: a.owner, deleted: true });
  changed();
}

// ---- Sync (sync.ts) -------------------------------------------------------------------------

/** One item as the server keeps it. */
export interface RemoteItem {
  id: string;
  kind: "chat" | "activity";
  app: HistoryApp;
  rev: number;
  deleted?: boolean;
  data?: Record<string, unknown>;
}

/** The server's copy is kept under this size (its own limit is a little higher). */
export const MAX_REMOTE_CHARS = 500_000;
/** A text file this long or shorter goes to the server with the chat; pictures and PDFs never do. */
const MAX_REMOTE_TEXT_FILE = 20_000;

/** A chat as it goes to the server: pictures and PDFs stay on this device (their names go). */
export function remoteChat(c: ChatRecord): RemoteItem {
  const strip = (m: ChatMessage, keepText: boolean): ChatMessage => {
    if (!m.attachments?.length) return m;
    const kept = m.attachments.filter((a) => keepText && a.kind === "text" && a.text.length <= MAX_REMOTE_TEXT_FILE);
    const gone = m.attachments.filter((a) => !kept.includes(a)).map((a) => a.name);
    return { ...m, attachments: kept.length ? kept : undefined, ...(gone.length ? { droppedFiles: [...(m.droppedFiles ?? []), ...gone] } : {}) };
  };
  let messages = c.messages.map((m) => strip(m, true));
  const size = (ms: ChatMessage[]) => JSON.stringify(ms).length;
  if (size(messages) > MAX_REMOTE_CHARS) messages = c.messages.map((m) => strip(m, false));
  // Still too long: the oldest turns go (this device keeps them).
  while (messages.length > 2 && size(messages) > MAX_REMOTE_CHARS) messages = messages.slice(2);
  const { owner: _owner, ...rest } = c;
  void _owner;
  return { id: c.id, kind: "chat", app: c.app, rev: c.rev ?? c.updatedAt, data: { ...rest, messages } };
}

export function remoteActivity(a: ActivityRecord): RemoteItem {
  const { owner: _owner, ...rest } = a;
  void _owner;
  return { id: a.id, kind: "activity", app: a.app, rev: a.at, data: rest as unknown as Record<string, unknown> };
}

/** This device's version of an item, to send: null when it was deleted here. */
export async function localItem(store: StoreName, id: string): Promise<RemoteItem | null> {
  if (store === "chats") {
    const c = await getChat(id);
    return c ? remoteChat(c) : null;
  }
  const a = (await backend.all<ActivityRecord>("activity")).find((x) => x.id === id);
  return a ? remoteActivity(a) : null;
}

/** Everything the account keeps on this device, for the first upload when sync is turned on. */
export async function allLocal(owner: string): Promise<{ store: StoreName; id: string }[]> {
  const chats = (await backend.all<ChatRecord>("chats")).filter((c) => c.owner === owner);
  const acts = (await backend.all<ActivityRecord>("activity")).filter((a) => a.owner === owner);
  return [...chats.map((c) => ({ store: "chats" as const, id: c.id })), ...acts.map((a) => ({ store: "activity" as const, id: a.id }))];
}

/**
 * Takes in a change from another device. An older copy than the one here is ignored; a chat keeps
 * this device's pictures and PDFs for the messages it already has (the server has only their names).
 */
export async function applyRemote(owner: string, items: readonly RemoteItem[]): Promise<number> {
  if (!items.length) return 0;
  const chats = new Map((await backend.all<ChatRecord>("chats")).map((c) => [c.id, c]));
  const acts = new Map((await backend.all<ActivityRecord>("activity")).map((a) => [a.id, a]));
  let n = 0;
  const chatIds = new Set<string>();
  for (const item of items) {
    if (item.kind === "chat") chatIds.add(item.id);
    if (item.kind === "chat") {
      const prev = chats.get(item.id);
      if (prev && prev.owner !== owner) continue;
      if (item.deleted) {
        if (!prev) continue;
        await backend.remove("chats", [item.id]);
        live.delete(item.id);
        n++;
        continue;
      }
      if (prev && (prev.rev ?? prev.updatedAt) >= item.rev) continue;
      const data = item.data as unknown as Omit<ChatRecord, "owner">;
      if (!Array.isArray(data?.messages)) continue;
      const files = new Map((prev?.messages ?? []).filter((m) => m.attachments?.length).map((m) => [m.id, m.attachments]));
      const messages = data.messages.map((m) => {
        const mine = files.get(m.id);
        if (!mine || !m.droppedFiles?.length) return m;
        const names = new Set(mine.map((a) => a.name));
        const dropped = m.droppedFiles.filter((d) => !names.has(d));
        return { ...m, attachments: mine, droppedFiles: dropped.length ? dropped : undefined };
      });
      await backend.put("chats", { ...data, id: item.id, app: item.app, owner, rev: item.rev, messages });
      live.delete(item.id);
      n++;
    } else {
      const prev = acts.get(item.id);
      if (prev && prev.owner !== owner) continue;
      if (item.deleted) {
        if (!prev) continue;
        await backend.remove("activity", [item.id]);
        n++;
        continue;
      }
      if (prev) continue;
      const data = item.data as unknown as Omit<ActivityRecord, "owner">;
      if (typeof data?.output !== "string") continue;
      await backend.put("activity", { ...data, id: item.id, app: item.app, owner });
      n++;
    }
  }
  if (n) {
    changed();
    remoteListeners.forEach((fn) => fn(chatIds));
  }
  return n;
}

// ---- Grouping -------------------------------------------------------------------------------

export type DayGroup = "pinned" | "today" | "yesterday" | "week" | "month" | "older";

/** Which heading an entry goes under, by its time relative to `now` (local days). */
export function dayGroup(at: number, now: number = Date.now()): Exclude<DayGroup, "pinned"> {
  const day = (t: number) => {
    const d = new Date(t);
    return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  };
  const days = Math.round((day(now) - day(at)) / 86_400_000);
  if (days <= 0) return "today";
  if (days === 1) return "yesterday";
  if (days < 7) return "week";
  if (days < 30) return "month";
  return "older";
}

/** Entries under their headings, in order; empty headings left out. */
export function groupByDay<T>(items: readonly T[], at: (item: T) => number, pinned: (item: T) => boolean = () => false, now = Date.now()): { group: DayGroup; items: T[] }[] {
  const order: DayGroup[] = ["pinned", "today", "yesterday", "week", "month", "older"];
  const map = new Map<DayGroup, T[]>();
  for (const item of items) {
    const g: DayGroup = pinned(item) ? "pinned" : dayGroup(at(item), now);
    map.set(g, [...(map.get(g) ?? []), item]);
  }
  return order.filter((g) => map.has(g)).map((group) => ({ group, items: map.get(group) as T[] }));
}

/** Does the entry contain every word of the query (case and Cyrillic/Latin case folded)? */
export function matchesQuery(query: string, ...texts: (string | undefined)[]): boolean {
  const words = query.toLocaleLowerCase().split(/\s+/).filter(Boolean);
  if (!words.length) return true;
  const hay = texts.filter(Boolean).join("\n").toLocaleLowerCase();
  return words.every((w) => hay.includes(w));
}

/** The text of a chat to search in: its title and every message. */
export const chatSearchText = (c: ChatRecord) => [c.title, ...c.messages.map((m) => m.text)].join("\n");
