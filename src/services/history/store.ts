// The history: AI chat conversations and a log of what the other tools did (translations, writer
// results, formulas…). It is kept only on this device, in the add-in's IndexedDB (the server keeps
// no request or answer text, see the privacy policy), per signed-in account and per app.
// Without IndexedDB (tests, a locked-down browser) it lives in memory for the session.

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
  updatedAt: number;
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
    messages,
  };
  await backend.put("chats", record);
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
  });
  changed();
}

export async function deleteChats(ids: string[]): Promise<void> {
  await backend.remove("chats", ids);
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
  await backend.remove("activity", ids);
  changed();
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
