// The inbox (backend/src/inbox/): notifications from the team, and the support conversation.

import { ApiClient, ApiError } from "../api/client";
import { getApiConfig } from "../api/config";
import { authService, getAccessToken } from "../auth/authService";

export type NoteKind = "info" | "update" | "promo" | "warning";

export interface Note {
  id: string;
  kind: NoteKind;
  title: string;
  body: string;
  link: { url: string; label: string | null } | null;
  createdAt: string;
  expiresAt: string | null;
  read: boolean;
}

export interface SupportThread {
  status: "open" | "closed";
  /** The team's messages the user has not seen. */
  unread: number;
  /** The team read the user's messages up to this time. */
  teamReadAt: string | null;
  updatedAt: string | null;
  lastAuthor: "user" | "admin" | null;
}

export interface SupportImage {
  mime: string;
  size: number;
  w: number | null;
  h: number | null;
}

export interface SupportMessage {
  id: number;
  author: "user" | "admin";
  body: string;
  createdAt: string;
  image: SupportImage | null;
}

export interface InboxState {
  notifications: Note[];
  unread: number;
  support: SupportThread;
}

export const SUPPORT_MAX = 2000;

const client = new ApiClient();

/** A request with the access token; an expired one is refreshed once and the request retried. */
export async function authed<T>(path: string, lang: string, init: { method?: "GET" | "POST" | "DELETE"; body?: unknown; timeoutMs?: number } = {}): Promise<T> {
  const send = () => client.request<T>(path, { timeoutMs: 20_000, ...init, accessToken: getAccessToken() ?? undefined, lang });
  try {
    return await send();
  } catch (err) {
    if (!(err instanceof ApiError && err.status === 401)) throw err;
    if (!(await authService.restore(lang))) throw err;
    return send();
  }
}

export const getInbox = (lang: string) => authed<InboxState>("me/inbox", lang);

export const markNotesRead = (lang: string, ids: string[] | "all") =>
  authed<{ marked: number }>("me/notifications/read", lang, { method: "POST", body: ids === "all" ? { all: true } : { ids } });

export const getSupport = (lang: string, after = 0) =>
  authed<{ messages: SupportMessage[]; thread: SupportThread }>(`me/support${after ? `?after=${after}` : ""}`, lang);

export const sendSupport = (lang: string, text: string, image?: { data: string; w: number; h: number }) =>
  authed<{ message: SupportMessage; thread: SupportThread }>("me/support", lang, {
    method: "POST", body: image ? { text, image } : { text }, timeoutMs: image ? 90_000 : 20_000,
  });

const images = new Map<number, Promise<string>>();

/** A message's picture as an object URL (kept for the session: a picture never changes). */
export function supportImageUrl(id: number): Promise<string> {
  let p = images.get(id);
  if (!p) {
    p = (async () => {
      const cfg = getApiConfig();
      if (!cfg.ok) throw new ApiError("not_configured", "Backend is not configured.");
      const get = () => fetch(`${cfg.baseUrl}/me/support/images/${id}`, { headers: { Authorization: `Bearer ${getAccessToken() ?? ""}` } });
      let res = await get();
      if (res.status === 401 && (await authService.restore("uz"))) res = await get();
      if (!res.ok) throw new ApiError("http", `Image failed (${res.status}).`, res.status);
      return URL.createObjectURL(await res.blob());
    })();
    p.catch(() => images.delete(id));
    images.set(id, p);
  }
  return p;
}

/** The picture of a message this device just sent: shown from memory, not downloaded again. */
export function rememberImage(id: number, url: string): void {
  images.set(id, Promise.resolve(url));
}

export const readSupport = (lang: string) => authed<{ thread: SupportThread }>("me/support/read", lang, { method: "POST" });
