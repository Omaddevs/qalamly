// The inbox (backend/src/inbox/): notifications from the team, and the support conversation.

import { ApiClient, ApiError } from "../api/client";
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

export interface SupportMessage {
  id: number;
  author: "user" | "admin";
  body: string;
  createdAt: string;
}

export interface InboxState {
  notifications: Note[];
  unread: number;
  support: SupportThread;
}

export const SUPPORT_MAX = 2000;

const client = new ApiClient();

/** A request with the access token; an expired one is refreshed once and the request retried. */
async function authed<T>(path: string, lang: string, init: { method?: "GET" | "POST"; body?: unknown } = {}): Promise<T> {
  const send = () => client.request<T>(path, { ...init, accessToken: getAccessToken() ?? undefined, lang, timeoutMs: 20_000 });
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

export const sendSupport = (lang: string, text: string) =>
  authed<{ message: SupportMessage; thread: SupportThread }>("me/support", lang, { method: "POST", body: { text } });

export const readSupport = (lang: string) => authed<{ thread: SupportThread }>("me/support/read", lang, { method: "POST" });
