// What the lite pane's sections (writer.ts, spell.ts, billing.ts) get from main.ts: one object, so
// they need no import of main.ts (the build's require() has no cycles). Types only: nothing here
// is compiled into the pane.

import type { AuthUser } from "../services/auth/authService";
import type { BackendFeatures } from "../services/api/health";

export interface ApiErr { status: number; code?: string; message?: string; data?: Record<string, unknown> }
export type Done<T> = (err: ApiErr | null, body?: T) => void;
export type Cells = Array<Array<string | number | boolean | null>>;

export interface Ctx {
  /** Text in the pane's language: the lite pane's own words, else the main app's (src/i18n). */
  t(key: string, vars?: Record<string, string | number>): string;
  lang(): "uz" | "ru" | "en";
  app(): "word" | "excel";
  signedIn(): boolean;
  /** An authenticated call to the server. */
  api<T>(method: string, path: string, body: unknown, done: Done<T>): void;
  /** A call that needs no account (but carries the refresh cookie). */
  publicApi<T>(method: string, path: string, body: unknown, done: Done<T>): void;
  errorText(err: ApiErr): string;
  /** A streamed AI call (Server-Sent Events): onText gets the text so far, done the last event's data. */
  stream(path: string, body: unknown, onText: (text: string) => void, done: (err: ApiErr | null, data?: Record<string, unknown>, text?: string) => void): void;
  /** Go to a section of the pane. */
  goTab(tab: string): void;
  /** Continue a chat from the history. */
  openChat(id: string, createdAt: number, messages: Array<{ role: "user" | "assistant"; text: string; droppedFiles?: string[] }>): void;
  /** A picture from the server (with the account's token) as an object URL; null when it fails. */
  blobUrl(path: string, done: (url: string | null) => void): void;
  /** Read the AI units left again (after a call that spent some). */
  loadUnits(): void;
  rerender(): void;
  /** Redraw after a background change: what the user typed, and the box they type in, stay. */
  rerenderKeep(): void;
  /** Redraw only the header (a number on the bell changed). */
  refreshHeader(): void;
  openAccount(): void;
  openInbox(tab: "notes" | "support"): void;

  /** The signed-in person; null for a guest. */
  user(): AuthUser | null;
  /** Read the account again (its plan changes when a payment is approved). */
  refreshUser(): void;
  /** The saved session is still being checked, on start. */
  restoring(): boolean;
  /** Sign in (or up, or finish one that waited): the answer is a session. */
  sessionCall(path: string, body: unknown, done: (err: ApiErr | null) => void): void;
  /** The Google window's answer: a session, or what went wrong. */
  acceptSession(message: string, done: (err: ApiErr | null) => void): void;
  googleUrl(mode: "login" | "signup"): string;
  signOut(done: () => void): void;
  /** The server: reachable, not, or being asked; what it has on (null until known). */
  online(): "ok" | "busy" | "off";
  features(): BackendFeatures | null;
  recheck(): void;
  setLang(l: "uz" | "ru" | "en"): void;
  /** Open a page in the user's browser. */
  openLink(url: string): void;
  isBusy(): boolean;
  setBusy(b: boolean): void;

  esc(s: string): string;
  /** A Phosphor icon: true or "duo" duotone, "bold" or "fill" those weights. */
  icon(name: string, size: number, weight?: boolean | "duo" | "bold" | "fill"): string;
  /** The mascot nib; light: for a dark card. */
  nib(height: number, light?: boolean): string;
  /** The donation heart. */
  heart(size: number): string;
  /** The page's soft header card; the words are keys for t(). */
  hero(icon: string, eyebrow: string, title: string, em: string, sub: string, end?: string): string;
  status(id: string, text: string, kind?: "err" | "ok"): void;
  copyText(s: string): boolean;
  /** Markdown copied with its formatting. */
  copyRich(md: string): boolean;
  on(id: string, ev: string, fn: (e: Event) => void): void;
  /** Click handlers for every element with the attribute: fn gets its value. */
  onEach(attr: string, fn: (value: string, el: HTMLElement) => void): void;

  /** Office's Common API: the selection as text, or the selected cells. */
  readText(done: (err: string | null, text?: string) => void): void;
  readCells(done: (err: string | null, cells?: Cells) => void): void;
  /** Replace the selection: plain text, or HTML (Word keeps headings, lists, bold). */
  writeText(text: string, done: (err: string | null) => void): void;
  writeHtml(html: string, done: (err: string | null) => void): void;
  /** Word's own API (WordApi 1.1: Office 2016 and later). */
  hasWordApi(): boolean;
  /** Excel's own API (ExcelApi 1.1: Office 2016 and later). */
  hasExcelApi(): boolean;
}
