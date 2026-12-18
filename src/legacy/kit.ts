// What the lite pane's sections (writer.ts, spell.ts, billing.ts) get from main.ts: one object, so
// they need no import of main.ts (the build's require() has no cycles). Types only: nothing here
// is compiled into the pane.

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
  errorText(err: ApiErr): string;
  /** A streamed AI call (Server-Sent Events): onText gets the text so far, done the last event's data. */
  stream(path: string, body: unknown, onText: (text: string) => void, done: (err: ApiErr | null, data?: Record<string, unknown>, text?: string) => void): void;
  /** Go to a section of the pane. */
  goTab(tab: string): void;
  /** Continue a chat from the history. */
  openChat(id: string, createdAt: number, messages: Array<{ role: "user" | "assistant"; text: string }>): void;
  /** A picture from the server (with the account's token) as an object URL; null when it fails. */
  blobUrl(path: string, done: (url: string | null) => void): void;
  /** Read the AI units left again (after a call that spent some). */
  loadUnits(): void;
  rerender(): void;
  /** Redraw after a background change: what the user typed, and the box they type in, stay. */
  rerenderKeep(): void;
  openAccount(): void;
  isBusy(): boolean;
  setBusy(b: boolean): void;

  esc(s: string): string;
  icon(name: string, size: number, duo?: boolean): string;
  /** The page's soft header card; the words are keys for t(). */
  hero(icon: string, eyebrow: string, title: string, em: string, sub: string, end?: string): string;
  /** A card asking to sign in, for a section that needs the account. */
  needLogin(): string;
  status(id: string, text: string, kind?: "err" | "ok"): void;
  copyText(s: string): boolean;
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
