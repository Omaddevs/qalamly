// Sign-in against the qalamly server. Same contract as the qalam-ai web app
// (POST /auth/login, /auth/register, /auth/refresh, /auth/logout, /auth/telegram/*),
// so one account works in both.
//
// Security: the short-lived access token lives only in memory (never localStorage);
// the long-lived refresh token is an httpOnly cookie the add-in cannot read.

import { clientApp, clientPlatform, deviceId, whenClientKnown } from "../api/app";
import { ApiClient, ApiError } from "../api/client";

export interface AuthUser {
  id: string;
  name: string | null;
  email: string | null;
  phone: string | null;
  plan?: string | null;
  planExpiresAt?: string | null;
  /** Each app's own subscription (Word, Excel), null if there never was one. */
  subscriptions?: Partial<Record<"word" | "excel" | "powerpoint", { active: boolean; expiresAt: string; unitsLeft: number } | null>>;
  isGuest?: boolean;
  avatarUrl?: string | null;
  linked?: { google: boolean; telegram: boolean; password: boolean };
}

interface SessionBody {
  accessToken: string;
  user: AuthUser;
}

export type AuthMode = "login" | "signup";

export interface TelegramRequest {
  id: string;
  botUrl: string;
  botUsername?: string;
  phone: string;
}
export type TelegramStatus = "pending" | "opened" | "verified" | "expired";

/** Google sign-in in the user's own browser (backend auth/browser.ts). The secret stays here. */
export interface BrowserRequest {
  id: string;
  secret: string;
  /** Shown here and on the browser page, so the person sees the page is their own. */
  code: string;
  url: string;
  expiresAt: string;
}
export type BrowserStatus =
  | { status: "pending" | "done" | "expired" }
  | { status: "failed"; error?: { code?: string; message?: string } };

export class DialogAuthError extends Error {
  constructor(public readonly code: string, public readonly serverMessage?: string) {
    super(`Google sign-in failed: ${code}`);
    this.name = "DialogAuthError";
  }
}

/** A device the account is signed in on, as the server describes it. */
export interface DeviceInfo {
  id: string;
  app: "word" | "excel" | "powerpoint" | null;
  /** Office platform: PC, Mac, OfficeOnline, iOS, Android. */
  platform: string | null;
  os: string | null;
  browser: string | null;
  signedInAt: string;
  lastUsedAt: string;
  current: boolean;
}

export interface SwapBudget {
  used: number;
  /** 0: no limit. */
  max: number;
  resetAt: string | null;
}

/** The server's answer when this device is past the account's limit: pick devices to remove. */
export interface DeviceLimit {
  ticket: string;
  app: "word" | "excel" | "powerpoint";
  limit: number;
  /** How many to remove to make room. */
  remove: number;
  devices: DeviceInfo[];
  swaps: SwapBudget;
  expiresAt: string;
  /** The server's explanation, in the interface language. */
  message?: string;
  /** A new sign-in waits, or this device's running session (a refresh). */
  kind: "signin" | "refresh";
}

export class DeviceLimitError extends Error {
  constructor(public readonly limit: DeviceLimit) {
    super("DEVICE_LIMIT");
    this.name = "DeviceLimitError";
  }
}

export type AuthEvent = { type: "limit"; limit: DeviceLimit } | { type: "removed"; message?: string };

function asDeviceLimit(data: unknown, kind: DeviceLimit["kind"], message?: string): DeviceLimit | null {
  const d = data as Partial<DeviceLimit> | undefined;
  if (!d || typeof d.ticket !== "string" || !Array.isArray(d.devices)) return null;
  return {
    ticket: d.ticket,
    app: d.app === "excel" ? "excel" : "word",
    limit: Number(d.limit) || 1,
    remove: Math.max(1, Number(d.remove) || 1),
    devices: d.devices.filter((x): x is DeviceInfo => !!x && typeof (x as DeviceInfo).id === "string"),
    swaps: { used: Number(d.swaps?.used) || 0, max: Number(d.swaps?.max) || 0, resetAt: d.swaps?.resetAt ?? null },
    expiresAt: typeof d.expiresAt === "string" ? d.expiresAt : new Date(Date.now() + 10 * 60_000).toISOString(),
    message,
    kind,
  };
}

let accessToken: string | null = null;

export const getAccessToken = () => accessToken;

export class AuthService {
  constructor(private readonly client: ApiClient = new ApiClient()) {}

  get configured(): boolean {
    return this.client.isConfigured;
  }

  private listeners = new Set<(e: AuthEvent) => void>();

  /** Device limit reached, or this device was removed from the account. Returns the unsubscribe. */
  onEvent(fn: (e: AuthEvent) => void): () => void {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  }

  private emit(e: AuthEvent) {
    for (const fn of this.listeners) fn(e);
  }

  private async session(path: string, body: unknown, lang: string, kind: DeviceLimit["kind"] = "signin"): Promise<AuthUser> {
    let res: SessionBody;
    try {
      res = await this.client.request<SessionBody>(path, { method: "POST", body, withCredentials: true, lang });
    } catch (err) {
      if (err instanceof ApiError && err.code === "DEVICE_LIMIT") {
        const limit = asDeviceLimit(err.data, kind, err.serverMessage);
        if (limit) {
          this.emit({ type: "limit", limit });
          throw new DeviceLimitError(limit);
        }
      }
      if (err instanceof ApiError && err.code === "DEVICE_REMOVED") {
        accessToken = null;
        this.emit({ type: "removed", message: err.serverMessage });
      }
      throw err;
    }
    if (!res || typeof res.accessToken !== "string" || !res.user) throw new Error("Invalid session response");
    accessToken = res.accessToken;
    return res.user;
  }

  /** After DEVICE_LIMIT: remove these devices and finish the sign-in (or refresh) that waited. */
  claimDevices(limit: DeviceLimit, remove: string[], lang: string): Promise<AuthUser> {
    return this.session("auth/devices/claim", { ticket: limit.ticket, remove }, lang, limit.kind);
  }

  private async authed<T>(path: string, lang: string, method: "GET" | "DELETE" = "GET"): Promise<T> {
    const send = () => this.client.request<T>(path, { method, accessToken: accessToken ?? undefined, lang });
    try {
      return await send();
    } catch (err) {
      if (!(err instanceof ApiError) || err.status !== 401) throw err;
      if (!(await this.restore(lang))) throw err;
      return send();
    }
  }

  /** The devices this account is signed in on, each app's device limit (null: none) and the swaps left. */
  devices(lang: string) {
    return this.authed<{ devices: DeviceInfo[]; limits: Partial<Record<"word" | "excel" | "powerpoint", number | null>>; swaps: SwapBudget }>("me/devices", lang);
  }

  /** Sign another device out of the account. */
  removeDevice(id: string, lang: string) {
    return this.authed<{ devices: DeviceInfo[] }>(`me/devices/${encodeURIComponent(id)}`, lang, "DELETE");
  }

  login(login: string, password: string, lang: string) {
    return this.session("auth/login", { login, password }, lang);
  }

  register(login: string, password: string, name: string, lang: string) {
    return this.session("auth/register", { login, password, ...(name ? { name } : {}) }, lang);
  }

  private restoring: Promise<AuthUser | null> | null = null;

  /**
   * The signed-in account from the refresh cookie, or null. Guests count as signed out.
   * Calls made while one is running share it: the server rotates the refresh token on every
   * use and treats a second use of the old one as theft, ending the session. Two parallel
   * refreshes (start-up under StrictMode, two AI requests whose token expired) would sign
   * the user out.
   */
  restore(lang: string): Promise<AuthUser | null> {
    if (!this.configured) return Promise.resolve(null);
    this.restoring ??= whenClientKnown()
      .then(() => this.session("auth/refresh", undefined, lang, "refresh"))
      .then((user) => (user.isGuest ? null : user))
      .catch(() => null)
      .finally(() => {
        this.restoring = null;
      });
    return this.restoring;
  }

  async logout(lang: string): Promise<void> {
    accessToken = null;
    if (!this.configured) return;
    await this.client.request("auth/logout", { method: "POST", withCredentials: true, lang }).catch(() => undefined);
  }

  telegramStart(phone: string, mode: AuthMode, lang: string) {
    return this.client.request<TelegramRequest>("auth/telegram/start", {
      method: "POST", body: { phone, mode }, withCredentials: true, lang,
    });
  }

  telegramStatus(id: string, signal: AbortSignal) {
    return this.client.request<{ status: TelegramStatus; code?: string }>(`auth/telegram/${encodeURIComponent(id)}`, {
      withCredentials: true, signal, timeoutMs: 10_000,
    });
  }

  telegramVerify(id: string, code: string, name: string, mode: AuthMode, lang: string) {
    return this.session(`auth/telegram/${encodeURIComponent(id)}/verify`, { code, mode, ...(name ? { name } : {}) }, lang);
  }

  browserStart(lang: string) {
    return this.client.request<BrowserRequest>("auth/browser/start", { method: "POST", body: { lang }, withCredentials: true, lang });
  }

  browserStatus(req: BrowserRequest, signal: AbortSignal) {
    return this.client.request<BrowserStatus>(`auth/browser/${encodeURIComponent(req.id)}/status`, {
      method: "POST", body: { secret: req.secret }, signal, timeoutMs: 10_000,
    });
  }

  /** Google has named the account in the browser: start the session here, in the pane. */
  browserFinish(req: BrowserRequest, lang: string) {
    return this.session(`auth/browser/${encodeURIComponent(req.id)}/finish`, { secret: req.secret }, lang);
  }

  /**
   * The Google dialog's final page sends `{ accessToken, user }` or `{ error: { code, message } }`
   * via Office's messageParent. Validate it like any other untrusted input before using it.
   */
  acceptDialogSession(message: string): AuthUser {
    let body: unknown;
    try {
      body = JSON.parse(message);
    } catch {
      throw new DialogAuthError("BAD_MESSAGE");
    }
    const b = body as Partial<SessionBody> & { error?: { code?: unknown; message?: unknown } };
    if (b.error) {
      const limit = b.error.code === "DEVICE_LIMIT"
        ? asDeviceLimit((b.error as { data?: unknown }).data, "signin", typeof b.error.message === "string" ? b.error.message : undefined) : null;
      if (limit) {
        this.emit({ type: "limit", limit });
        throw new DeviceLimitError(limit);
      }
      throw new DialogAuthError(
        typeof b.error.code === "string" ? b.error.code : "FAILED",
        typeof b.error.message === "string" ? b.error.message.slice(0, 300) : undefined,
      );
    }
    if (typeof b.accessToken !== "string" || !b.user || typeof b.user.id !== "string") throw new DialogAuthError("BAD_MESSAGE");
    accessToken = b.accessToken;
    return b.user;
  }

  /** Where the Google sign-in dialog starts. The server finishes it and reports back to the add-in. */
  googleUrl(mode: AuthMode, lang: string, baseUrl: string): string {
    const origin = typeof window !== "undefined" ? window.location.origin : "";
    // The dialog is a plain browser window: name this app and device in the query (no headers there).
    const device = `&app=${clientApp()}&device=${encodeURIComponent(deviceId())}&platform=${encodeURIComponent(clientPlatform() ?? "")}`;
    return `${baseUrl}/auth/google?mode=${mode}&lang=${encodeURIComponent(lang)}&client=office&origin=${encodeURIComponent(origin)}${device}`;
  }
}

export const authService = new AuthService();
