// Sign-in against the qalamly server. Same contract as the qalam-ai web app
// (POST /auth/login, /auth/register, /auth/refresh, /auth/logout, /auth/telegram/*),
// so one account works in both.
//
// Security: the short-lived access token lives only in memory (never localStorage);
// the long-lived refresh token is an httpOnly cookie the add-in cannot read.

import { ApiClient } from "../api/client";

export interface AuthUser {
  id: string;
  name: string | null;
  email: string | null;
  phone: string | null;
  plan?: string | null;
  planExpiresAt?: string | null;
  /** Each app's own subscription (Word, Excel), null if there never was one. */
  subscriptions?: Partial<Record<"word" | "excel", { active: boolean; expiresAt: string; unitsLeft: number } | null>>;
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

export class DialogAuthError extends Error {
  constructor(public readonly code: string, public readonly serverMessage?: string) {
    super(`Google sign-in failed: ${code}`);
    this.name = "DialogAuthError";
  }
}

let accessToken: string | null = null;

export const getAccessToken = () => accessToken;

export class AuthService {
  constructor(private readonly client: ApiClient = new ApiClient()) {}

  get configured(): boolean {
    return this.client.isConfigured;
  }

  private async session(path: string, body: unknown, lang: string): Promise<AuthUser> {
    const res = await this.client.request<SessionBody>(path, { method: "POST", body, withCredentials: true, lang });
    if (!res || typeof res.accessToken !== "string" || !res.user) throw new Error("Invalid session response");
    accessToken = res.accessToken;
    return res.user;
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
    this.restoring ??= this.session("auth/refresh", undefined, lang)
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
    return `${baseUrl}/auth/google?mode=${mode}&lang=${encodeURIComponent(lang)}&client=office&origin=${encodeURIComponent(origin)}`;
  }
}

export const authService = new AuthService();
