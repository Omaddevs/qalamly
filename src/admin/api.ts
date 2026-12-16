// Admin API client. The session is an httpOnly cookie on the API's /admin path: no tokens in JS.

import { getApiConfig } from "../services/api/config";

const cfg = getApiConfig();
const BASE = cfg.ok ? `${cfg.baseUrl}/admin` : "";

export class AdminError extends Error {
  constructor(public readonly status: number, public readonly code: string, message: string) {
    super(message);
  }
}

const signedOut = new Set<() => void>();
/** Called when the server says the admin session is over. */
export function onSignedOut(fn: () => void): () => void {
  signedOut.add(fn);
  return () => signedOut.delete(fn);
}

async function call(method: string, path: string, json?: unknown): Promise<Response> {
  if (!BASE) throw new AdminError(0, "NO_API", "VITE_API_BASE_URL sozlanmagan: panel serverni topa olmaydi.");
  let res: Response;
  try {
    res = await fetch(`${BASE}${path}`, {
      method,
      credentials: "include",
      headers: { "X-Lang": "uz", ...(json !== undefined ? { "Content-Type": "application/json" } : {}) },
      body: json !== undefined ? JSON.stringify(json) : undefined,
    });
  } catch {
    throw new AdminError(0, "OFFLINE", "Server bilan bogʻlanib boʻlmadi. Internetni tekshiring.");
  }
  if (!res.ok) {
    const body = (await res.json().catch(() => null)) as { error?: { code?: string; message?: string } } | null;
    if (res.status === 401 && path !== "/login") signedOut.forEach((fn) => fn());
    throw new AdminError(res.status, body?.error?.code ?? "HTTP", body?.error?.message ?? `Xatolik (${res.status})`);
  }
  return res;
}

async function request<T>(method: string, path: string, json?: unknown): Promise<T> {
  return (await call(method, path, json)).json() as Promise<T>;
}

const qs = (params: Record<string, string | number | undefined>) =>
  new URLSearchParams(Object.entries(params).filter(([, v]) => v !== "" && v != null).map(([k, v]) => [k, String(v)])).toString();
const enc = encodeURIComponent;

/* ───────── shapes ───────── */

export interface Linked {
  google: boolean;
  telegram: boolean;
  password: boolean;
}

export interface AdminUser {
  id: string;
  name: string | null;
  email: string | null;
  phone: string | null;
  avatarUrl: string | null;
  plan: string;
  storedPlan: string;
  planExpiresAt: string | null;
  linked: Linked;
  telegramId: string | null;
  blocked: boolean;
  blockedAt: string | null;
  blockedReason: string | null;
  dailyUnits: number | null;
  note: string | null;
  createdAt: string;
  updatedAt: string;
  lastSeenAt: string | null;
}

export interface ListedUser extends AdminUser {
  unitsToday: number;
  units30: number;
  requests30: number;
}

export type UserFilter = "all" | "paid" | "free" | "blocked" | "active" | "new" | "custom" | "idle";
export type UserSort = "created" | "seen" | "usage" | "name" | "expires";
export type Method = "" | "google" | "telegram" | "password";

export interface UserList {
  total: number;
  page: number;
  limit: number;
  counts: Record<"all" | "paid" | "free" | "blocked" | "active" | "new" | "custom", number>;
  items: ListedUser[];
}

export interface UserQuery {
  q: string;
  filter: UserFilter;
  method: Method;
  sort: UserSort;
  page: number;
  limit: number;
}

export interface UsageDay {
  day: string;
  requests: number;
  units: number;
  inputTokens: number;
  outputTokens: number;
}

export interface SessionInfo {
  family: string;
  userAgent: string | null;
  ip: string | null;
  lastUsedAt: string;
  expiresAt: string;
  startedAt: string;
}

export interface AuditEntry {
  id: number;
  at: string;
  action: string;
  detail: Record<string, unknown> | null;
  ip: string | null;
  userId?: string | null;
  userName?: string | null;
  userEmail?: string | null;
  userPhone?: string | null;
}

export interface UserDetail {
  user: AdminUser;
  quota: { day: string; used: number; limit: number; remaining: number; requests: number; resetsAt: string };
  planLimit: number;
  methods: string[];
  usage: UsageDay[];
  allTime: { requests: number; units: number; inputTokens: number; outputTokens: number; days: number; firstDay: string | null; lastDay: string | null };
  sessions: SessionInfo[];
  audit: AuditEntry[];
}

export interface DayPoint {
  day: string;
  signups: number;
  active: number;
  requests: number;
  units: number;
  tokens: number;
}

export interface MiniUser {
  id: string;
  name: string | null;
  email: string | null;
  phone: string | null;
  avatarUrl: string | null;
  plan: string;
}

export interface Overview {
  days: number;
  totals: { users: number; today: number; period: number; prevPeriod: number; paid: number; blocked: number; active24h: number; active7d: number; active30d: number };
  ai: {
    requests: number; units: number; inputTokens: number; outputTokens: number; users: number;
    prevRequests: number; prevUnits: number; today: { requests: number; units: number; users: number };
  };
  series: DayPoint[];
  methods: { google: number; telegram: number; password: number; email: number; phone: number };
  top: (MiniUser & { units: number; requests: number; tokens: number })[];
  recent: (MiniUser & { createdAt: string; linked: Linked })[];
}

export interface Settings {
  limits: { free: number; pro: number };
  envLimits: { free: number; pro: number };
  features: { ai: boolean; model: string; telegram: boolean; google: boolean };
  server: { publicUrl: string; env: string };
  adminPasswordChangedAt: string | null;
}

/* ───────── calls ───────── */

type One = Promise<{ user: AdminUser }>;

export const admin = {
  me: () => request<{ ok: true; issuedAt: number; expiresAt: number }>("GET", "/me"),
  login: (password: string) => request<{ ok: true }>("POST", "/login", { password }),
  logout: () => request<{ ok: true }>("POST", "/logout"),
  changePassword: (current: string, next: string) => request<{ ok: true }>("POST", "/password", { current, next }),

  overview: (days: number) => request<Overview>("GET", `/overview?days=${days}`),

  users: (q: UserQuery) => request<UserList>("GET", `/users?${qs({ ...q })}`),
  exportUsers: async (q: Omit<UserQuery, "page" | "limit">) => (await call("GET", `/users.csv?${qs({ ...q })}`)).blob(),
  createUser: (body: { login: string; password?: string; name?: string; plan: "free" | "pro"; days?: number }) => request<{ user: AdminUser }>("POST", "/users", body),
  user: (id: string) => request<UserDetail>("GET", `/users/${enc(id)}`),
  updateUser: (id: string, patch: { name?: string | null; email?: string | null; phone?: string | null; note?: string | null; dailyUnits?: number | null }): One =>
    request("PATCH", `/users/${enc(id)}`, patch),
  setPlan: (id: string, body: { plan: "free" | "pro"; days?: number; expiresAt?: string | null }): One => request("POST", `/users/${enc(id)}/plan`, body),
  setPassword: (id: string, password: string, signOut: boolean): One => request("POST", `/users/${enc(id)}/password`, { password, signOut }),
  unlink: (id: string, method: "google" | "telegram" | "password"): One => request("POST", `/users/${enc(id)}/unlink`, { method }),
  block: (id: string, reason: string): One => request("POST", `/users/${enc(id)}/block`, { reason }),
  unblock: (id: string): One => request("DELETE", `/users/${enc(id)}/block`),
  logoutUser: (id: string) => request<{ ok: true }>("POST", `/users/${enc(id)}/logout`),
  endSession: (id: string, family: string) => request<{ ok: true }>("DELETE", `/users/${enc(id)}/sessions/${enc(family)}`),
  resetUsage: (id: string) => request<{ quota: UserDetail["quota"] }>("POST", `/users/${enc(id)}/reset-usage`),
  deleteUser: (id: string) => request<{ ok: true }>("DELETE", `/users/${enc(id)}`, { confirm: id }),

  audit: (page: number, action = "") => request<{ total: number; page: number; limit: number; items: AuditEntry[] }>("GET", `/audit?${qs({ page, action, limit: 50 })}`),

  settings: () => request<Settings>("GET", "/settings"),
  saveLimits: (limits: { free: number; pro: number }) => request<{ limits: Settings["limits"] }>("PUT", "/settings/limits", limits),
};
