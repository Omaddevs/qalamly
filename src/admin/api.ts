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

export type Product = "word" | "excel" | "powerpoint";
export const PRODUCTS: Product[] = ["word", "excel", "powerpoint"];
export const PRODUCT_LABEL: Record<Product, string> = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };

/** The three monthly plans each app is sold at (backend/src/billing/products.ts). */
export type Tier = "basic" | "standard" | "pro";
export const TIERS: Tier[] = ["basic", "standard", "pro"];
export const TIER_LABEL: Record<Tier, string> = { basic: "Boshlangʻich", standard: "Standart", pro: "Pro" };

export interface Subscription {
  product: Product;
  active: boolean;
  startedAt: string;
  expiresAt: string;
  unitsLeft: number;
}

export interface TierPlan {
  price: number;
  monthlyUnits: number;
}

export interface ProductPlan {
  tiers: Record<Tier, TierPlan>;
  freeWeekly: number;
}

export type PayMethod = "humo" | "uzcard" | "visa";
export const PAY_METHODS: PayMethod[] = ["humo", "uzcard", "visa"];
export interface PayCard {
  number: string;
  holder: string;
  enabled: boolean;
}

export type PaymentStatus = "pending" | "approved" | "rejected";
export interface Payment {
  id: string;
  product: Product;
  tier: Tier;
  amount: number;
  payAmount: number;
  units: number;
  days: number;
  method: PayMethod;
  card: { number: string; holder: string };
  note: string | null;
  status: PaymentStatus;
  reason: string | null;
  createdAt: string;
  reviewedAt: string | null;
  /** Who approved it: an admin, or the AI check by itself. */
  decidedBy?: "admin" | "auto" | null;
}

/** The AI receipt check (backend/src/billing/check.ts). */
export type CheckFlag = { k: string; level: "ok" | "warn" | "bad"; text: string };
export type PaymentCheck =
  | { state: "off"; at: string }
  | { state: "error"; at: string; error: string }
  | {
    state: "done"; at: string; model: string; verdict: "exact" | "enough" | "short" | "unread"; paid: number | null; flags: CheckFlag[];
    read: { amount: number | null; recipientCard: string | null; recipientName: string | null; senderCard: string | null; senderName: string | null; paidAt: string | null; txId: string | null; app: string | null; confidence: number };
    auto?: { ok: boolean; why: string[] };
  };
export interface CheckSettings {
  ai: boolean;
  auto: boolean;
  autoMax: number;
  perUserDay: number;
  dayMax: number;
  model: string;
  /** The server has an AI key. */
  available: boolean;
}

export interface ListedPayment extends Payment {
  check: PaymentCheck | null;
  receiptMime: string;
  receiptSize: number;
  user: { id: string; name: string | null; email: string | null; phone: string | null; avatarUrl: string | null };
}
export interface PaymentList {
  total: number;
  page: number;
  limit: number;
  counts: Partial<Record<PaymentStatus, number>>;
  items: ListedPayment[];
}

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
  /** "pro" while any app's subscription runs. */
  plan: string;
  planExpiresAt: string | null;
  subscriptions: Record<Product, Subscription | null>;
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
  /** How and where the account was made; app and platform: the first the add-in ran in. */
  signup: {
    method: SignupMethod | null; ip: string | null; os: string | null; browser: string | null;
    app: Product | null; platform: string | null;
  };
  /** Where the add-in ran last. */
  env: {
    app: Product | null; platform: string | null; officeVersion: string | null;
    timezone: string | null; lang: string | null; country: string | null;
  };
}

export type SignupMethod = "google" | "telegram" | "password" | "admin";
export type Platform = "PC" | "Mac" | "OfficeOnline" | "iOS" | "Android";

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
  app: "" | Product;
  platform: "" | Platform;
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
  /** The app the session was started in, and its Office platform (older sessions: null). */
  app: Product | null;
  platform: string | null;
  /** The first characters of the add-in's device id. */
  device: string | null;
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
  quota: {
    day: string; used: number; limit: number; remaining: number; requests: number; resetsAt: string;
    products: Record<Product, { free: { used: number; limit: number; remaining: number; resetsAt: string }; subscription: Subscription | null; available: number }>;
  };
  plans: Record<Product, ProductPlan>;
  payments: Payment[];
  methods: string[];
  usage: UsageDay[];
  allTime: { requests: number; units: number; inputTokens: number; outputTokens: number; days: number; firstDay: string | null; lastDay: string | null };
  sessions: SessionInfo[];
  /** One device per paid app: the limits that apply, and the swaps of the last 30 days. */
  devices: {
    default: number;
    /** This account's own limit (null: the default; 0: none). */
    override: number | null;
    /** Per app; null where there is no subscription or no limit. */
    limits: Record<Product, number | null>;
    swaps: { used: number; max: number; resetAt: string | null };
    log: { at: string; app: Product; removed: string | null; added: string | null; ip: string | null }[];
  };
  /** AI use in each app, all time. */
  apps: { product: Product; requests: number; units: number; firstDay: string; lastDay: string }[];
  /** Saved history items on the server, by app and kind (chat, tool …). */
  history: { app: string; kind: string; n: number }[];
  historyOn: boolean;
  /** Linked to Telegram and a bot is set up: the panel can write to them. */
  canMessage: boolean;
  audit: AuditEntry[];
}

export interface Counted {
  key: string;
  n: number;
}

export interface UserStats {
  days: number;
  totals: { users: number; today: number; period: number; prevPeriod: number; active24: number; paid: number; blocked: number; idle: number };
  series: { day: string; signups: number }[];
  methods: Counted[];
  apps: Counted[];
  platforms: Counted[];
  os: Counted[];
  countries: Counted[];
  /** Signups by hour of the day, Tashkent time. */
  byHour: number[];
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
  money: { revenue: number; payments: number; prevRevenue: number; pending: number; subscribers: Partial<Record<Product, number>>;
    /** What the AI cost in söm, and what is left after it and the tax; freeBudget covers the last 30 days. */
    ai: { cost: number; subscription: number; free: number; perUnit: number; profit: number; freeBudget: { spent: number; limit: number } } };
  series: DayPoint[];
  methods: { google: number; telegram: number; password: number; email: number; phone: number };
  top: (MiniUser & { units: number; requests: number; tokens: number })[];
  recent: (MiniUser & { createdAt: string; linked: Linked })[];
}

/** Files downloaded from the landing, by device (backend/src/downloads). winRun: the Windows file at work. */
export interface Downloads {
  days: number;
  total: number; prevTotal: number; today: number; allTime: number; visitors: number;
  runs: number; runsAllTime: number;
  files: Record<"word" | "excel" | "win" | "winRemove" | "winRun", number>;
  devices: { device: string; total: number; visitors: number; files: Partial<Record<string, number>> }[];
  series: { day: string; value: number }[];
  /** From the download to an account: people a day; signedUp: accounts made. */
  funnel: { downloaded: number; onPhone: number; installed: number; opened: number; signedUp: number };
}

export interface Economics {
  usdRate: number;
  freeFloor: number;
  freeShare: number;
}

export type Periods = Record<Product, Record<Tier, { months: number; days: number; price: number; units: number; save: number }[]>>;

export interface Settings {
  plans: Record<Product, ProductPlan>;
  defaultPlans: Record<Product, ProductPlan>;
  /** What a month, three months and a year cost at the saved prices. */
  periods: Periods;
  periodDays: number;
  cards: Partial<Record<PayMethod, PayCard>>;
  check: CheckSettings;
  /** Devices per paid app (0: no limit) and device swaps allowed in 30 days (0: no limit). */
  devices: { limit: number; swaps: number };
  /** What keeps the AI from costing more than it earns (backend/src/settings.ts). */
  economics: Economics;
  /** The most one AI unit may cost, in söm: a dearer request takes more units. */
  unitCost: number;
  features: { ai: boolean; aiKeyRefused?: boolean; aiProblem?: "key" | "credit" | null; model: string; telegram: boolean; google: boolean; paymentsChat: boolean };
  server: { publicUrl: string; env: string };
  /** The bot, and the chat told about new payments and donations. */
  telegram: { bot: string | null; chat: { id: string; source: "panel" | "env" } | null };
  adminPasswordChangedAt: string | null;
}

export type DonationStatus = "pending" | "approved" | "rejected";
export interface ListedDonation {
  id: string;
  amount: number;
  method: PayMethod;
  name: string | null;
  message: string | null;
  public: boolean;
  status: DonationStatus;
  reason: string | null;
  reply: string | null;
  repliedAt: string | null;
  createdAt: string;
  reviewedAt: string | null;
  card: { number: string; holder: string };
  receiptMime: string;
  receiptSize: number;
  user: { id: string; name: string | null; email: string | null; phone: string | null; avatarUrl: string | null; telegram: boolean } | null;
}
export interface PeriodSum {
  n: number;
  som: number;
}
export interface DonationSettings {
  enabled: boolean;
  goal: number;
}
export interface DonationList {
  total: number;
  page: number;
  limit: number;
  counts: Record<DonationStatus, number>;
  amounts: Record<DonationStatus, number>;
  periods: Record<"day" | "prevDay" | "week" | "prevWeek" | "month" | "prevMonth", PeriodSum> & { days: { day: string; som: number; n: number }[] };
  settings: DonationSettings;
  items: ListedDonation[];
}

/* ───────── inbox: notifications and support ───────── */

export type NoteKind = "info" | "update" | "promo" | "warning";
export type Audience = "all" | "paid" | "free" | "user";

export interface SentNote {
  id: string;
  kind: NoteKind;
  title: string;
  body: string;
  link: { url: string; label: string | null } | null;
  createdAt: string;
  expiresAt: string | null;
  audience: Audience;
  app: Product | null;
  reads: number;
  reach: number;
  expired: boolean;
  user: { id: string; name: string | null; email: string | null; phone: string | null; avatarUrl: string | null } | null;
}

export interface NewNote {
  audience: Audience;
  userId?: string;
  app: "" | Product;
  kind: NoteKind;
  title: string;
  body: string;
  link: { url: string; label: string } | null;
  days: number | null;
  telegram: boolean;
}

export interface SupportThreadInfo {
  status: "open" | "closed";
  lastAuthor: "user" | "admin";
  lastText: string;
  unread: number;
  userUnread: number;
  userReadAt: string | null;
  createdAt: string;
  updatedAt: string;
}

export interface ListedThread extends SupportThreadInfo {
  messages: number;
  user: { id: string; name: string | null; email: string | null; phone: string | null; avatarUrl: string | null; app: string | null; platform: string | null };
}

export interface ThreadList {
  total: number;
  page: number;
  limit: number;
  counts: { open: number; closed: number; unread: number; all: number };
  items: ListedThread[];
}

export interface SupportMsg {
  id: number;
  author: "user" | "admin";
  body: string;
  createdAt: string;
  app?: string | null;
  platform?: string | null;
  version?: string | null;
  image: { mime: string; size: number; w: number | null; h: number | null } | null;
}

export interface SupportDetail {
  thread: SupportThreadInfo | null;
  messages: SupportMsg[];
  user: {
    id: string; name: string | null; email: string | null; phone: string | null; avatarUrl: string | null;
    plan: string; createdAt: string; lastSeenAt: string | null; blocked: boolean;
    app: string | null; platform: string | null; officeVersion: string | null; country: string | null; lang: string | null;
    telegram: boolean;
    subscriptions: Partial<Record<Product, { expiresAt: string; unitsLeft: number; active: boolean }>>;
  };
}

export interface Badges {
  support: number;
  payments: number;
  donations: number;
}

/* ───────── calls ───────── */

type One = Promise<{ user: AdminUser }>;

export const admin = {
  me: () => request<{ ok: true; issuedAt: number; expiresAt: number }>("GET", "/me"),
  login: (password: string) => request<{ ok: true }>("POST", "/login", { password }),
  logout: () => request<{ ok: true }>("POST", "/logout"),
  changePassword: (current: string, next: string) => request<{ ok: true }>("POST", "/password", { current, next }),

  overview: (days: number) => request<Overview>("GET", `/overview?days=${days}`),
  downloads: (days: number) => request<Downloads>("GET", `/downloads?days=${days}`),

  userStats: (days: number) => request<UserStats>("GET", `/users/stats?days=${days}`),
  users: (q: UserQuery) => request<UserList>("GET", `/users?${qs({ ...q })}`),
  exportUsers: async (q: Omit<UserQuery, "page" | "limit">) => (await call("GET", `/users.csv?${qs({ ...q })}`)).blob(),
  createUser: (body: { login: string; password?: string; name?: string; products: Product[]; tier?: Tier; months?: number }) => request<{ user: AdminUser }>("POST", "/users", body),
  user: (id: string) => request<UserDetail>("GET", `/users/${enc(id)}`),
  updateUser: (id: string, patch: { name?: string | null; email?: string | null; phone?: string | null; note?: string | null; dailyUnits?: number | null; deviceLimit?: number | null }): One =>
    request("PATCH", `/users/${enc(id)}`, patch),
  setSubscription: (id: string, body:
    | { action: "add"; product: Product; tier: Tier; months: number }
    | { action: "set"; product: Product; expiresAt: string; units: number }
    | { action: "end"; product: Product }): One => request("POST", `/users/${enc(id)}/subscription`, body),
  setPassword: (id: string, password: string, signOut: boolean): One => request("POST", `/users/${enc(id)}/password`, { password, signOut }),
  unlink: (id: string, method: "google" | "telegram" | "password"): One => request("POST", `/users/${enc(id)}/unlink`, { method }),
  block: (id: string, reason: string): One => request("POST", `/users/${enc(id)}/block`, { reason }),
  unblock: (id: string): One => request("DELETE", `/users/${enc(id)}/block`),
  logoutUser: (id: string) => request<{ ok: true }>("POST", `/users/${enc(id)}/logout`),
  endSession: (id: string, family: string) => request<{ ok: true }>("DELETE", `/users/${enc(id)}/sessions/${enc(family)}`),
  resetSwaps: (id: string) => request<{ swaps: UserDetail["devices"]["swaps"] }>("DELETE", `/users/${enc(id)}/device-swaps`),
  message: (id: string, text: string) => request<{ ok: true }>("POST", `/users/${enc(id)}/message`, { text }),
  resetUsage: (id: string) => request<{ quota: UserDetail["quota"] }>("POST", `/users/${enc(id)}/reset-usage`),
  deleteUser: (id: string) => request<{ ok: true }>("DELETE", `/users/${enc(id)}`, { confirm: id }),

  audit: (page: number, action = "") => request<{ total: number; page: number; limit: number; items: AuditEntry[] }>("GET", `/audit?${qs({ page, action, limit: 50 })}`),

  settings: () => request<Settings>("GET", "/settings"),
  saveEconomics: (e: Economics) => request<{ economics: Economics }>("PUT", "/settings/economics", e),
  saveDevices: (rules: Settings["devices"]) => request<{ devices: Settings["devices"] }>("PUT", "/settings/devices", rules),
  savePlans: (plans: Record<Product, ProductPlan>) => request<{ plans: Settings["plans"]; periods: Periods }>("PUT", "/settings/plans", plans),
  savePaymentsChat: (chatId: string | null) => request<{ chat: Settings["telegram"]["chat"] }>("PUT", "/settings/telegram", { chatId }),
  testPaymentsChat: () => request<{ ok: true }>("POST", "/settings/telegram/test"),
  saveCards: (cards: Partial<Record<PayMethod, PayCard>>) => request<{ cards: Settings["cards"] }>("PUT", "/settings/cards", cards),

  payments: (q: { status: PaymentStatus | "all"; page: number; user?: string }) => request<PaymentList>("GET", `/payments?${qs({ ...q })}`),
  receipt: async (id: string) => (await call("GET", `/payments/${enc(id)}/receipt`)).blob(),
  approvePayment: (id: string, force = false) => request<{ payment: Payment }>("POST", `/payments/${enc(id)}/approve`, force ? { force } : {}),
  rejectPayment: (id: string, reason: string) => request<{ payment: Payment }>("POST", `/payments/${enc(id)}/reject`, { reason }),
  revokePayment: (id: string, reason: string) => request<{ payment: Payment }>("POST", `/payments/${enc(id)}/revoke`, { reason }),
  recheckPayment: (id: string) => request<{ payment: (Payment & { check: PaymentCheck }) | null }>("POST", `/payments/${enc(id)}/recheck`),
  saveCheck: (patch: Partial<Omit<CheckSettings, "model" | "available">>) => request<{ check: CheckSettings }>("PUT", "/settings/check", patch),

  donations: (q: { status: DonationStatus | "all"; page: number }) => request<DonationList>("GET", `/donations?${qs({ ...q })}`),
  donationReceipt: async (id: string) => (await call("GET", `/donations/${enc(id)}/receipt`)).blob(),
  approveDonation: (id: string, amount?: number) => request<{ donation: ListedDonation }>("POST", `/donations/${enc(id)}/approve`, amount ? { amount } : {}),
  rejectDonation: (id: string, reason: string) => request<{ donation: ListedDonation }>("POST", `/donations/${enc(id)}/reject`, { reason }),
  setDonationPublic: (id: string, isPublic: boolean) => request<{ donation: ListedDonation }>("POST", `/donations/${enc(id)}/public`, { public: isPublic }),
  replyDonation: (id: string, text: string) => request<{ donation: ListedDonation }>("POST", `/donations/${enc(id)}/reply`, { text }),
  saveDonationSettings: (patch: Partial<DonationSettings>) => request<{ settings: DonationSettings }>("PUT", "/donation-settings", patch),

  badges: () => request<Badges>("GET", "/badges"),
  notes: (page: number) => request<{ total: number; page: number; limit: number; items: SentNote[] }>("GET", `/notifications?${qs({ page })}`),
  noteAudience: (audience: Audience, app: "" | Product, userId?: string) =>
    request<{ count: number }>("GET", `/notifications/audience?${qs({ audience, app, userId })}`),
  sendNote: (body: NewNote) => request<{ notification: { id: string; reach: number; telegram: boolean } }>("POST", "/notifications", body),
  deleteNote: (id: string) => request<{ ok: true }>("DELETE", `/notifications/${enc(id)}`),
  threads: (q: { status: "open" | "closed" | "unread" | "all"; q: string; page: number }) => request<ThreadList>("GET", `/support?${qs({ ...q })}`),
  thread: (userId: string, after = 0) => request<SupportDetail>("GET", `/support/${enc(userId)}${after ? `?after=${after}` : ""}`),
  reply: (userId: string, text: string, telegram: boolean, image?: { data: string; w: number; h: number }) =>
    request<{ message: SupportMsg; thread: SupportThreadInfo; telegram: boolean }>("POST", `/support/${enc(userId)}`, { text, telegram, ...(image ? { image } : {}) }),
  supportImage: async (id: number) => (await call("GET", `/support/images/${id}`)).blob(),
  setThreadStatus: (userId: string, status: "open" | "closed") => request<{ thread: SupportThreadInfo }>("POST", `/support/${enc(userId)}/status`, { status }),
};
