// Donations («Qoʻllab-quvvatlash», backend/src/billing/donations.ts): a gift to the project by card
// transfer with a receipt. The info is public; sending one and seeing your own needs an account.

import { ApiClient, ApiError } from "../api/client";
import { authService, getAccessToken } from "../auth/authService";
import type { PayCard } from "./billingApi";

export interface WallItem {
  id: string;
  name: string | null;
  message: string | null;
  amount: number;
  at: string;
}

export interface DonateInfo {
  enabled: boolean;
  methods: PayCard[];
  presets: number[];
  min: number;
  max: number;
  receiptMaxMb: number;
  goal: { amount: number; raised: number; supporters: number; since: string };
  /** Approved gifts of all time. */
  supporters: number;
  wall: WallItem[];
}

export type DonationStatus = "pending" | "approved" | "rejected";

export interface Donation {
  id: string;
  amount: number;
  method: string;
  name: string | null;
  message: string | null;
  public: boolean;
  status: DonationStatus;
  reason: string | null;
  /** The team's thank-you note. */
  reply: string | null;
  repliedAt: string | null;
  createdAt: string;
  reviewedAt: string | null;
}

const client = new ApiClient();

async function authed<T>(path: string, lang: string, init: { method?: "GET" | "POST"; body?: unknown; timeoutMs?: number } = {}): Promise<T> {
  const send = () => client.request<T>(path, { ...init, accessToken: getAccessToken() ?? undefined, lang });
  try {
    return await send();
  } catch (err) {
    if (!(err instanceof ApiError && err.status === 401)) throw err;
    if (!(await authService.restore(lang))) throw err;
    return send();
  }
}

export const getDonateInfo = (lang: string) => client.request<DonateInfo>("donations", { lang });

export const getMyDonations = (lang: string) => authed<{ donations: Donation[] }>("donations/mine", lang).then((r) => r.donations);

export function sendDonation(
  req: { amount: number; method: PayCard["id"]; name: string; message: string; isPublic: boolean; receipt: string },
  lang: string,
): Promise<{ donation: Donation }> {
  return authed("donations", lang, {
    method: "POST",
    body: {
      amount: req.amount,
      method: req.method,
      ...(req.name.trim() ? { name: req.name.trim() } : {}),
      ...(req.message.trim() ? { message: req.message.trim() } : {}),
      public: req.isPublic,
      receipt: { data: req.receipt },
    },
    timeoutMs: 60_000,
  });
}
