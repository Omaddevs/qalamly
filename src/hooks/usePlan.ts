import { useCallback, useEffect, useRef, useState } from "react";
import { useAuth } from "./useAuth";
import { useI18n } from "../i18n";
import { clientApp } from "../services/api/app";
import { getBilling, type Billing, type Product, type ProductPlan, type ProductQuota } from "../services/billing/billingApi";
import { notePayments } from "../services/billing/paymentWatch";

export interface PlanState {
  /** The app the pane runs in: its plan is the one shown. */
  product: Product;
  signedIn: boolean;
  /** Null until the first answer (or for a guest). */
  billing: Billing | null;
  plan: ProductPlan | null;
  quota: ProductQuota | null;
  /** The month is paid for. */
  pro: boolean;
  /** A receipt is waiting for the team. */
  pending: boolean;
  refresh: () => void;
}

const POLL_MS = 60_000;
/** While a receipt waits for the team: ask more often, so the approval shows soon. */
const PENDING_POLL_MS = 15_000;

/**
 * The plan of the app the pane runs in, for the header: free or paid, what is left today.
 * Re-read when `tick` changes (the open view), when the pane comes back into view and once a minute.
 */
export function usePlan(tick?: unknown): PlanState {
  const { user } = useAuth();
  const { locale } = useI18n();
  const [billing, setBilling] = useState<Billing | null>(null);
  const busy = useRef(false);
  const userId = user?.id ?? null;

  const refresh = useCallback(() => {
    if (!userId || busy.current) return;
    busy.current = true;
    getBilling(locale)
      .then((b) => {
        setBilling(b);
        notePayments(b.payments);
      })
      .catch(() => { /* keep the last answer: the header just shows less */ })
      .finally(() => { busy.current = false; });
  }, [userId, locale]);

  useEffect(() => {
    if (!userId) {
      setBilling(null);
      return;
    }
    refresh();
  }, [userId, refresh, tick]);

  const waiting = !!billing?.payments.some((p) => p.status === "pending");
  useEffect(() => {
    if (!userId) return;
    const onVisible = () => { if (document.visibilityState === "visible") refresh(); };
    const id = window.setInterval(onVisible, waiting ? PENDING_POLL_MS : POLL_MS);
    document.addEventListener("visibilitychange", onVisible);
    window.addEventListener("focus", onVisible);
    return () => {
      window.clearInterval(id);
      document.removeEventListener("visibilitychange", onVisible);
      window.removeEventListener("focus", onVisible);
    };
  }, [userId, refresh, waiting]);

  const product = clientApp();
  const plan = billing?.products.find((p) => p.id === product) ?? null;
  const quota = billing?.usage.products[product] ?? null;
  return {
    product,
    signedIn: !!userId,
    billing,
    plan,
    quota,
    pro: !!quota?.subscription?.active,
    pending: !!billing?.payments.some((p) => p.product === product && p.status === "pending"),
    refresh,
  };
}
