// "Buy this plan" asked from outside the account page (the header's plan button): the billing
// panel opens straight on the payment for that app and plan. Kept until the panel takes it, so it
// also survives the sign-in a guest goes through first.

import type { Product, Tier } from "./billingApi";

export interface CheckoutIntent {
  product: Product;
  tier?: Tier;
}

const EVENT = "qalam:checkout";
let pending: CheckoutIntent | null = null;

export function requestCheckout(intent: CheckoutIntent): void {
  pending = intent;
  window.dispatchEvent(new Event(EVENT));
}

/** The intent waiting to be opened, cleared once taken. */
export function takeCheckout(): CheckoutIntent | null {
  const it = pending;
  pending = null;
  return it;
}

/** Calls back when a new intent arrives while the billing panel is already open. */
export function onCheckout(cb: () => void): () => void {
  window.addEventListener(EVENT, cb);
  return () => window.removeEventListener(EVENT, cb);
}
