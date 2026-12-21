// How long one payment covers: a month, three months or a year (backend/src/billing/products.ts
// decides the prices). Shared by the main app and the Office 2016 pane.

import type { PeriodPlan, TierPlan } from "./billingApi";

/** A plan's periods, shortest first; a server that sells only months answers without them. */
export function periodsOf(tier: TierPlan): PeriodPlan[] {
  return tier.periods && tier.periods.length ? tier.periods
    : [{ months: 1, days: 30, price: tier.price, units: tier.monthlyUnits, save: 0 }];
}

export function periodOf(tier: TierPlan, months: number): PeriodPlan {
  const all = periodsOf(tier);
  for (let i = 0; i < all.length; i++) if ((all[i] as PeriodPlan).months === months) return all[i] as PeriodPlan;
  return all[0] as PeriodPlan;
}
