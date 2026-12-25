// The header's two windows in the Office 2016/2019 pane, as the main app has them: the plan button's
// (src/components/PlanButton.tsx) and the server status pill's (src/components/StatusPill.tsx).

import type { Product, Tier, TierPlan } from "../services/billing/billingApi";
import { appIcon, checkout, currentPlan, dateText, formatSom, loadBilling } from "./billing";
import type { Ctx } from "./kit";
import { connectionTiles } from "./settings";

const APP_LABEL: Record<Product, string> = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };

let open: "" | "plan" | "status" = "";
let tier: Tier = "standard";

export function togglePopover(c: Ctx, which: "plan" | "status") {
  open = open === which ? "" : which;
  if (open === "plan") loadBilling(c);
  c.rerenderKeep();
}
export function popoverOpen(): string {
  return open;
}
export function closePopover() {
  open = "";
}

/** A click outside closes it, as does a second click on its button. */
export function closePopoverOutside(target: Element | null, rerender: () => void) {
  if (!open) return;
  let el: Element | null = target;
  while (el && el.nodeType === 1) {
    if (el.id === "ql-pop" || el.id === "ql-plan" || el.id === "ql-sync") return;
    if (!el.parentNode) return; // redrawn away by its own handler
    el = el.parentNode as Element;
  }
  open = "";
  rerender();
}

export function popoverHtml(c: Ctx): string {
  if (!open) return "";
  if (open === "status") {
    return '<div class="ql-pop sp-pop" id="ql-pop"><div class="sp-head"><span class="sp-head-ic">' + c.icon("ShieldCheck", 18, "fill") + '</span><span class="sp-head-text"><b>' + c.esc(c.t("header.status.details")) + "</b><small>" + c.esc(c.t("header.status.sub")) + "</small></span></div>" + connectionTiles(c) + "</div>";
  }
  return '<div class="ql-pop pl-pop" id="ql-pop">' + planHtml(c) + "</div>";
}

function planHtml(c: Ctx): string {
  const st = currentPlan(c);
  const signedIn = c.signedIn();
  const app = APP_LABEL[c.app()];
  const tiers: TierPlan[] = st && st.plan ? st.plan.tiers : [];
  const free = st && st.quota ? st.quota.free : null;
  const pro = !!st && st.pro;
  const sub = pro && st && st.quota ? st.quota.subscription : null;
  const left = free ? free.remaining : 0;
  const limit = free ? free.limit : 0;
  let chosen: TierPlan | undefined = tiers[0];
  let found = false;
  for (let i = 0; i < tiers.length; i++) if ((tiers[i] as TierPlan).id === tier) {
    chosen = tiers[i];
    found = true;
  }
  if (!found && tiers.length) chosen = tiers[Math.min(1, tiers.length - 1)];
  const base = tiers[0] ? tiers[0].price / Math.max(1, tiers[0].monthlyUnits) : 0;
  let maxUnits = 0;
  for (let i = 0; i < tiers.length; i++) maxUnits = Math.max(maxUnits, (tiers[i] as TierPlan).monthlyUnits);
  const badge = pro ? c.icon("Crown", 11, "fill") + "PRO" : c.icon("Sparkle", 11, "fill") + c.esc(c.t("pl.free").toUpperCase());

  let h = '<div class="pl-hero' + (pro ? " pro" : "") + '"><div class="pl-hero-glow" aria-hidden="true"></div><div class="pl-hero-top"><span class="pl-hero-app">' + appIcon(c, c.app(), 18, true) + '</span><span class="pl-hero-title"><b>' +
    c.esc(!signedIn ? c.t("pl.guestTitle") : c.t(pro ? "pl.proTitle" : "pl.freeTitle", { app })) + "</b><small>" + c.esc(sub ? c.t("pl.proSub", { date: dateText(sub.expiresAt, c.lang()) }) : c.t("pl.freeSub")) + "</small></span>" +
    '<span class="pl-badge' + (pro ? " pro" : "") + '">' + badge + "</span></div>";
  if (signedIn && (sub || free)) {
    h += '<div class="pl-meter"><div class="pl-meter-num"><b>' + (sub ? sub.unitsLeft : left) + "</b>" + (sub ? "" : "<span>/ " + limit + "</span>") + "<small>" + c.esc(c.t(sub ? "pl.left" : "pl.today")) + "</small></div>";
    if (!sub) {
      const r = st ? new Date(st.billing.usage.resetsAt) : null;
      const p = (n: number) => (n < 10 ? "0" : "") + n;
      h += '<div class="pl-bar" aria-hidden="true"><i style="width:' + (limit ? Math.round((left / limit) * 100) : 0) + '%"></i></div>' +
        (r && !isNaN(r.getTime()) ? '<span class="pl-meter-foot">' + c.esc(c.t("pl.resets", { time: p(r.getHours()) + ":" + p(r.getMinutes()) })) + "</span>" : "");
    }
    h += "</div>";
  }
  h += '</div><div class="pl-body">';
  if (st && st.pending) h += '<div class="pl-note">' + c.icon("Hourglass", 15, "fill") + "<span>" + c.esc(c.t("pl.pending")) + "</span></div>";
  else if (!pro && signedIn && free && left <= 0) h += '<div class="pl-note warn">' + c.icon("Lightning", 15, "fill") + "<span>" + c.esc(c.t("pl.empty")) + "</span></div>";

  const perk = (text: string) => "<li>" + c.icon("CheckCircle", 15, "fill") + c.esc(text) + "</li>";
  const arrow = '<span class="pl-go-arrow">' + c.icon("ArrowRight", 15, "bold") + "</span>";
  const shine = '<i class="pl-shine" aria-hidden="true"></i>';
  const crown = '<span class="pl-go-crown">' + c.icon("Crown", 17, "fill") + "</span>";
  if (!signedIn) {
    h += '<p class="pl-lead">' + c.esc(c.t("pl.guestText")) + '</p><ul class="pl-perks">' + perk(c.t("pl.perkUnits")) + perk(c.t("pl.perkDaily")) + perk(c.t("pl.perk2")) + perk(c.t("pl.perk3")) + "</ul>" +
      '<button type="button" class="pl-go" id="ql-pl-buy">' + c.icon("UserCircle", 17, "fill") + "<span>" + c.esc(c.t("pl.guestCta")) + "</span>" + arrow + shine + "</button>";
  } else if (pro) {
    h += '<ul class="pl-perks">' + perk(c.t("pl.perkDaily")) + perk(c.t("pl.perk2")) + perk(c.t("pl.perk3")) + '</ul><button type="button" class="pl-go soft" id="ql-pl-buy">' + c.icon("Crown", 16, "fill") + "<span>" + c.esc(c.t("pl.renew")) + "</span>" + arrow + "</button>";
  } else if (tiers.length && chosen) {
    h += '<span class="pl-label">' + c.esc(c.t("pl.pickTier")) + '</span><div class="pl-tiers" role="radiogroup" aria-label="' + c.esc(c.t("pl.pickTier")) + '">';
    for (let i = 0; i < tiers.length; i++) {
      const x = tiers[i] as TierPlan;
      const save = base > 0 ? Math.round((1 - x.price / Math.max(1, x.monthlyUnits) / base) * 100) : 0;
      const popular = i === Math.min(1, tiers.length - 1) && tiers.length > 1;
      h += '<button type="button" role="radio" aria-checked="' + (x.id === chosen.id) + '" class="pl-tier' + (x.id === chosen.id ? " on" : "") + (popular ? " hot" : "") + '" data-pltier="' + x.id + '">' + (popular ? '<em class="pl-tier-tag">' + c.esc(c.t("pl.popular")) + "</em>" : "") +
        '<span class="pl-tier-name">' + c.esc(c.t("bl.tier." + x.id)) + '</span><span class="pl-tier-price"><b>' + formatSom(x.price / 1000) + 'k</b></span><span class="pl-tier-units">' + c.esc(c.t("pl.unitsMonth", { n: formatSom(x.monthlyUnits) })) + "</span>" +
        (save > 0 ? '<span class="pl-tier-save">' + c.esc(c.t("pl.save", { n: save })) + "</span>" : "") + "</button>";
    }
    h += '</div><ul class="pl-perks">' + perk(c.t("pl.perk1", { n: formatSom(maxUnits) })) + perk(c.t("pl.perkDaily")) + perk(c.t("pl.perk2")) + '</ul><button type="button" class="pl-go" id="ql-pl-buy" data-tier="' + chosen.id + '">' + crown +
      "<span>" + c.esc(c.t("pl.buy", { tier: c.t("bl.tier." + chosen.id), price: formatSom(chosen.price) })) + "</span>" + arrow + shine + "</button>";
  } else h += '<button type="button" class="pl-go" id="ql-pl-buy">' + crown + "<span>" + c.esc(c.t("pl.ctaLong")) + "</span>" + arrow + shine + "</button>";
  if (signedIn) h += '<button type="button" class="pl-all" id="ql-pl-all">' + c.esc(c.t("pl.all")) + c.icon("ArrowRight", 12, "bold") + "</button>";
  return h + "</div>";
}

export function bindPopover(c: Ctx) {
  const pop = document.getElementById("ql-pop");
  if (!pop) return;
  // Under its button, inside the pane (Fluent's positioning: plan to the button's end, status to its start).
  const btn = document.getElementById(open === "plan" ? "ql-plan" : "ql-sync");
  if (btn) {
    const r = btn.getBoundingClientRect();
    const w = pop.offsetWidth;
    const room = document.documentElement.clientWidth;
    pop.style.top = Math.round(r.bottom + 8) + "px";
    pop.style.left = Math.max(0, Math.min(Math.round(open === "plan" ? r.right - w : r.left), room - w)) + "px";
    pop.style.maxHeight = Math.max(200, document.documentElement.clientHeight - Math.round(r.bottom) - 16) + "px";
  }
  c.onEach("data-pltier", (v) => {
    tier = v as Tier;
    c.rerenderKeep();
  });
  c.on("ql-pl-buy", "click", () => {
    const el = document.getElementById("ql-pl-buy");
    const id = el ? el.getAttribute("data-tier") : null;
    open = "";
    checkout(c.app(), (id || undefined) as Tier | undefined);
    c.openAccount();
  });
  c.on("ql-pl-all", "click", () => {
    open = "";
    c.openAccount();
  });
}

export const POPOVER_CSS = [
  ".ql-pop{position:fixed;z-index:800;box-sizing:border-box;overflow-x:hidden;overflow-y:auto;background:#fff}",
  ".ql-pop.pl-pop.pl-pop{width:330px;max-width:96%;overflow-y:auto}.ql-pop.sp-pop.sp-pop{width:320px;max-width:96%;overflow-y:auto}",
  ".ql-pop .st-conn > *{width:100%;margin-left:0;margin-right:0}",
].join("");
