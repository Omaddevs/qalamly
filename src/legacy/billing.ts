// Subscriptions in the Office 2016/2019 pane, as the main app has them (src/modules/account/BillingPanel.tsx,
// src/hooks/usePlan.ts): each app (Word, Excel) has its own plan for a month, three months or a year; paying is a card transfer of
// the exact sum shown, then the receipt (photo or PDF) is sent, and the AI or the team turns it on.
// The header's plan button and its window (popovers.ts) read the same answer.

import type { Billing, PayCard, Payment, PeriodPlan, Product, ProductPlan, ProductQuota, Tier, TierPlan } from "../services/billing/billingApi";
import { periodOf, periodsOf } from "../services/billing/periods";
import { notePayments } from "../services/billing/paymentWatch";
import type { Ctx } from "./kit";

const METHOD_LABEL: Record<string, string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };
const POLL_MS = 60000;
/** While a receipt waits for the team: ask more often, so the approval shows soon. */
const PENDING_POLL_MS = 15000;

let billing: Billing | null = null;
let loading = false;
let failed = false;
let askedAt = 0;
let paying: Product | null = null;
let tierId = "basic";
let months = 1;
let method = "";
let file: { name: string; data: string } | null = null;
let note = "";
let sent: null | "checking" | "approved" | "waiting" = null;
let sending = false;
let payError = "";
let copied = "";

export function formatSom(n: number): string {
  return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
}
const formatCard = (s: string) => s.replace(/(\d{4})(?=\d)/g, "$1 ");

/** A date as the main app's toLocaleDateString writes it. */
export function dateText(iso: string, lang: string): string {
  const d = new Date(iso);
  if (isNaN(d.getTime())) return "";
  const p = (n: number) => (n < 10 ? "0" : "") + n;
  return lang === "en" ? d.getMonth() + 1 + "/" + d.getDate() + "/" + d.getFullYear()
    : lang === "ru" ? p(d.getDate()) + "." + p(d.getMonth() + 1) + "." + d.getFullYear()
    : p(d.getDate()) + "/" + p(d.getMonth() + 1) + "/" + d.getFullYear();
}

// ── the answer, for everyone who needs it ────────────────────────────────────

export interface Plan { billing: Billing; plan: ProductPlan | null; quota: ProductQuota | null; pro: boolean; pending: boolean }

/** The plan of the app the pane runs in; null until the server answered (or for a guest). */
export function currentPlan(c: Ctx): Plan | null {
  if (!billing || !c.signedIn()) return null;
  const quota = billing.usage.products[c.app()] || null;
  let pending = false;
  for (let i = 0; i < billing.payments.length; i++) {
    const p = billing.payments[i] as Payment;
    if (p.product === c.app() && p.status === "pending") pending = true;
  }
  return { billing, plan: planOf(c.app()), quota, pro: !!(quota && quota.subscription && quota.subscription.active), pending };
}

/** Ask the server again; the pane is drawn anew only when something changed. */
export function loadBilling(c: Ctx) {
  if (loading || !c.signedIn()) return;
  loading = true;
  askedAt = Date.now();
  c.api<Billing>("GET", "billing", undefined, (err, res) => {
    loading = false;
    if (!c.signedIn()) return;
    if (err || !res) {
      if (!failed && !billing) {
        failed = true;
        c.rerenderKeep();
      }
      return;
    }
    const was = JSON.stringify(billing);
    failed = false;
    billing = res;
    notePayments(res.payments);
    if (was !== JSON.stringify(res)) c.rerenderKeep();
  });
}

/** Called every 15 seconds: asks once a minute, and more often while a receipt waits. */
export function tickBilling(c: Ctx) {
  if (document.hidden) return;
  let waiting = false;
  if (billing) for (let i = 0; i < billing.payments.length; i++) if ((billing.payments[i] as Payment).status === "pending") waiting = true;
  if (Date.now() - askedAt >= (waiting ? PENDING_POLL_MS : POLL_MS) - 1000) loadBilling(c);
}

/** "Buy this plan" from the header's window: the account page opens straight on the payment. */
export function checkout(product: Product, tier?: Tier) {
  paying = product;
  tierId = tier || "";
  months = 1;
  sent = null;
  file = null;
  payError = "";
}
/** The team decided on a payment: the fresh state, not the "receipt sent" screen. */
export function closePay() {
  paying = null;
  sent = null;
}

function planOf(id: Product): ProductPlan | null {
  if (!billing) return null;
  for (let i = 0; i < billing.products.length; i++) if ((billing.products[i] as ProductPlan).id === id) return billing.products[i] as ProductPlan;
  return null;
}

export function appIcon(c: Ctx, id: Product, size: number, dark?: boolean): string {
  const color = id === "excel" ? (dark ? "#21a366" : "#107C41") : dark ? "#4b8bf5" : "#185ABD";
  return '<span class="ql-logo" style="color:' + color + '">' + (id === "excel" ? c.icon("MicrosoftExcelLogo", size, "fill") : c.icon("MicrosoftWordLogo", size, "fill")) + "</span>";
}
const spinner = (c: Ctx, size: number) => '<span class="au-spin ql-spin">' + c.icon("CircleNotch", size) + "</span>";
const statusIcon = (c: Ctx, s: string, size: number) => (s === "approved" ? c.icon("CheckCircle", size, "fill") : s === "rejected" ? c.icon("XCircle", size, "fill") : c.icon("Hourglass", size, "fill"));

// ── the account page's section ───────────────────────────────────────────────

export function billingView(c: Ctx): string {
  const head = (text: string, end: string) => '<header class="pf-sec-head"><span class="pf-sec-ic">' + c.icon("Crown", 18, true) + '</span><span class="pf-sec-txt"><h3>' + c.esc(c.t("bl.title")) + "</h3><p>" + c.esc(text) + "</p></span>" + end + "</header>";
  if (!billing) {
    if (!loading && !failed) loadBilling(c);
    return '<section class="pf-sec bl">' + head(c.t(failed ? "bl.err.load" : "bl.loading"), failed ? '<button type="button" class="tr-chip" id="ql-bretry">' + c.esc(c.t("bl.retry")) + "</button>" : spinner(c, 16)) + "</section>";
  }
  if (paying && planOf(paying)) return '<section class="pf-sec bl">' + payView(c, billing, planOf(paying) as ProductPlan) + "</section>";

  let h = '<section class="pf-sec bl">' + head(c.t("bl.sub"), "") + '<ul class="bl-products">';
  // The app the pane runs in comes first.
  const here = c.app();
  const products = billing.products.slice().sort((a, b) => Number(b.id === here) - Number(a.id === here));
  for (let i = 0; i < products.length; i++) h += productHtml(c, billing, products[i] as ProductPlan);
  h += '</ul><p class="bl-hint">' + c.esc(c.t("bl.unitHint")) + "</p>";
  if (billing.payments.length) {
    h += '<h4 class="bl-subhead">' + c.esc(c.t("bl.history")) + '</h4><ul class="bl-payments">';
    for (let i = 0; i < billing.payments.length && i < 5; i++) {
      const p = billing.payments[i] as Payment;
      const plan = planOf(p.product);
      h += '<li class="bl-payment ' + c.esc(p.status) + '">' + statusIcon(c, p.status, 15) + '<span class="bl-payment-txt"><b>' + c.esc((plan ? plan.label : p.product) + " " + c.t("bl.tier." + (p.tier || "basic")) + " \u00b7 " + formatSom(p.payAmount) + " " + c.t("bl.som")) + "</b>" +
        "<small>" + c.esc(dateText(p.createdAt, c.lang()) + " \u00b7 " + c.t("bl.st." + p.status) + (p.status === "rejected" && p.reason ? " \u2014 " + p.reason : "")) + "</small></span></li>";
    }
    h += "</ul>";
  }
  return h + "</section>";
}

function productHtml(c: Ctx, b: Billing, p: ProductPlan): string {
  const q = b.usage.products[p.id] as ProductQuota | undefined;
  const sub = q && q.subscription && q.subscription.active ? q.subscription : null;
  const cheapest = p.tiers[0];
  let pending = false;
  let bought = 0;
  for (let i = 0; i < b.payments.length; i++) {
    const x = b.payments[i] as Payment;
    if (x.product !== p.id) continue;
    if (x.status === "pending") pending = true;
    // The bar is measured against the last plan bought (the list is newest first).
    if (x.status === "approved" && !bought) bought = x.units;
  }
  if (!bought) bought = cheapest ? cheapest.monthlyUnits : 1;
  let h = '<li class="bl-prod' + (sub ? " on" : "") + '"><div class="bl-prod-top"><span class="bl-prod-ic">' + appIcon(c, p.id, 18) + '</span><span class="bl-prod-txt"><b>' + c.esc(p.label) + (p.id === c.app() ? "<em>" + c.esc(c.t("bl.here")) + "</em>" : "") + "</b>" +
    "<small>" + c.esc(sub ? c.t("bl.activeUntil", { date: dateText(sub.expiresAt, c.lang()) }) : c.t("bl.freeLine", { n: q ? q.free.remaining : 0, limit: q ? q.free.limit : p.freeWeekly })) + "</small></span>" +
    (sub ? '<span class="pf-pill on">' + c.icon("Crown", 12, "fill") + c.esc(c.t("bl.pro")) : '<span class="pf-pill">' + c.icon("Sparkle", 12, "fill") + c.esc(c.t("acc.planFree"))) + "</span></div>";
  if (sub) {
    h += '<div class="bl-units"><span>' + c.esc(c.t("bl.unitsLeft")) + "</span><b>" + sub.unitsLeft + '</b><i aria-hidden="true"><u style="width:' + Math.min(100, Math.round((sub.unitsLeft / Math.max(1, bought, sub.unitsLeft)) * 100)) + '%"></u></i></div>';
  }
  return h + '<div class="bl-prod-foot"><span class="bl-price">' + c.esc((cheapest ? c.t("bl.from", { price: formatSom(cheapest.price) }) : "") + " \u00b7 " + c.t("bl.tiersCount", { n: p.tiers.length })) + "</span>" +
    (pending ? '<span class="bl-wait">' + c.icon("Hourglass", 13, "fill") + c.esc(c.t("bl.st.pending")) + "</span>" : '<button type="button" class="bl-btn primary sm" data-bpay="' + p.id + '">' + c.esc(c.t(sub ? "bl.renew" : "bl.buy")) + "</button>") + "</div></li>";
}

function chosenTier(plan: ProductPlan): TierPlan {
  let tier = plan.tiers[0] as TierPlan;
  for (let i = 0; i < plan.tiers.length; i++) if ((plan.tiers[i] as TierPlan).id === tierId) tier = plan.tiers[i] as TierPlan;
  return tier;
}
function chosenCard(b: Billing): PayCard | null {
  for (let i = 0; i < b.cards.length; i++) if ((b.cards[i] as PayCard).id === method) return b.cards[i] as PayCard;
  return b.cards[0] || null;
}

function payView(c: Ctx, b: Billing, plan: ProductPlan): string {
  const tier = chosenTier(plan);
  const period = periodOf(tier, months);
  if (sent) {
    return '<div class="bl-pay"><div class="bl-done"><span class="bl-done-ic">' + (sent === "checking" ? spinner(c, 24) : sent === "approved" ? c.icon("CheckCircle", 24, "fill") : c.icon("Hourglass", 24, true)) + "</span>" +
      "<h4>" + c.esc(c.t(sent === "checking" ? "bl.checkingTitle" : sent === "approved" ? "bl.okTitle" : "bl.sentTitle")) + "</h4>" +
      "<p>" + c.esc(sent === "checking" ? c.t("bl.checkingText") : sent === "approved" ? c.t("bl.okText", { app: plan.label, units: formatSom(period.units) }) : c.t("bl.sentText", { app: plan.label })) + "</p>" +
      '<button type="button" class="bl-btn" data-bback="1">' + c.esc(c.t("bl.back")) + "</button></div></div>";
  }
  const q = b.usage.products[plan.id] as ProductQuota | undefined;
  const renewing = !!(q && q.subscription && q.subscription.active);
  let h = '<div class="bl-pay"><div class="bl-pay-head"><button type="button" class="bl-icon-btn" data-bback="1" aria-label="' + c.esc(c.t("bl.back")) + '">' + c.icon("ArrowLeft", 16, "bold") + "</button>" + appIcon(c, plan.id, 20) +
    '<span class="bl-pay-title"><b>' + c.esc(c.t(renewing ? "bl.renewTitle" : "bl.buyTitle", { app: plan.label })) + "</b><small>" + c.esc(c.t("bl.planLine", { tier: c.t("bl.tier." + tier.id), units: formatSom(period.units), days: period.days })) + "</small></span></div>" +
    (renewing ? '<p class="bl-hint">' + c.esc(c.t("bl.renewHint")) + "</p>" : "");
  const card = chosenCard(b);
  if (!card) return h + '<div class="tl-notice info" role="status">' + c.icon("CreditCard", 16, "bold") + "<span>" + c.esc(c.t("bl.noCards")) + "</span></div></div>";
  const stepHtml = (n: number, title: string, body: string) => '<div class="bl-step"><span class="bl-step-n">' + n + '</span><div class="bl-step-body"><b>' + c.esc(c.t(title)) + "</b>" + body + "</div></div>";
  const check = (key: string, size: number) => (copied === key ? c.icon("Check", size, "bold") : c.icon("Copy", size, "bold"));

  let tiers = "";
  const all = periodsOf(tier);
  if (all.length > 1) {
    tiers = '<div class="bl-methods" role="radiogroup" aria-label="' + c.esc(c.t("bl.period")) + '">';
    for (let i = 0; i < all.length; i++) {
      const x = all[i] as PeriodPlan;
      tiers += '<button type="button" role="radio" aria-checked="' + (x.months === months) + '" class="bl-method' + (x.months === months ? " on" : "") + '" data-bmonths="' + x.months + '">' + c.esc(c.t("bl.p" + x.months) + (x.save > 0 ? " \u2212" + x.save + "%" : "")) + "</button>";
    }
    tiers += "</div>";
  }
  tiers += '<div class="bl-tiers" role="radiogroup" aria-label="' + c.esc(c.t("bl.step0")) + '">';
  for (let i = 0; i < plan.tiers.length; i++) {
    const x = plan.tiers[i] as TierPlan;
    const at = periodOf(x, months);
    tiers += '<button type="button" role="radio" aria-checked="' + (x.id === tier.id) + '" class="bl-tier' + (x.id === tier.id ? " on" : "") + '" data-btier="' + x.id + '"><span class="bl-tier-txt"><b>' + c.esc(c.t("bl.tier." + x.id)) + "</b>" +
      "<small>" + c.esc(c.t("bl.units", { n: formatSom(at.units) }) + " \u00b7 " + c.t("bl.perUnit", { n: formatSom(at.price / Math.max(1, at.units)) })) + '</small></span><span class="bl-tier-price"><b>' + formatSom(at.price) + "</b> " + c.esc(c.t("bl.per" + at.months)) + "</span></button>";
  }
  h += stepHtml(1, "bl.step0", tiers + "</div>" + (period.months > 1 ? '<p class="bl-hint">' + c.esc(c.t("bl.atOnce", { units: formatSom(period.units), days: period.days })) + "</p>" : ""));

  let cards = "";
  if (b.cards.length > 1) {
    cards = '<div class="bl-methods" role="radiogroup" aria-label="' + c.esc(c.t("bl.card")) + '">';
    for (let i = 0; i < b.cards.length; i++) {
      const x = b.cards[i] as PayCard;
      cards += '<button type="button" role="radio" aria-checked="' + (x.id === card.id) + '" class="bl-method' + (x.id === card.id ? " on" : "") + '" data-bcard="' + x.id + '">' + c.esc(METHOD_LABEL[x.id] || x.id) + "</button>";
    }
    cards += "</div>";
  }
  const sum = period.price + b.tail;
  h += stepHtml(2, "bl.step1", cards + '<div class="bl-card"><span class="bl-card-brand">' + c.esc(METHOD_LABEL[card.id] || card.id) + '</span><button type="button" class="bl-card-num" data-bcopy="card|' + c.esc(card.number) + '" title="' + c.esc(c.t("acc.copy")) + '">' +
    c.esc(formatCard(card.number)) + check("card", 14) + "</button>" + (card.holder ? '<span class="bl-card-holder">' + c.esc(card.holder) + "</span>" : "") + "</div>" +
    '<div class="bl-sum"><span>' + c.esc(c.t("bl.sum")) + '</span><button type="button" data-bcopy="sum|' + sum + '" title="' + c.esc(c.t("acc.copy")) + '"><b>' + formatSom(sum) + "</b> " + c.esc(c.t("bl.som")) + check("sum", 13) + "</button></div>" +
    '<p class="bl-hint">' + c.esc(c.t("bl.sumHint", { tail: b.tail })) + "</p>");

  // The file field itself lies over the button, unseen, and takes the click.
  h += stepHtml(3, "bl.step2", '<label class="bl-file' + (file ? " has" : "") + '">' + c.icon("Paperclip", 16, "bold") + "<span>" + c.esc(file ? file.name : c.t("bl.choose")) + "</span>" + (file ? c.icon("CheckCircle", 16, "fill") : "") +
    '<input type="file" class="ql-over" id="ql-bfile" accept="image/*,application/pdf"></label><input class="bl-note" type="text" id="ql-bnote" maxlength="300" value="' + c.esc(note) + '" placeholder="' + c.esc(c.t("bl.notePh")) + '">');
  if (payError) h += '<div class="tl-notice error" role="alert">' + c.icon("XCircle", 16, "fill") + "<span>" + c.esc(payError) + "</span></div>";
  return h + '<button type="button" class="bl-btn primary" id="ql-bsend"' + (!file || sending ? " disabled" : "") + ">" + (sending ? spinner(c, 16) : "") + c.esc(c.t("bl.send")) + "</button></div>";
}

function pickFile(c: Ctx, input: HTMLInputElement) {
  payError = "";
  const f = input.files && input.files[0];
  if (!f || !billing) return;
  if (f.size > billing.receiptMaxMb * 1024 * 1024) {
    payError = c.t("bl.err.big", { mb: billing.receiptMaxMb });
    return c.rerender();
  }
  const reader = new FileReader();
  reader.onload = () => {
    const url = String(reader.result || "");
    const at = url.indexOf("base64,");
    file = at >= 0 ? { name: f.name, data: url.slice(at + 7) } : null;
    if (!file) payError = c.t("bl.err.send");
    c.rerender();
  };
  reader.onerror = () => {
    payError = c.t("bl.err.send");
    c.rerender();
  };
  reader.readAsDataURL(f);
}

/** The AI check usually answers within a minute: ask a few times whether it approved the receipt. */
function watch(c: Ctx, id: string, left: number) {
  if (sent !== "checking") return;
  if (left <= 0) {
    sent = "waiting";
    return c.rerenderKeep();
  }
  window.setTimeout(() => {
    c.api<Billing>("GET", "billing", undefined, (err, res) => {
      if (!err && res && sent === "checking") {
        for (let i = 0; i < res.payments.length; i++) {
          const p = res.payments[i] as Payment;
          if (p.id === id && p.status !== "pending") {
            billing = res;
            sent = p.status === "approved" ? "approved" : "waiting";
            c.rerenderKeep();
            notePayments(res.payments);
            return;
          }
        }
      }
      watch(c, id, left - 1);
    });
  }, 4000);
}

function send(c: Ctx) {
  const plan = paying ? planOf(paying) : null;
  const card = billing ? chosenCard(billing) : null;
  if (!plan || !card || !file || sending) return;
  const body: { product: string; tier: string; months: number; method: string; receipt: { data: string }; note?: string } = { product: plan.id, tier: chosenTier(plan).id, months: periodOf(chosenTier(plan), months).months, method: card.id, receipt: { data: file.data } };
  const words = note.replace(/^\s+|\s+$/g, "");
  if (words) body.note = words;
  sending = true;
  payError = "";
  c.rerender();
  c.api<{ payment?: Payment; checking?: boolean }>("POST", "billing/payments", body, (err, res) => {
    sending = false;
    if (err || !res || !res.payment) {
      payError = err && err.message ? err.message : c.t("bl.err.send");
      return c.rerender();
    }
    sent = res.checking ? "checking" : "waiting";
    file = null;
    note = "";
    c.rerender();
    loadBilling(c);
    if (res.checking) watch(c, res.payment.id, 15);
  });
}

export function bindBilling(c: Ctx) {
  c.on("ql-bretry", "click", () => {
    failed = false;
    loadBilling(c);
    c.rerender();
  });
  c.onEach("data-bpay", (id) => {
    checkout(id as Product);
    c.rerender();
  });
  c.onEach("data-bback", () => {
    closePay();
    loadBilling(c);
    c.rerender();
  });
  c.onEach("data-btier", (v) => {
    tierId = v;
    c.rerender();
  });
  c.onEach("data-bmonths", (v) => {
    months = Number(v);
    c.rerender();
  });
  c.onEach("data-bcard", (v) => {
    method = v;
    c.rerender();
  });
  c.onEach("data-bcopy", (v) => {
    const at = v.indexOf("|");
    const key = v.slice(0, at);
    if (!c.copyText(v.slice(at + 1))) return;
    copied = key;
    c.rerenderKeep();
    window.setTimeout(() => {
      if (copied !== key) return;
      copied = "";
      c.rerenderKeep();
    }, 1600);
  });
  c.on("ql-bnote", "input", () => {
    note = (document.getElementById("ql-bnote") as HTMLInputElement).value;
  });
  c.on("ql-bfile", "change", () => pickFile(c, document.getElementById("ql-bfile") as HTMLInputElement));
  c.on("ql-bsend", "click", () => send(c));
}

/** Signed out, or the account page left: start over next time. */
export function resetBilling(all: boolean) {
  closePay();
  file = null;
  payError = "";
  if (all) {
    billing = null;
    failed = false;
    note = "";
  }
}

export const BILLING_CSS = [
  // The bar's width comes as a CSS variable in the main app, which IE11 lacks.
  ".bl-units i::after{display:none}.bl-units i u{position:absolute;top:0;left:0;height:100%;border-radius:99px;background:linear-gradient(90deg,#8db310,#c6f432)}",
  ".bl-file{position:relative;overflow:hidden;box-sizing:border-box}.bl-file > svg{flex-shrink:0}.bl-note{box-sizing:border-box}",
  ".ql-over{position:absolute;left:0;top:0;width:100%;height:100%;margin:0;opacity:0;font-size:60px;cursor:pointer}",
  ".ql-logo{display:inline-block;line-height:0}",
  // Grid in the main app: words and number on a line, the bar under them.
  ".bl-units{display:flex;flex-wrap:wrap;align-items:baseline}.bl-units > *{flex:0 0 auto;margin:0}.bl-units > span{flex:1 1 0%}.bl-units > i{flex:0 0 100%;width:100%;margin-top:4px}",
  ".pf-sec > * + .bl-subhead{margin-top:14px}.bl-done > h4{margin-top:12px}.bl-done > h4 + p{margin-top:8px}",
].join("");
