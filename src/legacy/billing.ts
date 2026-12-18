// Subscriptions in the lite pane's account page, like the main app's BillingPanel: each app (Word,
// Excel) has its own monthly plan; paying is a card transfer of the exact sum shown, then the
// receipt (photo or PDF) is sent, and the AI or the team turns the month on.

import type { Ctx } from "./kit";

type Product = "word" | "excel";
interface Tier { id: string; price: number; monthlyUnits: number }
interface Plan { id: Product; label: string; periodDays: number; freeDaily: number; tiers: Tier[] }
interface Card { id: string; number: string; holder: string }
interface Sub { active: boolean; expiresAt: string; unitsLeft: number }
interface Payment { id: string; product: Product; tier: string | null; payAmount: number; status: "pending" | "approved" | "rejected"; reason: string | null; createdAt: string }
interface Billing {
  products: Plan[];
  cards: Card[];
  tail: number;
  receiptMaxMb: number;
  usage: { products: Record<string, { free: { remaining: number; limit: number }; subscription: Sub | null }> };
  payments: Payment[];
}

const METHOD: Record<string, string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };

let billing: Billing | null = null;
let loading = false;
let failed = false;
let paying: Product | null = null;
let tierId = "basic";
let method = "";
let file: { name: string; data: string } | null = null;
let note = "";
let sent: null | "checking" | "approved" | "waiting" = null;
let sending = false;
let payError = "";

export function formatSom(n: number): string {
  return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
}
const formatCard = (s: string) => s.replace(/\D/g, "").replace(/(\d{4})(?=\d)/g, "$1 ");
function day(iso: string, lang: string): string {
  const d = new Date(iso);
  if (isNaN(d.getTime())) return iso.slice(0, 10);
  const p = (n: number) => (n < 10 ? "0" : "") + n;
  return lang === "en" ? d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) : p(d.getDate()) + "." + p(d.getMonth() + 1) + "." + d.getFullYear();
}

export function loadBilling(c: Ctx) {
  if (loading) return;
  loading = true;
  c.api<Billing>("GET", "billing", undefined, (err, res) => {
    loading = false;
    failed = !!err || !res;
    if (res && !err) billing = res;
    c.rerender();
  });
}

function planOf(id: Product): Plan | null {
  if (!billing) return null;
  for (let i = 0; i < billing.products.length; i++) if ((billing.products[i] as Plan).id === id) return billing.products[i] as Plan;
  return null;
}

export function billingView(c: Ctx): string {
  if (!billing) {
    if (!loading && !failed) loadBilling(c);
    return '<div class="ql-card"><h2 class="ql-h">' + c.esc(c.t("bl.title")) + "</h2>" +
      (failed ? '<p class="ql-status err">' + c.esc(c.t("bl.err.load")) + '</p><button class="ql-btn sec" id="ql-bretry" type="button">' + c.esc(c.t("bl.retry")) + "</button>"
        : '<p class="ql-status">' + c.esc(c.t("bl.loading")) + "</p>") + "</div>";
  }
  if (paying) return payView(c);
  let h = '<div class="ql-card"><h2 class="ql-h">' + c.esc(c.t("bl.title")) + '</h2><p class="ql-sub" style="margin:0 2px 8px">' + c.esc(c.t("bl.sub")) + "</p>";
  for (let i = 0; i < billing.products.length; i++) {
    const p = billing.products[i] as Plan;
    const u = billing.usage.products[p.id];
    const sub = u ? u.subscription : null;
    const cheapest = p.tiers.length ? (p.tiers[0] as Tier).price : 0;
    h += '<div class="ql-plan' + (p.id === c.app() ? " here" : "") + '"><div class="ql-plan-top">' +
      c.icon(p.id === "excel" ? "MicrosoftExcelLogo" : "MicrosoftWordLogo", 20) + "<b>" + c.esc(p.label) + "</b>" +
      (p.id === c.app() ? '<span class="ql-small"> · ' + c.esc(c.t("bl.here")) + "</span>" : "") + "</div>";
    if (sub && sub.active) {
      h += '<p class="ql-plan-st on">' + c.icon("Crown", 14) + " " + c.esc(c.t("bl.activeUntil", { date: day(sub.expiresAt, c.lang()) })) + "</p>" +
        '<p class="ql-small">' + c.esc(c.t("bl.unitsLeft")) + ": <b>" + sub.unitsLeft + "</b></p>";
    } else if (u) {
      h += '<p class="ql-plan-st">' + c.esc(c.t("bl.freeLine", { n: u.free.remaining, limit: u.free.limit })) + "</p>" +
        '<p class="ql-small">' + c.esc(c.t("bl.from", { price: formatSom(cheapest) })) + " · " + c.esc(c.t("bl.tiersCount", { n: p.tiers.length })) + "</p>";
    }
    h += '<button class="ql-btn' + (sub && sub.active ? " sec" : "") + '" type="button" data-bpay="' + p.id + '">' + c.icon("Crown", 15) + c.esc(c.t(sub && sub.active ? "bl.renew" : "bl.buy")) + "</button></div>";
  }
  h += '<p class="ql-small">' + c.esc(c.t("bl.unitHint")) + "</p>";
  if (billing.payments.length) {
    h += '<span class="ql-cap" style="margin-top:12px">' + c.esc(c.t("bl.history")) + '</span><ul class="ql-pays">';
    for (let i = 0; i < billing.payments.length && i < 10; i++) {
      const p = billing.payments[i] as Payment;
      const plan = planOf(p.product);
      h += '<li class="' + p.status + '">' + c.icon(p.status === "approved" ? "CheckCircle" : p.status === "rejected" ? "XCircle" : "Hourglass", 15) +
        "<span><b>" + c.esc((plan ? plan.label : p.product) + " " + c.t("bl.tier." + (p.tier || "basic")) + " · " + formatSom(p.payAmount) + " " + c.t("bl.som")) + "</b><br>" +
        '<span class="ql-small">' + c.esc(day(p.createdAt, c.lang()) + " · " + c.t("bl.st." + p.status) + (p.status === "rejected" && p.reason ? " — " + p.reason : "")) + "</span></span></li>";
    }
    h += "</ul>";
  }
  return h + "</div>";
}

function payView(c: Ctx): string {
  const b = billing as Billing;
  const plan = planOf(paying as Product) as Plan;
  let tier = plan.tiers[0] as Tier;
  for (let i = 0; i < plan.tiers.length; i++) if ((plan.tiers[i] as Tier).id === tierId) tier = plan.tiers[i] as Tier;
  const u = b.usage.products[plan.id];
  const renewing = !!(u && u.subscription && u.subscription.active);
  let h = '<div class="ql-card"><div class="ql-pay-head"><button class="ql-btn sec" id="ql-bback" type="button" title="' + c.esc(c.t("bl.back")) + '">' + c.icon("ArrowLeft", 14) + "</button>" +
    c.icon(plan.id === "excel" ? "MicrosoftExcelLogo" : "MicrosoftWordLogo", 20) + "<b>" + c.esc(c.t(renewing ? "bl.renewTitle" : "bl.buyTitle", { app: plan.label })) + "</b></div>";
  if (sent) {
    return h + '<div class="ql-done">' + c.icon(sent === "approved" ? "CheckCircle" : "Hourglass", 28) +
      "<h3>" + c.esc(c.t(sent === "checking" ? "bl.checkingTitle" : sent === "approved" ? "bl.okTitle" : "bl.sentTitle")) + "</h3>" +
      "<p>" + c.esc(sent === "checking" ? c.t("bl.checkingText") : sent === "approved" ? c.t("bl.okText", { app: plan.label, units: tier.monthlyUnits }) : c.t("bl.sentText", { app: plan.label })) + "</p>" +
      '<button class="ql-btn" id="ql-bback2" type="button">' + c.esc(c.t("bl.back")) + "</button></div></div>";
  }
  if (renewing) h += '<p class="ql-small">' + c.esc(c.t("bl.renewHint")) + "</p>";
  if (!b.cards.length) return h + '<p class="ql-status err">' + c.esc(c.t("bl.noCards")) + "</p></div>";
  let card = b.cards[0] as Card;
  for (let i = 0; i < b.cards.length; i++) if ((b.cards[i] as Card).id === method) card = b.cards[i] as Card;
  const sum = tier.price + b.tail;

  h += '<div class="ql-step"><span class="ql-step-n">1</span><b>' + c.esc(c.t("bl.step0")) + "</b>";
  for (let i = 0; i < plan.tiers.length; i++) {
    const x = plan.tiers[i] as Tier;
    h += '<button type="button" class="ql-tier' + (x.id === tier.id ? " on" : "") + '" data-btier="' + x.id + '"><span><b>' + c.esc(c.t("bl.tier." + x.id)) + "</b><br>" +
      '<span class="ql-small">' + c.esc(c.t("bl.units", { n: x.monthlyUnits }) + " · " + c.t("bl.perUnit", { n: formatSom(x.price / Math.max(1, x.monthlyUnits)) })) + "</span></span>" +
      '<span class="ql-tier-p"><b>' + formatSom(x.price) + "</b> " + c.esc(c.t("bl.perMonth")) + "</span></button>";
  }
  h += "</div>";

  h += '<div class="ql-step"><span class="ql-step-n">2</span><b>' + c.esc(c.t("bl.step1")) + "</b>";
  if (b.cards.length > 1) {
    h += '<div class="ql-seg">';
    for (let i = 0; i < b.cards.length; i++) {
      const x = b.cards[i] as Card;
      h += '<a data-bcard="' + x.id + '"' + (x.id === card.id ? ' class="on"' : "") + ">" + c.esc(METHOD[x.id] || x.id) + "</a>";
    }
    h += "</div>";
  }
  h += '<div class="ql-paycard"><span class="ql-small">' + c.esc(METHOD[card.id] || card.id) + "</span>" +
    '<button type="button" class="ql-copyline" data-bcopy="' + c.esc(card.number) + '"><b>' + c.esc(formatCard(card.number)) + "</b>" + c.icon("Copy", 14) + "</button>" +
    (card.holder ? '<span class="ql-small">' + c.esc(card.holder) + "</span>" : "") + "</div>" +
    '<div class="ql-paysum"><span>' + c.esc(c.t("bl.sum")) + '</span><button type="button" class="ql-copyline" data-bcopy="' + sum + '"><b>' + formatSom(sum) + "</b> " + c.esc(c.t("bl.som")) + c.icon("Copy", 13) + "</button></div>" +
    '<p class="ql-small">' + c.esc(c.t("bl.sumHint", { tail: b.tail })) + "</p></div>";

  h += '<div class="ql-step"><span class="ql-step-n">3</span><b>' + c.esc(c.t("bl.step2")) + "</b>" +
    '<label class="ql-file' + (file ? " has" : "") + '">' + c.icon(file ? "CheckCircle" : "Paperclip", 16) + "<span>" + c.esc(file ? file.name : c.t("bl.choose")) + "</span>" +
    '<input type="file" id="ql-bfile" accept="image/*,application/pdf"></label>' +
    '<input type="text" id="ql-bnote" maxlength="300" placeholder="' + c.esc(c.t("bl.notePh")) + '" value="' + c.esc(note) + '"></div>';
  if (payError) h += '<p class="ql-status err">' + c.esc(payError) + "</p>";
  h += '<button class="ql-btn wide" id="ql-bsend" type="button"' + (!file || sending ? " disabled" : "") + ">" + c.esc(c.t(sending ? "bl.loading" : "bl.send")) + "</button>";
  return h + '<div class="ql-status" id="ql-st"></div></div>';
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
  if (left <= 0 || sent !== "checking") {
    if (sent === "checking") sent = "waiting";
    return c.rerender();
  }
  window.setTimeout(() => {
    c.api<Billing>("GET", "billing", undefined, (err, res) => {
      if (!err && res) {
        billing = res;
        for (let i = 0; i < res.payments.length; i++) {
          const p = res.payments[i] as Payment;
          if (p.id === id && p.status !== "pending") {
            sent = p.status === "approved" ? "approved" : "waiting";
            c.loadUnits();
            return c.rerender();
          }
        }
      }
      watch(c, id, left - 1);
    });
  }, 4000);
}

function send(c: Ctx) {
  if (!billing || !paying || !file || sending) return;
  const noteEl = document.getElementById("ql-bnote") as HTMLInputElement | null;
  note = noteEl ? noteEl.value : note;
  let card = billing.cards[0] as Card;
  for (let i = 0; i < billing.cards.length; i++) if ((billing.cards[i] as Card).id === method) card = billing.cards[i] as Card;
  const body: { product: string; tier: string; method: string; receipt: { data: string }; note?: string } = { product: paying, tier: tierId, method: card.id, receipt: { data: file.data } };
  const trimmed = note.replace(/^\s+|\s+$/g, "");
  if (trimmed) body.note = trimmed;
  sending = true;
  payError = "";
  c.rerender();
  c.api<{ payment?: { id: string }; checking?: boolean }>("POST", "billing/payments", body, (err, res) => {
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
  });
  c.onEach("data-bpay", (id) => {
    const plan = planOf(id as Product);
    if (!plan) return;
    paying = id as Product;
    tierId = plan.tiers.length ? (plan.tiers[0] as Tier).id : "basic";
    method = billing && billing.cards.length ? (billing.cards[0] as Card).id : "";
    sent = null;
    file = null;
    payError = "";
    c.rerender();
  });
  const back = () => {
    paying = null;
    sent = null;
    c.rerender();
  };
  c.on("ql-bback", "click", back);
  c.on("ql-bback2", "click", back);
  const keepNote = () => {
    const el = document.getElementById("ql-bnote") as HTMLInputElement | null;
    if (el) note = el.value;
  };
  c.onEach("data-btier", (v) => {
    keepNote();
    tierId = v;
    c.rerender();
  });
  c.onEach("data-bcard", (v) => {
    keepNote();
    method = v;
    c.rerender();
  });
  c.onEach("data-bcopy", (v) => c.status("ql-st", c.copyText(v) ? c.t("copied") : c.t("errGeneric"), "ok"));
  c.on("ql-bfile", "change", (e) => {
    keepNote();
    pickFile(c, e.target as HTMLInputElement);
  });
  c.on("ql-bsend", "click", () => send(c));
}

/** Signed out, or the account page left: start over next time. */
export function resetBilling(all: boolean) {
  paying = null;
  sent = null;
  file = null;
  payError = "";
  if (all) {
    billing = null;
    failed = false;
  }
}
