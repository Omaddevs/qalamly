// The cards under the header in the Office 2016/2019 pane, as the main app has them: a payment the team
// decided on (src/components/PaymentNotice.tsx), a subscription about to end (ExpiryNotice.tsx), and
// something new in the inbox (InboxToast.tsx, drawn by inbox.ts).

import type { Payment } from "../services/billing/billingApi";
import { DAY_MS, DISMISS_KEY, expiryStage } from "../services/billing/expiry";
import { onPaymentDecided, takeDecision } from "../services/billing/paymentWatch";
import { closePay, dateText } from "./billing";
import { bindInboxToast, inboxToast } from "./inbox";
import type { Ctx } from "./kit";

const APP_LABEL = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };
let decided: Payment | null = null;
let dismissed = "";
try {
  dismissed = localStorage.getItem(DISMISS_KEY) || "";
} catch (e) {
  // storage blocked
}

/** Listen for decisions on payments: show the card and read the account again. */
export function watchPayments(c: Ctx) {
  onPaymentDecided(() => {
    const p = takeDecision();
    if (!p) return;
    decided = p;
    closePay();
    c.rerenderKeep();
    c.refreshUser();
  });
}
export function resetNotices() {
  decided = null;
}

function card(c: Ctx, cls: string, icon: string, title: string, text: string, go: string, id: string): string {
  return '<div class="pn-card ' + cls + '" role="status"><span class="pn-ic">' + icon + '</span><span class="pn-txt"><b>' + c.esc(title) + "</b><small>" + c.esc(text) + "</small>" +
    '<button type="button" class="pn-link" id="' + id + '-go">' + c.esc(go) + " " + c.icon("ArrowRight", 12, "bold") + '</button></span><button type="button" class="pn-close" id="' + id + '-x" aria-label="' + c.esc(c.t("pn.close")) + '">' + c.icon("X", 14, "bold") + "</button></div>";
}

function expiryKey(c: Ctx): string {
  const u = c.user();
  const sub = u && u.subscriptions ? u.subscriptions[c.app()] : null;
  const stage = sub ? expiryStage(sub.expiresAt) : null;
  return sub && stage ? c.app() + "|" + sub.expiresAt + "|" + stage : "";
}

export function noticesHtml(c: Ctx): string {
  let h = "";
  if (decided) {
    const p = decided;
    const ok = p.status === "approved";
    h += card(c, ok ? "ok" : "bad", ok ? c.icon("CheckCircle", 22, "fill") : c.icon("XCircle", 22, "fill"), c.t(ok ? "pn.okTitle" : "pn.badTitle", { app: APP_LABEL[p.product] }),
      ok ? c.t("pn.okText", { tier: c.t("bl.tier." + (p.tier || "basic")), units: p.units, days: p.days }) : p.reason ? c.t("pn.badReason", { reason: p.reason }) : c.t("pn.badText"), c.t(ok ? "pn.okOpen" : "pn.badOpen"), "ql-pn");
  }
  const key = expiryKey(c);
  if (key && key !== dismissed) {
    const u = c.user();
    const sub = u && u.subscriptions ? u.subscriptions[c.app()] : null;
    if (sub) {
      const stage = expiryStage(sub.expiresAt);
      const app = APP_LABEL[c.app()];
      const date = dateText(sub.expiresAt, c.lang());
      h += card(c, stage === "ended" ? "bad" : "warn", c.icon("Hourglass", 20, "fill"),
        stage === "ended" ? c.t("ex.endedTitle", { app }) : stage === "last" ? c.t("ex.lastTitle", { app }) : c.t("ex.soonTitle", { app, days: Math.ceil((Date.parse(sub.expiresAt) - Date.now()) / DAY_MS) }),
        stage === "ended" ? c.t("ex.endedText", { date }) : c.t("ex.soonText", { date, units: sub.unitsLeft }), c.t("ex.renew"), "ql-ex");
    }
  }
  return h + inboxToast(c);
}

export function bindNotices(c: Ctx) {
  const closePayment = () => { decided = null; };
  const closeExpiry = () => {
    dismissed = expiryKey(c);
    try {
      localStorage.setItem(DISMISS_KEY, dismissed);
    } catch (e) {
      // storage blocked: it shows again next time
    }
  };
  const both = (id: string, close: () => void) => {
    c.on(id + "-x", "click", () => {
      close();
      c.rerenderKeep();
    });
    c.on(id + "-go", "click", () => {
      close();
      c.openAccount();
    });
  };
  both("ql-pn", closePayment);
  both("ql-ex", closeExpiry);
  bindInboxToast(c);
}
