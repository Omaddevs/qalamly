// Pieces the React views get from Fluent UI and React, for the Office 2016/2019 pane: the picker
// button with its menu (src/components/PickerButton.tsx), and the pass that lets the main app's
// stylesheet lay the markup out in Internet Explorer 11 (scripts/legacy-css.mjs).

import { checkout, currentPlan, formatSom } from "./billing";
import type { ApiErr, Ctx } from "./kit";

/**
 * The main app's `gap` reaches IE11 as margins between child elements (scripts/legacy-css.mjs), and
 * a margin can't reach bare text. After each render, text that sits beside elements gets an element
 * of its own: "<svg/>Tarjima" lays out like the React view's. Not a <span>, which the stylesheet may
 * style there (".wr-group-title span" is the count).
 */
export function wrapText(el: Element) {
  const kids: Node[] = [];
  for (let i = 0; i < el.childNodes.length; i++) kids.push(el.childNodes[i] as Node);
  let hasEl = false;
  for (let i = 0; i < kids.length; i++) if ((kids[i] as Node).nodeType === 1) hasEl = true;
  for (let i = 0; i < kids.length; i++) {
    const k = kids[i] as Node;
    if (k.nodeType === 3 && hasEl && /\S/.test(k.nodeValue || "")) {
      const span = document.createElement("ql-t");
      el.insertBefore(span, k);
      span.appendChild(k);
    } else if (k.nodeType === 1) {
      const tag = (k as Element).tagName.toLowerCase();
      if (tag !== "textarea" && tag !== "svg" && tag !== "select" && tag !== "option" && tag !== "pre" && tag !== "code") wrapText(k as Element);
    }
  }
}

// ── the picker (PickerButton.tsx) ────────────────────────────────────────────
export interface PickItem { value: string; label: string; badge: string }

let open: string | null = null;

/** A large two-line button (caption + value with a badge) that opens a single-choice menu. */
export function picker(c: Ctx, id: string, value: string, items: PickItem[], caption: string, ariaLabel: string): string {
  let cur = items[0] as PickItem;
  for (let i = 0; i < items.length; i++) if ((items[i] as PickItem).value === value) cur = items[i] as PickItem;
  let h = '<span class="ql-pick">' +
    '<button type="button" class="tr-lang" data-pick="' + id + '" aria-label="' + c.esc(ariaLabel) + '" aria-expanded="' + (open === id) + '">' +
    cur.badge + '<span class="tr-lang-text"><span class="tr-lang-cap">' + c.esc(caption) + '</span><span class="tr-lang-name">' + c.esc(cur.label) + "</span></span>" +
    '<span class="tr-lang-caret">' + c.icon("CaretDown", 13, "bold") + "</span></button>";
  if (open === id) {
    h += '<span class="ql-menu tr-menu" role="menu">';
    for (let i = 0; i < items.length; i++) {
      const it = items[i] as PickItem;
      const on = it.value === value;
      h += '<button type="button" role="menuitemradio" aria-checked="' + on + '" class="ql-menu-i' + (on ? " on" : "") + '" data-pickval="' + id + "|" + c.esc(it.value) + '">' +
        '<span class="ql-menu-ck">' + (on ? c.icon("Check", 14, "bold") : "") + "</span>" + it.badge + "<span>" + c.esc(it.label) + "</span></button>";
    }
    h += "</span>";
  }
  return h + "</span>";
}

/** A "⋮" button with a menu of actions; a choice goes to bindPickers' onPick(id, value). */
export function moreMenu(c: Ctx, id: string, label: string, items: Array<{ value: string; label: string; icon: string }>): string {
  let h = '<span class="ql-pick ql-more"><button type="button" class="icon-btn hist-more" data-pick="' + c.esc(id) + '" aria-label="' + c.esc(label) + '" aria-expanded="' + (open === id) + '">' +
    c.icon("DotsThreeVertical", 18, "bold") + "</button>";
  if (open === id) {
    h += '<span class="ql-menu" role="menu">';
    for (let i = 0; i < items.length; i++) {
      const it = items[i] as { value: string; label: string; icon: string };
      h += '<button type="button" role="menuitem" class="ql-menu-i" data-pickval="' + c.esc(id + "|" + it.value) + '">' + it.icon + "<span>" + c.esc(it.label) + "</span></button>";
    }
    h += "</span>";
  }
  return h + "</span>";
}

/** Open and close the menus; a choice goes to onPick(id, value). */
export function bindPickers(c: Ctx, onPick: (id: string, value: string) => void) {
  c.onEach("data-pick", (id) => {
    open = open === id ? null : id;
    c.rerenderKeep();
  });
  c.onEach("data-pickval", (v) => {
    const at = v.indexOf("|");
    open = null;
    onPick(v.slice(0, at), v.slice(at + 1));
  });
}

/** A click anywhere else closes an open menu. main.ts calls it from the document's click handler. */
export function closeMenus(target: Element | null, rerender: () => void) {
  if (!open) return;
  let el: Element | null = target;
  while (el) {
    if (el.className && typeof el.className === "string" && /\bql-pick\b/.test(el.className)) return;
    el = el.parentNode as Element | null;
    if (el && el.nodeType !== 1) el = null;
  }
  open = null;
  rerender();
}

/** The menu's look: Fluent's MenuPopover and MenuItemRadio, which the main stylesheet doesn't carry. */
export const UI_CSS = [
  // One line of text in the main app most of the time: no line gap to take back (scripts/legacy-css.mjs).
  ".tl-auto-text b,.tl-auto-text b > *,.dv-txt b,.dv-txt b > *,.dv-txt small,.dv-txt small > *{margin-bottom:0}",
  ".tr > .sc-entry + .sc-entry{margin-top:8px}.tp-body > .tp-langs{padding-top:10px}.ib-empty > b + p,.ib-signin > b + p{margin-top:6px}",
  ".ql-wrap6{display:flex;flex-wrap:wrap;margin-bottom:-6px}.ql-wrap6>*{margin:0 6px 6px 0}.ql-wrap6>*:last-child{margin-right:0}",
  ".ql-pick{position:relative;display:block;min-width:0}",
  ".ql-pick .tr-lang{width:100%}",
  ".ql-menu{position:absolute;z-index:50;top:100%;left:0;min-width:180px;margin-top:6px;padding:4px;border-radius:12px;background:#fff;border:1px solid #e6e8ec;box-shadow:0 12px 28px -8px rgba(16,24,40,.25),0 2px 6px rgba(16,24,40,.06)}",
  ".ql-more{flex-shrink:0}.ql-more .ql-menu{left:auto;right:4px;margin-top:0}",
  ".tr-langbar > .ql-pick:last-child .ql-menu{left:auto;right:0}",
  ".ql-menu-i{display:flex;align-items:center;width:100%;min-height:34px;margin:0;padding:4px 10px 4px 6px;border:0;border-radius:8px;background:none;color:#1f2328;font:inherit;font-size:14px;text-align:left;cursor:pointer}",
  ".ql-menu-i:hover{background:#f3f4f6}",
  ".ql-menu-i > *{margin-right:8px}",
  ".ql-menu-ck{display:inline-block;width:16px;color:#0b0b0d}",
  ".ql-menu-i.on{font-weight:600}",
].join("");

// ── what went wrong (AiProblem.tsx) ───────────────────────────────────────────

export type Problem = { kind: "signIn" } | { kind: "quota"; text: string } | { kind: "error"; text: string } | null;

/** A failed call as the React views show it: sign in, out of units, or an error line. */
export function describe(c: Ctx, err: ApiErr | null): Problem {
  if (!err) return { kind: "error", text: c.t("chat.err.generic") };
  if (err.status === 401 || err.code === "UNAUTHORIZED") return { kind: "signIn" };
  if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED" || err.code === "FREE_MONTH_EXCEEDED" || err.code === "FREE_PAUSED") return { kind: "quota", text: err.message || c.t("bl.quota") };
  return { kind: "error", text: c.errorText(err) };
}

export function problemHtml(c: Ctx, p: Problem): string {
  if (!p) return "";
  if (p.kind === "signIn") {
    return '<div class="tl-notice info" role="status">' + c.icon("SignIn", 16, "bold") + "<span>" + c.esc(c.t("ai.signIn")) + "</span>" +
      '<button type="button" class="tr-chip" data-openacc="1">' + c.esc(c.t("ai.signInBtn")) + "</button></div>";
  }
  if (p.kind === "quota") {
    // The units are used up: say so, and sell the subscription (or its renewal) right here.
    const st = currentPlan(c);
    const pro = !!st && st.pro;
    const cheapest = st && st.plan ? st.plan.tiers[0] : undefined;
    const r = st ? new Date(st.billing.usage.resetsAt) : null;
    const two = (n: number) => (n < 10 ? "0" : "") + n;
    const time = r && !isNaN(r.getTime()) ? two(r.getHours()) + ":" + two(r.getMinutes()) : "";
    return '<div class="qc" role="alert"><i class="qc-glow" aria-hidden="true"></i><div class="qc-top">' +
      '<span class="qc-orb" aria-hidden="true">' + c.icon("Crown", 18, "fill") + '</span><span class="qc-txt"><b>' + c.esc(p.text) + "</b><small>" + c.esc(c.t(pro ? "qc.subPro" : "qc.subFree") + (!pro && time ? " " + c.t("qc.orWait", { time }) : "")) + "</small></span></div>" +
      '<button type="button" class="pl-go qc-go" data-openacc="buy"><span class="pl-go-crown">' + c.icon("Crown", 16, "fill") + "</span><span>" + c.esc(c.t(pro ? "pl.renew" : "qc.cta")) + "</span>" +
      (!pro && cheapest ? '<em class="qc-price">' + c.esc(c.t("qc.from", { price: formatSom(cheapest.price) })) + "</em>" : "") +
      '<span class="pl-go-arrow">' + c.icon("ArrowRight", 15, "bold") + '</span><i class="pl-shine" aria-hidden="true"></i></button></div>';
  }
  return '<div class="tl-notice error" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(p.text) + "</span></div>";
}

/** The sign-in and subscribe buttons of problemHtml. */
export function bindProblem(c: Ctx) {
  c.onEach("data-openacc", (v) => {
    if (v === "buy") {
      const st = currentPlan(c);
      const tiers = st && st.plan ? st.plan.tiers : [];
      const pick = tiers[1] || tiers[0];
      checkout(c.app(), pick ? pick.id : undefined);
    }
    c.openAccount();
  });
}
