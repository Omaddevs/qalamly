// The donation page in the Office 2016/2019 pane, as the main app has it (src/modules/donate/DonateView.tsx):
// the story and this month's goal, three steps (a sum; the transfer and its receipt; a thank-you), the
// supporters' wall and the donor's own gifts, in the same markup.

import type { DonateInfo, Donation } from "../services/billing/donateApi";
import { dateText } from "./billing";
import type { Ctx } from "./kit";
import { scrollPane } from "./scroll";

const PRESET_ICONS = ["tea", "croissant", "lunch", "server", "gem"];
const FALLBACK_PRESETS = [5000, 15000, 30000, 50000, 100000];
const METHOD_LABEL: Record<string, string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };

let info: DonateInfo | null = null;
let loading = false;
let loadFailed = false;
let mine: Donation[] = [];
let step: "pick" | "pay" | "thanks" = "pick";
let amount = 30000;
let custom = "";
let name: string | null = null;
let message = "";
let isPublic = true;
let method = "";
let file: { name: string; data: string; preview: string } | null = null;
let sending = false;
let error = "";
let copied = "";

const som = (n: number) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
const trim = (s: string) => s.replace(/^\s+|\s+$/g, "");
const sum = () => (custom ? Number(custom.replace(/\D/g, "")) || 0 : amount);
const min = () => (info ? info.min : 1000);
const max = () => (info ? info.max : 50000000);

export function openDonate(c: Ctx) {
  step = "pick";
  error = "";
  load(c);
}

function load(c: Ctx) {
  if (loading) return;
  loading = true;
  loadFailed = false;
  c.publicApi<DonateInfo>("GET", "donations", undefined, (err, res) => {
    loading = false;
    if (err || !res) loadFailed = true;
    else {
      info = res;
      if (!method && res.methods.length) method = (res.methods[0] as DonateInfo["methods"][number]).id;
    }
    c.rerenderKeep();
  });
  if (c.signedIn()) {
    c.api<{ donations: Donation[] }>("GET", "donations/mine", undefined, (err, res) => {
      if (err || !res) return;
      mine = res.donations || [];
      c.rerenderKeep();
    });
  } else mine = [];
}

/** Qalam's nib hugging a lime heart: hopeful eyes while you choose, a big smile once you've helped. */
function heartNib(happy: boolean): string {
  return '<svg class="dn-nib' + (happy ? " happy" : "") + '" width="104" height="127" viewBox="-30 -20 260 318" aria-hidden="true" focusable="false"><defs>' +
    '<linearGradient id="ql-dnb" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#3a3c42"/><stop offset=".5" stop-color="#141518"/><stop offset="1" stop-color="#050506"/></linearGradient>' +
    '<radialGradient id="ql-dnhg" cx=".35" cy=".3" r=".8"><stop offset="0" stop-color="#f1ffb0"/><stop offset=".45" stop-color="#c6f432"/><stop offset="1" stop-color="#7fbf0c"/></radialGradient></defs>' +
    '<ellipse class="dn-nib-shadow" cx="100" cy="292" rx="62" ry="7" fill="#0b0b0d" opacity=".12"/><g class="dn-nib-body">' +
    '<path d="M30 12C80 2 140 0 170 6c16 4 20 16 19 34l3 110c0 50-32 100-64 128-8 6-22 6-30 0C66 250 30 210 12 160 2 120 0 70 4 40 7 22 16 15 30 12z" fill="url(#ql-dnb)"/>' +
    '<path d="M38 24c30-6 70-8 96-5" stroke="#fff" stroke-opacity=".16" stroke-width="6" stroke-linecap="round" fill="none"/>' +
    (happy ? '<g fill="none" stroke="#fff" stroke-width="9" stroke-linecap="round"><path d="M44 118q18-20 36 0"/><path d="M116 112q18-20 36 0"/></g>'
      : '<g class="dn-nib-eyes"><ellipse cx="62" cy="112" rx="17" ry="20" fill="#fff"/><ellipse cx="134" cy="106" rx="17" ry="20" fill="#fff"/><circle cx="65" cy="117" r="10" fill="#0b0b0d"/><circle cx="137" cy="111" r="10" fill="#0b0b0d"/>' +
        '<circle cx="69" cy="111" r="4" fill="#fff"/><circle cx="141" cy="105" r="4" fill="#fff"/><path d="M44 86q14-8 30-4M118 78q16-6 30 0" stroke="#fff" stroke-opacity=".75" stroke-width="5" stroke-linecap="round" fill="none"/></g>') +
    '<ellipse cx="40" cy="146" rx="13" ry="8" fill="#ff8fb1" opacity=".55"/><ellipse cx="160" cy="140" rx="13" ry="8" fill="#ff8fb1" opacity=".55"/>' +
    (happy ? '<path d="M84 142q16 18 32 0" fill="#fff" stroke="#fff" stroke-width="4" stroke-linejoin="round"/>' : '<path d="M88 146q12 8 24 0" fill="none" stroke="#fff" stroke-width="5" stroke-linecap="round"/>') +
    '</g><g class="dn-nib-heart"><path d="M100 268c-3 0-5-1-7-3-34-29-60-52-60-82 0-21 16-37 36-37 13 0 24 7 31 17 7-10 18-17 31-17 20 0 36 16 36 37 0 30-26 53-60 82-2 2-4 3-7 3z" fill="url(#ql-dnhg)" stroke="#0b0b0d" stroke-width="4"/>' +
    '<path d="M54 172c2-8 8-14 16-15" stroke="#fff" stroke-opacity=".85" stroke-width="6" stroke-linecap="round" fill="none"/><ellipse cx="36" cy="200" rx="13" ry="16" fill="#0b0b0d"/><ellipse cx="164" cy="200" rx="13" ry="16" fill="#0b0b0d"/></g></svg>';
}

function goalHtml(c: Ctx): string {
  if (!info) return '<div class="dn-goal sk" aria-hidden="true"></div>';
  const g = info.goal;
  const pct = Math.min(100, (g.raised / Math.max(1, g.amount)) * 100);
  const left = Math.max(0, g.amount - g.raised);
  return '<div class="dn-goal"><div class="dn-goal-top"><span>' + c.esc(c.t("dn.goal")) + "</span><b>" + Math.round(pct) + '%</b></div><div class="dn-goal-bar" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="' + Math.round(pct) + '">' +
    '<span style="width:' + Math.max(pct, pct > 0 ? 3 : 0) + '%"></span></div><div class="dn-goal-foot"><span><b>' + som(g.raised) + "</b> / " + som(g.amount) + " " + c.esc(c.t("dn.som")) + "</span>" +
    "<span>" + c.esc(c.t("dn.helped", { n: som(g.supporters) })) + '</span></div><p class="dn-goal-left">' + c.esc(left > 0 ? c.t("dn.goalLeft", { left: som(left) }) : c.t("dn.goalDone")) + "</p></div>";
}

function ago(c: Ctx, iso: string): string {
  const s = Math.max(0, Math.round((Date.now() - new Date(iso).getTime()) / 1000));
  if (s < 60) return c.t("dn.ago.now");
  if (s < 3600) return c.t("dn.ago.m", { n: Math.round(s / 60) });
  if (s < 86400) return c.t("dn.ago.h", { n: Math.round(s / 3600) });
  if (s < 30 * 86400) return c.t("dn.ago.d", { n: Math.round(s / 86400) });
  return dateText(iso, c.lang());
}

/** The supporters' wall: a slow, endless ribbon of names and kind words. */
function wallHtml(c: Ctx): string {
  const total = info ? info.supporters : 0;
  let h = '<section class="dn-wall-wrap"><div class="dn-wall-head">' + c.heart(14) + " " + c.esc(c.t("dn.wall")) + (total > 0 ? "<em>" + som(total) + "</em>" : "") + "</div>";
  if (!info) return h + '<div class="dn-wall-sk" aria-hidden="true"></div></section>';
  if (!info.wall.length) return h + '<p class="dn-wall-empty">' + c.esc(c.t("dn.wallEmpty")) + "</p></section>";
  let chips = "";
  for (let i = 0; i < info.wall.length; i++) {
    const w = info.wall[i] as DonateInfo["wall"][number];
    const who = w.name || c.t("dn.anon");
    chips += '<span class="dn-wall-chip"><span class="dn-wall-ava" style="background:linear-gradient(140deg,hsl(' + (((i * 47) % 360) + 70) % 360 + ',90%,80%),#c6f432)">' + c.esc(trim(who).charAt(0).toUpperCase()) + "</span>" +
      '<span class="dn-wall-text"><b>' + c.esc(who) + "</b><small>" + som(w.amount) + " " + c.esc(c.t("dn.som")) + " \u00b7 " + c.esc(ago(c, w.at)) + "</small></span>" + (w.message ? "<q>" + c.esc(w.message) + "</q>" : "") + "</span>";
  }
  const loop = info.wall.length > 1;
  return h + '<div class="dn-wall' + (loop ? " loop" : "") + '"><div class="dn-wall-track" style="animation-duration:' + Math.max(22, info.wall.length * 6) + 's">' + chips +
    (loop ? '<span aria-hidden="true" class="dn-wall-dup">' + chips + "</span>" : "") + "</div></div></section>";
}

function mineHtml(c: Ctx): string {
  if (!mine.length) return "";
  let h = '<section class="dn-mine"><h3 class="dn-mine-h">' + c.icon("Sparkle", 14, "fill") + " " + c.esc(c.t("dn.mine")) + "</h3><ul>";
  for (let i = 0; i < mine.length; i++) {
    const d = mine[i] as Donation;
    h += '<li class="dn-mine-item ' + c.esc(d.status) + '"><span class="dn-mine-ic">' + (d.status === "approved" ? c.icon("CheckCircle", 17, "fill") : d.status === "rejected" ? c.icon("XCircle", 17, "fill") : c.icon("Hourglass", 17, "fill")) + "</span>" +
      '<span class="dn-mine-txt"><b>' + som(d.amount) + " " + c.esc(c.t("dn.som")) + "</b><small>" + dateText(d.createdAt, c.lang()) + " \u00b7 " + c.esc(c.t("dn.st." + d.status)) + (d.status === "rejected" && d.reason ? " \u2014 " + c.esc(d.reason) : "") + "</small>" +
      (d.reply ? '<span class="dn-mine-reply"><em>' + c.heart(12) + " " + c.esc(c.t("dn.reply")) + "</em>" + c.esc(d.reply) + "</span>" : "") + "</span></li>";
  }
  return h + "</ul></section>";
}

const dots = (n: number) => '<div class="dn-steps" aria-hidden="true">' + [0, 1, 2].map((i) => "<i" + (i < n ? ' class="done"' : i === n ? ' class="on"' : "") + "></i>").join("") + "</div>";
const errorHtml = (c: Ctx) => (error ? '<p class="dn-error" role="alert">' + c.esc(error) + "</p>" : "");

function pickHtml(c: Ctx): string {
  const presets = info ? info.presets : FALLBACK_PRESETS;
  let h = '<div class="dn-step">' + dots(0) + '<h3 class="dn-h">' + c.esc(c.t("dn.pick")) + '</h3><div class="dn-amounts" role="radiogroup" aria-label="' + c.esc(c.t("dn.pick")) + '">';
  const pic = (n: string) => '<img class="dn-amount-ic" src="assets/donate/' + n + '.png" alt="" width="40" height="40">';
  for (let i = 0; i < presets.length; i++) {
    const v = presets[i] as number;
    const on = !custom && amount === v;
    h += '<button type="button" role="radio" aria-checked="' + on + '" class="dn-amount' + (on ? " on" : "") + (i === 2 ? " loved" : "") + '" data-dnsum="' + v + '">' + (i === 2 ? '<span class="dn-amount-tag">' + c.esc(c.t("dn.loved")) + "</span>" : "") +
      (PRESET_ICONS[i] ? pic(PRESET_ICONS[i] as string) : '<span class="dn-amount-ic emoji" aria-hidden="true">' + c.heart(32) + "</span>") + "<b>" + som(v) + " <small>" + c.esc(c.t("dn.som")) + "</small></b>" +
      '<span class="dn-amount-what">' + (i < 5 ? c.esc(c.t("dn.preset." + i)) : "") + "</span></button>";
  }
  h += '<label class="dn-amount custom' + (custom ? " on" : "") + '" id="ql-dn-custom">' + pic("wallet") + '<span class="dn-custom-row"><input type="text" id="ql-dn-sum" placeholder="' + c.esc(c.t("dn.custom")) + '" value="' + c.esc(custom) + '" aria-label="' + c.esc(c.t("dn.custom")) + '">' +
    "<small>" + c.esc(c.t("dn.som")) + '</small></span><span class="dn-amount-what">' + c.esc(c.t("dn.customHint", { min: som(min()) })) + "</span></label></div>" +
    '<div class="dn-fields"><label class="dn-field"><span>' + c.esc(c.t("dn.name")) + '</span><input type="text" id="ql-dn-name" maxlength="40" value="' + c.esc(nameNow(c)) + '" placeholder="' + c.esc(c.t("dn.namePh")) + '"></label>' +
    '<label class="dn-field"><span>' + c.esc(c.t("dn.message")) + '</span><input type="text" id="ql-dn-msg" maxlength="200" value="' + c.esc(message) + '" placeholder="' + c.esc(c.t("dn.messagePh")) + '"></label></div>' +
    '<label class="dn-switch"><input type="checkbox" id="ql-dn-pub"' + (isPublic ? " checked" : "") + '><span class="dn-switch-ui" aria-hidden="true"></span>' + c.esc(c.t("dn.public")) + "</label>" + errorHtml(c) +
    '<button type="button" class="dn-cta" id="ql-dn-next"' + (info ? "" : " disabled") + ">" + c.heart(18) + '<span id="ql-dn-cta">' + c.esc(ctaText(c)) + "</span>" + c.icon("ArrowRight", 17, "bold") + "</button>" +
    '<p class="dn-safe">' + c.icon("ShieldCheck", 14, true) + " " + c.esc(c.t("dn.safe")) + "</p></div>";
  return h;
}
function nameNow(c: Ctx): string {
  if (name !== null) return name;
  const u = c.user();
  return ((u && u.name) || "").slice(0, 40);
}
function ctaText(c: Ctx): string {
  const s = sum();
  return s >= min() && s <= max() ? c.t("dn.next", { sum: som(s) }) : c.t("dn.nextEmpty");
}

function payHtml(c: Ctx, d: DonateInfo): string {
  const s = sum();
  let card = d.methods[0] as DonateInfo["methods"][number] | undefined;
  for (let i = 0; i < d.methods.length; i++) if ((d.methods[i] as DonateInfo["methods"][number]).id === method) card = d.methods[i];
  let h = '<div class="dn-step">' + dots(1) + '<button type="button" class="dn-back" id="ql-dn-back">' + c.icon("ArrowLeft", 14, "bold") + " " + c.esc(c.t("dn.back")) + "</button>" +
    '<h3 class="dn-h">' + c.esc(c.t("dn.payTitle", { sum: som(s) })) + '</h3><p class="dn-sub">' + c.esc(c.t("dn.payHint")) + "</p>";
  if (!c.signedIn()) {
    h += '<div class="dn-signin"><span>' + c.esc(c.t("dn.signIn")) + '</span><button type="button" class="dn-ghost dark" id="ql-go-login">' + c.icon("SignIn", 15, "bold") + " " + c.esc(c.t("dn.signInBtn")) + "</button></div>";
  }
  if (d.methods.length > 1) {
    h += '<div class="dn-methods" role="tablist">';
    for (let i = 0; i < d.methods.length; i++) {
      const m = d.methods[i] as DonateInfo["methods"][number];
      const on = !!card && m.id === card.id;
      h += '<button type="button" role="tab" aria-selected="' + on + '"' + (on ? ' class="on"' : "") + ' data-dnmethod="' + c.esc(m.id) + '">' + c.esc(METHOD_LABEL[m.id] || m.id) + "</button>";
    }
    h += "</div>";
  }
  h += card
    ? '<div class="dn-card m-' + c.esc(card.id) + '"><span class="dn-card-glow" aria-hidden="true"></span><span class="dn-card-shine" aria-hidden="true"></span><div class="dn-card-top"><span class="dn-card-chip" aria-hidden="true"></span>' +
      '<svg class="dn-card-wave" width="20" height="20" viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M8.5 7.5a6 6 0 0 1 0 9M12 5a9.5 9.5 0 0 1 0 14M15.5 2.5a13 13 0 0 1 0 19" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>' +
      '<span class="dn-card-brand">' + c.esc(METHOD_LABEL[card.id] || card.id) + '</span></div><button type="button" class="dn-card-number" data-dncopy="num|' + c.esc(card.number) + '" title="' + c.esc(c.t("dn.copy")) + '"><span>' +
      c.esc(card.number.replace(/\D/g, "").replace(/(\d{4})(?=\d)/g, "$1 ")) + '</span><span class="dn-card-copy">' + (copied === "num" ? c.icon("Check", 14, "bold") : c.icon("Copy", 14, "bold")) + "</span></button>" +
      '<div class="dn-card-foot"><span><small>' + c.esc(c.t("dn.holder")) + "</small>" + c.esc(card.holder || "\u2014") + '</span><span class="dn-card-logo" aria-hidden="true">' + c.heart(22) + "</span></div></div>"
    : '<p class="dn-state small">' + c.esc(c.t("dn.noCards")) + "</p>";
  h += '<div class="dn-sum"><span><small>' + c.esc(c.t("dn.sumLabel")) + "</small><b>" + som(s) + " " + c.esc(c.t("dn.som")) + '</b></span><button type="button" data-dncopy="sum|' + s + '">' +
    (copied === "sum" ? c.icon("Check", 14, "bold") : c.icon("Copy", 14, "bold")) + c.esc(c.t(copied === "sum" ? "dn.copied" : "dn.copy")) + "</button></div>";
  if (c.signedIn()) {
    h += '<div class="dn-drop' + (file ? " has" : "") + '" id="ql-dn-drop"><input type="file" class="ql-over" id="ql-dn-file" accept="image/*,application/pdf">' +
      (file ? '<span class="dn-drop-thumb">' + (file.preview ? '<img src="' + c.esc(file.preview) + '" alt="">' : c.icon("FileText", 22, true)) + '</span><span class="dn-drop-text"><b>' + c.esc(file.name) + "</b><small>" + c.esc(c.t("dn.change")) + "</small></span>" +
        '<span class="dn-drop-ok">' + c.icon("Check", 14, "bold") + "</span>"
        : '<span class="dn-drop-ic">' + c.icon("UploadSimple", 19, "bold") + '</span><span class="dn-drop-text"><b>' + c.esc(c.t("dn.drop")) + "</b><small>" + c.esc(c.t("dn.dropSub", { mb: d.receiptMaxMb })) + "</small></span>") + "</div>";
  }
  h += errorHtml(c);
  if (c.signedIn()) {
    h += '<button type="button" class="dn-cta" id="ql-dn-send"' + (sending || !card ? " disabled" : "") + ">" + (sending ? '<span class="dn-spin" aria-hidden="true"></span>' : c.heart(18)) + "<span>" + c.esc(c.t(sending ? "dn.sending" : "dn.send")) + "</span></button>";
  }
  return h + '<p class="dn-safe">' + c.icon("ShieldCheck", 14, true) + " " + c.esc(c.t("dn.checked")) + "</p></div>";
}

/** Hearts and lime confetti, drawn once: a redraw must not start it again. */
let confetti = "";
function makeConfetti(): string {
  const colors = ["#c6f432", "#0b0b0d", "#9be01a", "#ff8fb1", "#e4ff7a"];
  let h = '<div class="dn-confetti" aria-hidden="true">';
  for (let i = 0; i < 30; i++) {
    h += '<i class="' + (i % 4 === 0 ? "heart" : i % 3 === 0 ? "dot" : "bar") + '" style="left:' + Math.round(Math.random() * 100) + "%;background:" + colors[i % 5] + ";animation-delay:" + (Math.random() * 0.9).toFixed(2) + "s;animation-duration:" + (2.2 + Math.random() * 1.6).toFixed(2) + 's"></i>';
  }
  return h + "</div>";
}

function thanksHtml(c: Ctx): string {
  const who = trim(nameNow(c));
  return '<div class="dn-step dn-thanks">' + confetti + dots(2) + '<div class="dn-thanks-badge">' + c.heart(32) + '</div><h3 class="dn-h big">' + c.esc(who ? c.t("dn.thanksTitle", { name: who }) : c.t("dn.thanksTitleAnon")) + "</h3>" +
    '<p class="dn-sub center">' + c.esc(c.t(isPublic ? "dn.thanksText" : "dn.thanksTextPrivate")) + '</p><div class="dn-thanks-card"><span>' + som(sum()) + " " + c.esc(c.t("dn.som")) + "</span><small>" + c.icon("Hourglass", 12, "fill") + " " + c.esc(c.t("dn.thanksPending")) + "</small></div>" +
    '<button type="button" class="dn-cta" id="ql-dn-done"><span>' + c.esc(c.t("dn.done")) + "</span></button></div>";
}

export function donateView(c: Ctx): string {
  const happy = step === "thanks";
  const rise = (n: number, size: number) => '<span class="dn-rise r' + n + '" aria-hidden="true">' + c.heart(size) + "</span>";
  let body: string;
  if (loadFailed && !info) body = '<div class="dn-state"><p>' + c.esc(c.t("dn.loadErr")) + '</p><button type="button" class="dn-ghost" id="ql-dn-retry">' + c.esc(c.t("dn.retry")) + "</button></div>";
  else if (info && !info.enabled) body = '<div class="dn-state"><p>' + c.esc(c.t("dn.off")) + "</p></div>";
  else if (step === "pay" && info) body = payHtml(c, info);
  else if (happy) body = thanksHtml(c);
  else body = pickHtml(c);
  return '<div class="dn"><section class="dn-hero' + (happy ? " happy" : "") + '"><span class="dn-hero-glow" aria-hidden="true"></span><span class="dn-hero-grain" aria-hidden="true"></span><div class="dn-mascot">' + heartNib(happy) +
    rise(1, 15) + rise(2, 11) + rise(3, 19) + rise(4, 13) + '</div><span class="dn-kicker">' + c.esc(c.t("dn.kicker")) + '</span><h2 class="dn-title">' + c.esc(c.t("dn.title")) + '</h2><p class="dn-text">' + c.esc(c.t("dn.story")) + "</p>" + goalHtml(c) +
    '<ul class="dn-for"><li>' + c.icon("Cpu", 14, true) + " " + c.esc(c.t("dn.for.0")) + "</li><li>" + c.icon("Sparkle", 14, true) + " " + c.esc(c.t("dn.for.1")) + "</li><li>" + c.icon("GraduationCap", 14, true) + " " + c.esc(c.t("dn.for.2")) + "</li></ul></section>" +
    '<section class="dn-panel step-' + step + '">' + body + "</section>" + wallHtml(c) + mineHtml(c) + "</div>";
}

function pickFile(c: Ctx, f: File) {
  error = "";
  if (info && f.size > info.receiptMaxMb * 1024 * 1024) {
    error = c.t("dn.tooBig", { mb: info.receiptMaxMb });
    return c.rerender();
  }
  const reader = new FileReader();
  reader.onload = () => {
    const url = String(reader.result || "");
    file = { name: f.name, data: url.slice(url.indexOf(",") + 1), preview: /^data:image\/(png|jpe?g|gif|webp)/.test(url) ? url : "" };
    c.rerender();
  };
  reader.readAsDataURL(f);
}

export function bindDonate(c: Ctx) {
  const go = (next: typeof step) => {
    error = "";
    step = next;
    c.rerender();
    scrollPane(0);
  };
  c.on("ql-dn-retry", "click", () => load(c));
  c.on("ql-go-login", "click", () => c.openAccount());
  c.onEach("data-dnsum", (v) => {
    amount = Number(v) || amount;
    custom = "";
    error = "";
    c.rerender();
  });
  const box = document.getElementById("ql-dn-sum") as HTMLInputElement | null;
  if (box) box.addEventListener("input", () => {
    const d = box.value.replace(/\D/g, "").slice(0, 8);
    const next = d ? som(Number(d)) : "";
    const was = custom;
    custom = next;
    if (box.value !== next) box.value = next;
    error = "";
    if (!was !== !next) return c.rerender();
    const cta = document.getElementById("ql-dn-cta");
    if (cta) cta.innerHTML = c.esc(ctaText(c));
  });
  const keep = (id: string, put: (v: string) => void) => c.on(id, "input", () => put((document.getElementById(id) as HTMLInputElement).value));
  keep("ql-dn-name", (v) => { name = v; });
  keep("ql-dn-msg", (v) => { message = v; });
  c.on("ql-dn-pub", "change", () => {
    isPublic = (document.getElementById("ql-dn-pub") as HTMLInputElement).checked;
  });
  c.on("ql-dn-next", "click", () => {
    const s = sum();
    if (s < min() || s > max()) {
      error = c.t("dn.minErr", { min: som(min()), max: som(max()) });
      return c.rerender();
    }
    go("pay");
  });
  c.on("ql-dn-back", "click", () => go("pick"));
  c.onEach("data-dnmethod", (v) => {
    method = v;
    c.rerender();
  });
  c.onEach("data-dncopy", (v) => {
    const at = v.indexOf("|");
    if (!c.copyText(v.slice(at + 1))) return;
    const key = v.slice(0, at);
    copied = key;
    c.rerenderKeep();
    setTimeout(() => {
      if (copied !== key) return;
      copied = "";
      c.rerenderKeep();
    }, 1800);
  });
  const input = document.getElementById("ql-dn-file") as HTMLInputElement | null;
  const drop = document.getElementById("ql-dn-drop");
  if (input && drop) {
    input.onchange = () => {
      const f = input.files && input.files[0];
      if (f) pickFile(c, f);
    };
    drop.ondragover = (e) => e.preventDefault();
    drop.ondrop = (e) => {
      e.preventDefault();
      const f = e.dataTransfer && e.dataTransfer.files[0];
      if (f) pickFile(c, f);
    };
  }
  c.on("ql-dn-send", "click", () => {
    if (sending || !info) return;
    if (!file) {
      error = c.t("dn.needReceipt");
      return c.rerender();
    }
    const who = trim(nameNow(c));
    const words = trim(message);
    const body: { amount: number; method: string; name?: string; message?: string; public: boolean; receipt: { data: string } } = { amount: sum(), method, public: isPublic, receipt: { data: file.data } };
    if (who) body.name = who;
    if (words) body.message = words;
    sending = true;
    error = "";
    c.rerender();
    c.api("POST", "donations", body, (err) => {
      sending = false;
      if (err) {
        error = err.message || c.t("dn.sendErr");
        return c.rerender();
      }
      file = null;
      confetti = makeConfetti();
      go("thanks");
      load(c);
    });
  });
  c.on("ql-dn-done", "click", () => {
    custom = "";
    message = "";
    go("pick");
  });
}

export function resetDonate() {
  mine = [];
  name = null;
  message = "";
  file = null;
  step = "pick";
}

/** The step on screen: a new one comes in with its animation. */
export const donateKey = () => step;

export const DONATE_CSS = [
  // The main app turns each piece by its own CSS variable, which IE11 lacks.
  "@keyframes ql-fall{0%{opacity:1;transform:translateY(0) rotate(0)}100%{opacity:0;transform:translateY(560px) rotate(680deg)}}",
  "@keyframes ql-up1{0%{opacity:0;transform:translate(-23.2px,10px) scale(.6)}15%{opacity:1}100%{opacity:0;transform:translate(-58px,-84px) scale(1.1) rotate(12deg)}}.dn-rise.r1{animation-name:ql-up1}",
  "@keyframes ql-up2{0%{opacity:0;transform:translate(20.8px,10px) scale(.6)}15%{opacity:1}100%{opacity:0;transform:translate(52px,-84px) scale(1.1) rotate(12deg)}}.dn-rise.r2{animation-name:ql-up2}",
  "@keyframes ql-up3{0%{opacity:0;transform:translate(26.4px,10px) scale(.6)}15%{opacity:1}100%{opacity:0;transform:translate(66px,-84px) scale(1.1) rotate(12deg)}}.dn-rise.r3{animation-name:ql-up3}",
  "@keyframes ql-up4{0%{opacity:0;transform:translate(-17.6px,10px) scale(.6)}15%{opacity:1}100%{opacity:0;transform:translate(-44px,-84px) scale(1.1) rotate(12deg)}}.dn-rise.r4{animation-name:ql-up4}",
  // Pieces laid over the page take no part in the gap between the others.
  ".dn-hero > .dn-hero-grain,.dn-hero > .dn-mascot{margin-top:0}.dn-switch > .dn-switch-ui{margin-left:0}",
  ".dn-confetti i{animation-name:ql-fall}",
  ".dn-confetti + *,.dn-card > .dn-card-shine,.dn-card > .dn-card-top{margin-top:0}.dn-drop > .ql-over + *{margin-left:0}",
  ".dn-drop{position:relative}.dn-wall-dup{display:flex}",
].join("");
