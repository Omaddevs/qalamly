// The account page in the Office 2016/2019 pane, as the main app has it (src/modules/account): sign in
// and sign up (e-mail or phone, Google, Telegram), the profile with subscriptions, sign-in methods and
// devices, and the device picker over the pane (DeviceGate.tsx), in the same markup.

import { appName, deviceName } from "../modules/account/deviceName";
import type { AuthMode, AuthUser, BrowserRequest, BrowserStatus, DeviceInfo, DeviceLimit, SwapBudget, TelegramRequest, TelegramStatus } from "../services/auth/authService";
import { firstAuthMode } from "../services/auth/firstVisit";
import { loginProblem, normalizeLogin, passwordStrength, passwordTooShort, phoneDigits, prettyUzPhone } from "../services/auth/validation";
import { billingView, bindBilling, dateText } from "./billing";
import type { ApiErr, Ctx } from "./kit";

interface ErrorView { msg: string; switchTo: AuthMode | null }
const SWITCH: Record<string, AuthMode> = { ACCOUNT_EXISTS: "login", ALREADY_SIGNED_IN: "login", ACCOUNT_NOT_FOUND: "signup" };
const AUTOFILL_KEY = "qalam.tg.autofill";

// ── state ────────────────────────────────────────────────────────────────────
let mode: AuthMode = firstAuthMode();
let name = "";
let login = "";
let pw = "";
let show = false;
let touchedId = false;
let touchedPw = false;
let busy = false;
let googleBusy = false;
let error: ErrorView | null = null;
let info = "";
let removed = false;

let tgOpen = false;
let tgPhone = "";
let tgReq: TelegramRequest | null = null;
let tgStatus: TelegramStatus = "pending";
let tgCode = "";
let tgAuto = true;
let tgSent = false;
let tgTimer: number | null = null;

// Google in the person's own browser (GoogleBrowserFlow.tsx)
let gbOpen = false;
let gbReq: BrowserRequest | null = null;
let gbPhase: "starting" | "waiting" | "finishing" | "expired" = "starting";
let gbError = "";
let gbTimer: number | null = null;

let devices: { devices: DeviceInfo[]; limits: Partial<Record<string, number | null>> } | null = null;
let devicesFailed = false;
let devicesLoading = false;
let deviceBusy = "";
let deviceAsk = "";
let contactCopied = false;
let signingOut = false;

let gate: DeviceLimit | null = null;
let marked: string[] = [];
let gateBusy = false;
let gateError = "";
let gateDone = false;
let gateExpired = false;

try {
  tgAuto = localStorage.getItem(AUTOFILL_KEY) !== "off";
} catch (e) {
  // storage blocked: on, for this session
}

const trim = (s: string) => s.replace(/^\s+|\s+$/g, "");
const spinner = (c: Ctx, size: number) => '<span class="au-spin ql-spin">' + c.icon("CircleNotch", size) + "</span>";

/** A sign-in failure as the main app words it (authErrors.ts). */
function describe(c: Ctx, err: ApiErr): ErrorView {
  if (err.status === 0) return { msg: c.t("au.err.network"), switchTo: null };
  return { msg: err.message || c.t("au.err.generic"), switchTo: SWITCH[err.code || ""] || null };
}

function googleMark(): string {
  return '<svg width="18" height="18" viewBox="0 0 48 48" aria-hidden="true" focusable="false"><path fill="#FFC107" d="M43.6 20.5H42V20H24v8h11.3C33.7 32.7 29.2 36 24 36c-6.6 0-12-5.4-12-12s5.4-12 12-12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 12.9 4 4 12.9 4 24s8.9 20 20 20 20-8.9 20-20c0-1.3-.1-2.4-.4-3.5z"/>' +
    '<path fill="#FF3D00" d="M6.3 14.7l6.6 4.8C14.7 15.1 19 12 24 12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 16.3 4 9.7 8.3 6.3 14.7z"/><path fill="#4CAF50" d="M24 44c5.2 0 9.9-2 13.4-5.2l-6.2-5.2C29.2 35.1 26.7 36 24 36c-5.2 0-9.6-3.3-11.3-7.9l-6.5 5C9.5 39.6 16.2 44 24 44z"/>' +
    '<path fill="#1976D2" d="M43.6 20.5H42V20H24v8h11.3c-.8 2.2-2.2 4.2-4.1 5.6l6.2 5.2C37 39.2 44 34 44 24c0-1.3-.1-2.4-.4-3.5z"/></svg>';
}
const telegramMark = (c: Ctx, size: number) => '<span class="ql-logo" style="color:#229ED9">' + c.icon("TelegramLogo", size, "fill") + "</span>";

// ── sign in, sign up (AuthPanel.tsx) ─────────────────────────────────────────

function idError(c: Ctx): string {
  const p = loginProblem(login);
  return p === "empty" ? c.t("au.err.loginEmpty") : p === "phone" ? c.t("au.err.phone") : p === "email" ? c.t("au.err.email") : "";
}
const pwError = (c: Ctx) => (passwordTooShort(pw) ? c.t("au.err.password") : "");

function alertHtml(c: Ctx): string {
  if (!error) return "";
  return '<div class="au-alert" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(error.msg) + "</span>" +
    (error.switchTo && error.switchTo !== mode ? '<button type="button" class="au-alert-go" data-aumode="' + error.switchTo + '">' + c.esc(c.t(error.switchTo === "login" ? "au.login" : "au.createAccount")) + c.icon("ArrowRight", 12, "bold") + "</button>" : "") + "</div>";
}
const field = (bad: boolean, icon: string, inner: string, cls?: string) => '<div class="au-field' + (cls || "") + (bad ? " bad" : "") + '"><span class="au-field-ic" aria-hidden="true">' + icon + '</span><span class="au-field-sep" aria-hidden="true"></span>' + inner + "</div>";

function meterHtml(c: Ctx): string {
  if (!pw) return "";
  const score = passwordStrength(pw);
  let bars = "";
  for (let n = 1; n <= 4; n++) bars += "<i" + (score >= n ? ' class="on s' + score + '"' : "") + "></i>";
  return '<div class="au-meter"><div class="bars">' + bars + "</div><span>" + c.esc(c.t("au.strength").split("|")[score] || "") + "</span></div>";
}

function authHtml(c: Ctx): string {
  const signup = mode === "signup";
  let h = connectionHtml(c) + '<section class="au-card"><div class="au-logo"><span class="wordmark" style="font-size:26px" role="img" aria-label="qalamly">' + c.nib(33) + '<span class="wm-qalam" aria-hidden="true">qalam</span><span class="wm-ly" aria-hidden="true">ly</span></span></div>';
  if (removed) {
    h += '<div class="dv-removed" role="alert"><span class="dv-removed-ic">' + c.icon("ShieldWarning", 20, "fill") + '</span><span class="dv-removed-txt"><b>' + c.esc(c.t("dv.removedTitle")) + "</b><small>" + c.esc(c.t("dv.removedBody")) + "</small></span>" +
      '<button type="button" class="dv-removed-x" id="ql-removed-x" aria-label="' + c.esc(c.t("dv.removedOk")) + '">' + c.icon("X", 14, "bold") + "</button></div>";
  }
  h += '<div class="au-tabs" role="tablist" aria-label="' + c.esc(c.t("au.tabs")) + '">';
  const modes: AuthMode[] = ["login", "signup"];
  for (let i = 0; i < 2; i++) {
    const m = modes[i] as AuthMode;
    h += '<button type="button" role="tab" aria-selected="' + (mode === m) + '"' + (mode === m ? ' class="on"' : "") + ' data-aumode="' + m + '">' + c.esc(c.t(m === "login" ? "au.login" : "au.signup")) + "</button>";
  }
  h += '<span class="au-tabs-thumb ' + mode + '" aria-hidden="true"></span></div><h1 class="au-h">' + c.esc(c.t(signup ? "au.hSignup" : "au.hLogin")) + '</h1><p class="au-lead">' + c.esc(c.t(signup ? "au.leadSignup" : "au.leadLogin")) + "</p>";

  if (gbOpen) h += browserHtml(c);
  else if (tgOpen) h += telegramHtml(c);
  else {
    const badId = touchedId && !!idError(c);
    const badPw = touchedPw && !!pwError(c);
    h += '<div class="au-form">' + (signup ? field(false, c.icon("User", 18), '<input type="text" id="ql-au-name" autocomplete="name" maxlength="80" placeholder="' + c.esc(c.t("au.namePh")) + '" value="' + c.esc(name) + '" aria-label="' + c.esc(c.t("au.name")) + '">') : "") +
      field(badId, c.icon("EnvelopeSimple", 18), '<input type="text" id="ql-au-id" autocomplete="username" maxlength="120" placeholder="' + c.esc(c.t("au.idPh")) + '" value="' + c.esc(login) + '" aria-label="' + c.esc(c.t("au.idPh")) + '">') +
      (badId ? '<p class="au-err">' + c.esc(idError(c)) + "</p>" : "") +
      field(badPw, c.icon("LockSimple", 18), '<input type="' + (show ? "text" : "password") + '" id="ql-au-pw" autocomplete="' + (signup ? "new-password" : "current-password") + '" maxlength="200" placeholder="' + c.esc(c.t(signup ? "au.pwNewPh" : "au.pwPh")) + '" value="' + c.esc(pw) + '" aria-label="' + c.esc(c.t("au.pw")) + '">' +
        '<button type="button" class="au-eye" id="ql-au-eye" aria-label="' + c.esc(c.t(show ? "au.hidePw" : "au.showPw")) + '">' + (show ? c.icon("Eye", 18) : c.icon("EyeSlash", 18)) + "</button>") +
      (badPw ? '<p class="au-err">' + c.esc(pwError(c)) + "</p>" : "") +
      (signup ? '<div id="ql-au-meter"' + (pw ? "" : ' style="display:none"') + ">" + meterHtml(c) + "</div>" : '<div class="au-row"><button type="button" class="au-link" id="ql-au-forgot">' + c.esc(c.t("au.forgot")) + "</button></div>") +
      alertHtml(c) + (info ? '<div class="au-alert info" role="status">' + c.icon("Info", 16, "fill") + "<span>" + c.esc(info) + "</span></div>" : "") +
      '<button class="au-submit" type="button" id="ql-au-go"' + (busy ? " disabled" : "") + ">" + (busy ? spinner(c, 18) : c.esc(c.t(signup ? "au.signup" : "au.login"))) + "</button></div>" +
      '<div class="au-or"><span>' + c.esc(c.t("au.or")) + '</span></div><div class="au-social"><button type="button" id="ql-au-google"' + (googleBusy ? " disabled" : "") + ">" + (googleBusy ? spinner(c, 18) : googleMark()) + "Google</button>" +
      '<button type="button" id="ql-au-tg">' + telegramMark(c, 19) + "Telegram</button></div>";
  }
  h += '<p class="au-switch">' + c.esc(c.t(signup ? "au.haveAccount" : "au.noAccount")) + ' <button type="button" data-aumode="' + (signup ? "login" : "signup") + '">' + c.esc(c.t(signup ? "au.login" : "au.createAccount")) + "</button></p>";
  // Google and Telegram create an account from either tab, so the terms show on both.
  h += '<p class="au-agree">' + c.esc(c.t("au.agree")) + ' <a href="https://qalamly.uz/terms.html" target="_blank" rel="noopener noreferrer">' + c.esc(c.t("au.terms")) + '</a> \u00b7 <a href="https://qalamly.uz/privacy.html" target="_blank" rel="noopener noreferrer">' + c.esc(c.t("au.privacy")) + "</a></p>";
  return h + "</section>";
}

/** The server can't be reached: say so above the form (ConnectionAlert.tsx, compact). */
function connectionHtml(c: Ctx): string {
  const s = c.online();
  if (s !== "off") return "";
  return '<div class="qa-strip" role="status"><span class="qa-strip-dot"></span><span class="qa-strip-text"><b>' + c.esc(c.t("conn.unreachableTitle")) + "</b> " + c.esc(c.t("conn.body")) + "</span>" +
    '<button type="button" class="qa-strip-btn" data-recheck="1">' + c.icon("ArrowClockwise", 14, "bold") + c.esc(c.t("conn.retry")) + "</button></div>";
}

function setMode(c: Ctx, next: AuthMode) {
  mode = next;
  tgOpen = false;
  stopTelegram();
  stopBrowser();
  error = null;
  info = "";
  touchedId = touchedPw = false;
  c.rerender();
  focus("ql-au-id");
}
function focus(id: string) {
  const el = document.getElementById(id) as HTMLInputElement | null;
  if (el) el.focus();
}

function signedIn() {
  pw = "";
  show = false;
  busy = false;
  error = null;
  info = "";
  removed = false;
  tgOpen = false;
  touchedId = touchedPw = false;
  stopTelegram();
  stopBrowser();
  devices = null;
  devicesFailed = false;
}

function submit(c: Ctx) {
  if (busy) return;
  touchedId = touchedPw = true;
  error = null;
  info = "";
  if (idError(c) || pwError(c)) return c.rerender();
  busy = true;
  c.rerender();
  const body: { login: string; password: string; name?: string } = { login: normalizeLogin(login), password: pw };
  if (mode === "signup" && trim(name)) body.name = trim(name);
  c.sessionCall(mode === "signup" ? "auth/register" : "auth/login", body, (err) => {
    busy = false;
    if (err && err.code === "ACCOUNT_NOT_FOUND" && mode === "login") {
      // No account yet: the sign-up tab, with the login and password kept, one tap from done.
      mode = "signup";
      touchedId = touchedPw = false;
      info = c.t("au.notFoundSignup");
      c.rerender();
      return focus("ql-au-name");
    }
    if (err) error = describe(c, err);
    else signedIn();
    c.rerender();
  });
}

/** Google refuses sign-in inside a pane: an Office dialog does it and reports back (services/office/dialog.ts). */
function google(c: Ctx) {
  error = null;
  info = "";
  const fail = (msg: string, switchTo?: AuthMode) => {
    googleBusy = false;
    error = { msg, switchTo: switchTo || null };
    c.rerender();
  };
  const f = c.features();
  if (f && !f.google) return fail(c.t("au.g.disabled"));
  const ui = typeof Office !== "undefined" && Office.context ? Office.context.ui : null;
  if (!ui || typeof ui.displayDialogAsync !== "function") return fail(c.t("au.g.unsupported"));
  googleBusy = true;
  c.rerender();
  const url = c.googleUrl(mode);
  const expected = /^https?:\/\/[^/]+/.exec(url);
  try {
    ui.displayDialogAsync(url, { height: 70, width: 35, promptBeforeOpen: false }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return fail(c.t("au.g.failed"));
      const dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
        const a = arg as { origin?: string; message?: string };
        if (a.origin && expected && a.origin !== expected[0]) return;
        dialog.close();
        c.acceptSession(a.message || "", (err) => {
          googleBusy = false;
          if (err) {
            error = { msg: err.message || c.t(err.code === "ACCOUNT_NOT_FOUND" ? "au.g.noAccount" : err.code === "ACCOUNT_EXISTS" ? "au.g.exists" : "au.g.failed"), switchTo: SWITCH[err.code || ""] || null };
          } else signedIn();
          c.rerender();
        });
      });
      // 12006: the person closed the dialog window
      dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
        if ((arg as { error?: number }).error !== 12006) return fail(c.t("au.g.failed"));
        googleBusy = false;
        info = c.t("au.g.cancelled");
        c.rerender();
      });
    });
  } catch (e) {
    fail(c.t("au.g.failed"));
  }
}

// ── Google in the browser (GoogleBrowserFlow.tsx) ────────────────────────────
// Office 2016/2019 opens its dialog in Internet Explorer, where Google doesn't sign in at all, and
// without the browser's saved accounts: the sign-in runs in the real browser, and this pane waits.

/** The server's address, from where the Google dialog would start. */
const serverOrigin = (c: Ctx) => {
  const m = /^https?:\/\/[^/]+/.exec(c.googleUrl(mode));
  return m ? m[0] : "";
};

function browserHtml(c: Ctx): string {
  let h = '<div class="au-form"><div class="tg-head"><span class="tg-badge gb-badge">' + googleMark() + "</span><div><b>" + c.esc(c.t("gb.title")) + "</b><small>" + c.esc(c.t("gb.lead")) + "</small></div></div>";
  if (gbPhase === "expired") {
    h += '<div class="au-alert" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(gbError || c.t("gb.expired")) + "</span></div>" +
      '<button class="au-submit" type="button" id="ql-gb-again">' + c.esc(c.t("gb.restart")) + "</button>";
  } else {
    h += '<div class="gb-code"><div><small>' + c.esc(c.t("gb.code")) + "</small><span>" + c.esc(c.t("gb.codeHint")) + "</span></div><b>" + c.esc(gbReq ? gbReq.code : "\u00b7\u00b7\u00b7\u00b7") + "</b></div>" +
      '<p class="tg-status s-opened">' + spinner(c, 14) + c.esc(c.t(gbPhase === "finishing" ? "gb.finishing" : "gb.waiting")) + "</p>" +
      '<button class="au-submit gb-open" type="button" id="ql-gb-open"' + (gbReq && gbPhase === "waiting" ? "" : " disabled") + ">" + c.icon("ArrowSquareOut", 18, "bold") + c.esc(c.t("gb.reopen")) + "</button>";
  }
  const off = gbPhase === "finishing" ? " disabled" : "";
  return h + '<div class="gb-links"><button type="button" class="au-link" id="ql-gb-dialog"' + off + ">" + c.icon("AppWindow", 14, "bold") + " " + c.esc(c.t("gb.inOffice")) + "</button>" +
    '<button type="button" class="au-link" id="ql-gb-back"' + off + ">" + c.icon("ArrowLeft", 14, "bold") + " " + c.esc(c.t("tg.otherWay")) + "</button></div></div>";
}

function stopBrowser() {
  if (gbTimer !== null) window.clearTimeout(gbTimer);
  gbTimer = null;
  gbOpen = false;
  gbReq = null;
  gbError = "";
}

function openBrowserPage(c: Ctx) {
  const origin = serverOrigin(c);
  if (gbReq && origin && gbReq.url.indexOf(origin + "/") === 0) c.openLink(gbReq.url);
}

function startBrowser(c: Ctx) {
  if (gbTimer !== null) window.clearTimeout(gbTimer);
  gbTimer = null;
  gbOpen = true;
  gbReq = null;
  gbError = "";
  gbPhase = "starting";
  error = null;
  info = "";
  c.rerender();
  c.publicApi<BrowserRequest>("POST", "auth/browser/start", { lang: c.lang() }, (err, res) => {
    if (!gbOpen) return;
    if (err || !res) {
      gbError = describe(c, err || { status: 500 }).msg;
      gbPhase = "expired";
    } else {
      gbReq = res;
      gbPhase = "waiting";
      openBrowserPage(c);
      pollBrowser(c, res.id);
    }
    c.rerender();
  });
}

/** Wait for Google in the browser: every two seconds, until it named the account or the time ran out. */
function pollBrowser(c: Ctx, id: string) {
  gbTimer = window.setTimeout(() => {
    const req = gbReq;
    if (!gbOpen || !req || req.id !== id) return;
    c.publicApi<BrowserStatus>("POST", "auth/browser/" + encodeURIComponent(id) + "/status", { secret: req.secret }, (err, res) => {
      if (!gbOpen || !gbReq || gbReq.id !== id) return;
      if (err && err.code === "SIGNIN_EXPIRED") {
        gbPhase = "expired";
        return c.rerender();
      }
      if (err || !res) return pollBrowser(c, id);
      if (res.status === "done") {
        gbPhase = "finishing";
        c.rerender();
        return c.sessionCall("auth/browser/" + encodeURIComponent(id) + "/finish", { secret: req.secret }, (e) => {
          if (e) {
            gbError = describe(c, e).msg;
            gbPhase = "expired";
          } else signedIn();
          c.rerender();
        });
      }
      if (res.status === "failed") {
        const f = res as { error?: { message?: string } };
        gbError = (f.error && f.error.message) || c.t("au.g.failed");
        gbPhase = "expired";
        return c.rerender();
      }
      if (res.status === "expired") {
        gbPhase = "expired";
        return c.rerender();
      }
      pollBrowser(c, id);
    });
  }, 2000);
}

// ── Telegram (TelegramFlow.tsx) ──────────────────────────────────────────────

const isTelegramLink = (url: string) => /^https:\/\/t\.me\/[\w?=&%-]+$/i.test(url);

function telegramHtml(c: Ctx): string {
  const head = (title: string, sub: string) => '<div class="tg-head"><span class="tg-badge">' + c.icon("TelegramLogo", 22, "fill") + "</span><div><b>" + c.esc(title) + "</b><small>" + c.esc(sub) + "</small></div></div>";
  const back = '<button type="button" class="au-link tg-back" id="ql-tg-back">' + c.icon("ArrowLeft", 14, "bold") + c.esc(c.t(tgReq ? "tg.changeNumber" : "tg.otherWay")) + "</button>";
  if (!tgReq) {
    return '<div class="au-form">' + head(c.t("tg.title"), c.t("tg.lead")) +
      field(!!error, c.icon("Phone", 18), '<span class="tg-prefix">+998</span><input type="text" id="ql-tg-phone" placeholder="90 123 45 67" value="' + c.esc(prettyUzPhone(tgPhone)) + '" aria-label="' + c.esc(c.t("tg.phone")) + '">') + alertHtml(c) +
      '<button class="au-submit tg-submit" type="button" id="ql-tg-start"' + (busy ? " disabled" : "") + ">" + (busy ? spinner(c, 18) : c.icon("TelegramLogo", 18, "fill") + c.esc(c.t("tg.getCode"))) + "</button>" + back + "</div>";
  }
  const expired = tgStatus === "expired";
  let h = '<div class="au-form">' + head(tgReq.phone.replace(/^(\+998)(\d\d)(\d{3})(\d\d)(\d\d)$/, "$1 $2 $3 $4 $5"), c.t("tg.goBot"));
  if (expired) h += '<div class="au-alert" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(c.t("tg.expired")) + "</span></div>";
  else {
    h += '<button type="button" class="au-submit tg-bot" id="ql-tg-bot"' + (isTelegramLink(tgReq.botUrl) ? "" : " disabled") + ">" + c.icon("TelegramLogo", 19, "fill") + c.esc(c.t("tg.fromBot")) + '</button><p class="tg-howto">' + c.esc(c.t("tg.howto")) + "</p>" +
      '<p class="tg-status s-' + tgStatus + '">' + (tgStatus === "verified" ? c.icon("CheckCircle", 15, "fill") : spinner(c, 14)) + c.esc(c.t(tgStatus === "verified" ? "tg.st.verified" : tgStatus === "opened" ? "tg.st.opened" : "tg.st.pending")) + "</p>" +
      field(false, c.icon("Key", 18), '<input type="text" id="ql-tg-code" maxlength="6" placeholder="\u2022 \u2022 \u2022 \u2022 \u2022 \u2022" value="' + c.esc(tgCode) + '" aria-label="' + c.esc(c.t("tg.code")) + '">', " tg-code");
  }
  h += '<label class="tg-auto"><input type="checkbox" id="ql-tg-auto"' + (tgAuto ? " checked" : "") + ">" + c.esc(c.t("tg.auto")) + "</label>" + (expired ? "" : alertHtml(c)) +
    (expired ? '<button class="au-submit tg-submit" type="button" id="ql-tg-again">' + c.esc(c.t("tg.restart")) + "</button>"
      : '<button class="au-submit tg-submit" type="button" id="ql-tg-verify"' + (busy || tgCode.length !== 6 ? " disabled" : "") + ">" + (busy ? spinner(c, 18) : c.esc(c.t("tg.confirm"))) + "</button>") + back + "</div>";
  return h;
}

function stopTelegram() {
  if (tgTimer !== null) window.clearTimeout(tgTimer);
  tgTimer = null;
  tgReq = null;
  tgCode = "";
  tgStatus = "pending";
}

function startTelegram(c: Ctx) {
  if (busy) return;
  const d = phoneDigits(tgPhone).replace(/^998/, "");
  if (d.length !== 9) {
    error = { msg: c.t("tg.fullNumber"), switchTo: null };
    return c.rerender();
  }
  busy = true;
  error = null;
  c.rerender();
  c.publicApi<TelegramRequest>("POST", "auth/telegram/start", { phone: "+998" + d, mode }, (err, res) => {
    busy = false;
    if (err || !res) error = describe(c, err || { status: 500 });
    else {
      tgReq = res;
      tgStatus = "pending";
      tgCode = "";
      tgSent = false;
      pollTelegram(c, res.id);
    }
    c.rerender();
  });
}

/** Wait for the bot to confirm the number: every two seconds, until it did or the time ran out. */
function pollTelegram(c: Ctx, id: string) {
  tgTimer = window.setTimeout(() => {
    if (!tgReq || tgReq.id !== id) return;
    c.publicApi<{ status: TelegramStatus; code?: string }>("GET", "auth/telegram/" + encodeURIComponent(id), undefined, (err, res) => {
      if (!tgReq || tgReq.id !== id) return;
      if (err || !res) return pollTelegram(c, id);
      const was = tgStatus;
      tgStatus = res.status;
      if (res.status === "verified") {
        if (tgAuto && res.code && !tgSent) {
          tgSent = true;
          tgCode = res.code;
          return verifyTelegram(c);
        }
        c.rerenderKeep();
        return focus("ql-tg-code");
      }
      if (was !== res.status) c.rerenderKeep();
      if (res.status !== "expired") pollTelegram(c, id);
    });
  }, 2000);
}

function verifyTelegram(c: Ctx) {
  if (!tgReq || tgCode.length !== 6 || busy) return;
  busy = true;
  error = null;
  c.rerender();
  const body: { code: string; mode: AuthMode; name?: string } = { code: tgCode, mode };
  if (trim(name)) body.name = trim(name);
  c.sessionCall("auth/telegram/" + encodeURIComponent(tgReq.id) + "/verify", body, (err) => {
    busy = false;
    if (err) {
      error = describe(c, err);
      tgSent = false;
      // A code is used up by then: that flow starts again.
      if (err.code === "TG_EXPIRED" || err.code === "TG_TOO_MANY" || err.code === "DEVICE_LIMIT") {
        tgStatus = "expired";
        if (tgTimer !== null) window.clearTimeout(tgTimer);
      }
    } else signedIn();
    c.rerender();
  });
}

// ── signed in (AccountView.tsx) ──────────────────────────────────────────────

function initials(u: AuthUser): string {
  const parts = trim(u.name || u.email || u.phone || "?").split(/\s+/);
  return ((parts[0] || "").charAt(0) + (parts[1] || "").charAt(0)).toUpperCase() || "?";
}

function profileHtml(c: Ctx, u: AuthUser): string {
  const plan = u.plan && u.plan !== "free" ? u.plan : null;
  const until = plan && u.planExpiresAt ? dateText(u.planExpiresAt, c.lang()) : "";
  const title = trim(u.name || "") || (u.email ? u.email.split("@")[0] : "") || u.phone || c.t("au.name");
  const contact = u.email || u.phone;
  let h = '<section class="tr-head pf-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div><span class="pf-orb' + (plan ? " paid" : "") + '" aria-hidden="true">' +
    c.esc(initials(u)) + (u.avatarUrl && /^https:\/\//.test(u.avatarUrl) ? '<span class="ql-ava" style="background-image:url(' + c.esc(u.avatarUrl.replace(/[()'"\\]/g, encodeURIComponent)) + ')"></span>' : "") + '<span class="pf-orb-badge">' + (plan ? c.icon("Crown", 11, "fill") : c.icon("Sparkle", 11, "fill")) + "</span></span>" +
    '<span class="tr-greet">' + c.icon("UserCircle", 15, true) + c.esc(c.t("acc.eyebrow") + " \u00b7 " + (plan || c.t("acc.planFree"))) + '</span><h2 class="tr-title pf-title">' + c.esc(c.t("acc.hello")) + ", <em>" + c.esc(title) + '</em></h2><p class="tr-sub">' + c.esc(c.t("acc.sub")) + '</p><div class="pf-chips">';
  if (contact) {
    h += '<button type="button" class="pf-chip' + (contactCopied ? " ok" : "") + '" id="ql-pf-copy" title="' + c.esc(c.t("acc.copy")) + '">' + (u.email ? c.icon("EnvelopeSimple", 13, "bold") : c.icon("Phone", 13, "bold")) + "<span>" + c.esc(contact) + "</span>" +
      (contactCopied ? c.icon("Check", 12, "bold") : '<span class="pf-chip-copy ql-spin">' + c.icon("Copy", 12, "bold") + "</span>") + "</button>";
  }
  if (u.email && u.phone) h += '<span class="pf-chip">' + c.icon("Phone", 13, "bold") + "<span>" + c.esc(u.phone) + "</span></span>";
  if (until) h += '<span class="pf-chip paid">' + c.icon("Crown", 13, "fill") + "<span>" + c.esc(c.t("acc.until", { date: until })) + "</span></span>";
  h += "</div></section>" + billingView(c);

  if (u.linked) {
    const methods = [
      { on: u.linked.google, icon: googleMark(), label: "Google" },
      { on: u.linked.telegram, icon: telegramMark(c, 17), label: "Telegram" },
      { on: u.linked.password, icon: c.icon("Key", 17, true), label: c.t("acc.password") },
    ];
    let n = 0;
    for (let i = 0; i < methods.length; i++) if ((methods[i] as { on: boolean }).on) n++;
    h += '<section class="pf-sec"><header class="pf-sec-head"><span class="pf-sec-ic">' + c.icon("ShieldCheck", 18, true) + '</span><span class="pf-sec-txt"><h3>' + c.esc(c.t("acc.linked")) + "</h3><p>" + c.esc(c.t(n < methods.length ? "acc.linkedHint" : "acc.linkedAll")) + "</p></span>" +
      '<span class="pf-sec-count">' + n + "/" + methods.length + '</span></header><div class="pf-meter" aria-hidden="true">' + methods.map((_m, i) => "<i" + (i < n ? ' class="on"' : "") + "></i>").join("") + '</div><ul class="pf-methods">' +
      methods.map((m, i) => "<li" + (m.on ? ' class="on"' : "") + ' style="animation-delay:' + (0.1 + i * 0.06).toFixed(2) + 's"><span class="pf-method-ic">' + m.icon + '</span><span class="pf-method-txt"><b>' + c.esc(m.label) + "</b><small>" + c.esc(c.t(m.on ? "acc.connected" : "acc.notConnected")) + "</small></span>" +
        (m.on ? '<span class="pf-pill on">' + c.icon("CheckCircle", 14, "fill") + c.esc(c.t("acc.active")) : '<span class="pf-pill">' + c.icon("Plus", 12, "bold")) + "</span></li>").join("") + "</ul></section>";
  }
  return h + devicesHtml(c) + '<button type="button" class="pf-signout" id="ql-signout"' + (signingOut ? " disabled" : "") + '><span class="pf-signout-ic">' + (signingOut ? spinner(c, 16) : c.icon("SignOut", 16, "bold")) + "</span>" + c.esc(c.t("acc.signOut")) +
    '<span class="pf-signout-caret">' + c.icon("CaretRight", 14, "bold") + "</span></button>";
}

// ── devices (DeviceGate.tsx) ─────────────────────────────────────────────────

function ago(c: Ctx, iso: string): string {
  const s = Math.max(0, Math.round((Date.now() - Date.parse(iso)) / 1000));
  if (s < 60) return c.t("dn.ago.now");
  if (s < 3600) return c.t("dn.ago.m", { n: Math.round(s / 60) });
  if (s < 86400) return c.t("dn.ago.h", { n: Math.round(s / 3600) });
  if (s < 30 * 86400) return c.t("dn.ago.d", { n: Math.round(s / 86400) });
  return dateText(iso, c.lang());
}

function deviceIcon(c: Ctx, d: Pick<DeviceInfo, "platform" | "os">, size: number): string {
  if (d.platform === "OfficeOnline") return c.icon("Globe", size, true);
  if (d.platform === "iOS" || d.platform === "Android") return c.icon("DeviceMobile", size, true);
  if (d.platform === "Mac" || d.os === "macOS") return c.icon("AppleLogo", size, "fill");
  if (d.platform === "PC" || d.os === "Windows") return c.icon("WindowsLogo", size, "fill");
  return c.icon("Desktop", size, true);
}

function deviceRow(c: Ctx, d: DeviceInfo, on: boolean, action: string, delay: number): string {
  const n = deviceName(d, c.t);
  return '<li class="dv-row' + (on ? " marked" : "") + (d.current ? " current" : "") + '" style="animation-delay:' + delay.toFixed(2) + 's"><span class="dv-ic ' + (d.app === "excel" ? "xl" : "wd") + '" aria-hidden="true">' + deviceIcon(c, d, 20) + '</span><span class="dv-txt"><b>' + c.esc(n.title) +
    (d.current ? '<em class="dv-this">' + c.esc(c.t("dv.this")) + "</em>" : "") + (on ? '<em class="dv-tag">' + c.esc(c.t("dv.marked")) + "</em>" : "") + "</b><small>" + (n.sub ? c.esc(n.sub) + " \u00b7 " : "") + c.icon("Clock", 11, "bold") + " " + c.esc(d.current ? c.t("dv.now") : ago(c, d.lastUsedAt)) + "</small></span>" + action + "</li>";
}

function loadDevices(c: Ctx) {
  if (devicesLoading) return;
  devicesLoading = true;
  c.api<{ devices: DeviceInfo[]; limits: Partial<Record<string, number | null>>; swaps: SwapBudget }>("GET", "me/devices", undefined, (err, res) => {
    devicesLoading = false;
    if (err || !res) devicesFailed = true;
    else devices = res;
    c.rerenderKeep();
  });
}

function devicesHtml(c: Ctx): string {
  if (!devices && devicesFailed) return "";
  let limits = "";
  if (devices) {
    for (const app in devices.limits) {
      const n = devices.limits[app];
      if (typeof n === "number") limits += (limits ? " \u00b7 " : "") + c.t("dv.sec.limit", { app: appName(app), n });
    }
  }
  let h = '<section class="pf-sec dv-sec"><header class="pf-sec-head"><span class="pf-sec-ic">' + c.icon("Desktop", 18, true) + '</span><span class="pf-sec-txt"><h3>' + c.esc(c.t("dv.sec.title")) + "</h3><p>" + c.esc(limits || c.t("dv.sec.noLimit")) + "</p></span>" +
    (devices ? '<span class="pf-sec-count">' + devices.devices.length + "</span>" : "") + "</header>";
  if (!devices) return h + '<div class="dv-loading">' + spinner(c, 16) + "</div></section>";
  h += '<ul class="dv-list">';
  for (let i = 0; i < devices.devices.length; i++) {
    const d = devices.devices[i] as DeviceInfo;
    const action = d.current ? "" : deviceAsk === d.id
      ? '<span class="dv-ask"><button type="button" class="dv-ask-yes" data-dvout="' + c.esc(d.id) + '"' + (deviceBusy === d.id ? " disabled" : "") + ">" + (deviceBusy === d.id ? spinner(c, 13) : c.esc(c.t("dv.signOutDevice"))) + '</button><button type="button" class="dv-ask-no" data-dvask="" aria-label="' + c.esc(c.t("dv.cancel")) + '">' + c.icon("X", 12, "bold") + "</button></span>"
      : '<button type="button" class="dv-bin" data-dvask="' + c.esc(d.id) + '" title="' + c.esc(c.t("dv.signOutDevice")) + '" aria-label="' + c.esc(c.t("dv.signOutDevice")) + '">' + c.icon("Trash", 16, "bold") + "</button>";
    h += deviceRow(c, d, false, action, 0.05 + i * 0.05);
  }
  return h + "</ul></section>";
}

// ── the page ─────────────────────────────────────────────────────────────────

export function accountView(c: Ctx): string {
  const u = c.user();
  if (!u && c.restoring()) return '<div class="tr"><div class="pf-restoring">' + spinner(c, 20) + c.esc(c.t("acc.restoring")) + "</div></div>";
  return '<div class="tr">' + (u ? profileHtml(c, u) : authHtml(c)) + "</div>";
}

/** What decides whether the page is a new one (its parts then come in with their animation). */
export const accountKey = () => mode + (tgOpen ? "-tg" : "");

export function bindAccount(c: Ctx) {
  if (c.user()) return bindProfile(c);
  c.onEach("data-aumode", (m) => setMode(c, m as AuthMode));
  c.on("ql-removed-x", "click", () => {
    removed = false;
    c.rerender();
  });
  const input = (id: string, put: (v: string, el: HTMLInputElement) => void) => {
    const el = document.getElementById(id) as HTMLInputElement | null;
    if (el) el.addEventListener("input", () => put(el.value, el));
  };
  const enter = (id: string, go: () => void) => c.on(id, "keydown", (e) => {
    if ((e as KeyboardEvent).keyCode !== 13) return;
    e.preventDefault();
    go();
  });
  // Leaving a field shows what is wrong with it; later, so the click that left it still lands.
  const touch = (id: string, seen: () => boolean, set: () => void, bad: () => string) => c.on(id, "blur", () => {
    if (seen()) return;
    window.setTimeout(() => {
      if (!document.getElementById(id) || document.activeElement === document.getElementById(id) || c.user()) return;
      set();
      if (bad()) c.rerenderKeep();
    }, 200);
  });
  input("ql-au-name", (v) => { name = v; });
  input("ql-au-id", (v) => { login = v; });
  input("ql-au-pw", (v) => {
    pw = v;
    const box = document.getElementById("ql-au-meter");
    if (box) {
      box.innerHTML = meterHtml(c);
      box.style.display = v ? "" : "none";
    }
  });
  touch("ql-au-id", () => touchedId, () => { touchedId = true; }, () => idError(c));
  touch("ql-au-pw", () => touchedPw, () => { touchedPw = true; }, () => pwError(c));
  enter("ql-au-name", () => submit(c));
  enter("ql-au-id", () => submit(c));
  enter("ql-au-pw", () => submit(c));
  c.on("ql-au-eye", "click", () => {
    show = !show;
    c.rerender();
  });
  c.on("ql-au-forgot", "click", () => {
    error = null;
    info = c.t("au.soon", { what: c.t("au.resetPw") });
    c.rerender();
  });
  c.on("ql-au-go", "click", () => submit(c));
  c.on("ql-au-google", "click", () => {
    const f = c.features();
    if (f && !f.google) {
      error = { msg: c.t("au.g.disabled"), switchTo: null };
      return c.rerender();
    }
    startBrowser(c);
  });
  c.on("ql-gb-open", "click", () => openBrowserPage(c));
  c.on("ql-gb-again", "click", () => startBrowser(c));
  c.on("ql-gb-back", "click", () => {
    stopBrowser();
    c.rerender();
  });
  c.on("ql-gb-dialog", "click", () => {
    stopBrowser();
    google(c);
  });
  c.on("ql-au-tg", "click", () => {
    info = "";
    error = null;
    const f = c.features();
    if (f && !f.telegram) error = { msg: c.t("au.tg.disabled"), switchTo: null };
    else tgOpen = true;
    c.rerender();
    if (tgOpen) focus("ql-tg-phone");
  });
  // Telegram
  input("ql-tg-phone", (v, el) => {
    tgPhone = v;
    const next = prettyUzPhone(v);
    if (el.value !== next) el.value = next;
  });
  enter("ql-tg-phone", () => startTelegram(c));
  c.on("ql-tg-start", "click", () => startTelegram(c));
  c.on("ql-tg-bot", "click", () => { if (tgReq && isTelegramLink(tgReq.botUrl)) c.openLink(tgReq.botUrl); });
  input("ql-tg-code", (v, el) => {
    tgCode = phoneDigits(v).slice(0, 6);
    if (el.value !== tgCode) el.value = tgCode;
    const btn = document.getElementById("ql-tg-verify") as HTMLButtonElement | null;
    if (btn) btn.disabled = tgCode.length !== 6;
    if (tgCode.length === 6) verifyTelegram(c);
  });
  c.on("ql-tg-verify", "click", () => verifyTelegram(c));
  c.on("ql-tg-again", "click", () => {
    stopTelegram();
    error = null;
    c.rerender();
  });
  c.on("ql-tg-auto", "change", () => {
    tgAuto = (document.getElementById("ql-tg-auto") as HTMLInputElement).checked;
    try {
      localStorage.setItem(AUTOFILL_KEY, tgAuto ? "on" : "off");
    } catch (e) {
      // storage unavailable: the choice lasts for this session only
    }
  });
  c.on("ql-tg-back", "click", () => {
    error = null;
    if (tgReq) stopTelegram();
    else tgOpen = false;
    c.rerender();
  });
}

function bindProfile(c: Ctx) {
  bindBilling(c);
  if (!devices && !devicesFailed) loadDevices(c);
  c.on("ql-pf-copy", "click", () => {
    const u = c.user();
    if (!u || !c.copyText(u.email || u.phone || "")) return;
    contactCopied = true;
    c.rerenderKeep();
    window.setTimeout(() => {
      contactCopied = false;
      c.rerenderKeep();
    }, 1600);
  });
  c.onEach("data-dvask", (id) => {
    deviceAsk = id;
    c.rerenderKeep();
  });
  c.onEach("data-dvout", (id) => {
    deviceBusy = id;
    c.rerenderKeep();
    c.api<{ devices: DeviceInfo[] }>("DELETE", "me/devices/" + encodeURIComponent(id), undefined, (err, res) => {
      deviceBusy = "";
      deviceAsk = "";
      if (!err && res && devices) devices = { devices: res.devices, limits: devices.limits };
      c.rerenderKeep();
    });
  });
  c.on("ql-signout", "click", () => {
    signingOut = true;
    c.rerender();
    c.signOut(() => {
      signingOut = false;
      c.rerender();
    });
  });
}

/** The account page opened again: read the devices again. */
export function openAccountPage() {
  devices = null;
  devicesFailed = false;
  deviceAsk = "";
}

export function resetAccount() {
  signedIn();
  login = "";
  name = "";
  mode = firstAuthMode();
}

/** This device was signed out because the account was opened on another one. */
export function showRemoved() {
  removed = true;
}

// ── the device limit, over the whole pane ────────────────────────────────────

export function openGate(err: ApiErr, kind: "signin" | "refresh"): boolean {
  const d = err.data as Partial<DeviceLimit> | undefined;
  if (!d || typeof d.ticket !== "string" || !d.devices) return false;
  const swaps = d.swaps || { used: 0, max: 0, resetAt: null };
  gate = {
    ticket: d.ticket,
    app: d.app === "excel" ? "excel" : "word",
    limit: Number(d.limit) || 1,
    remove: Math.max(1, Number(d.remove) || 1),
    devices: d.devices,
    swaps: { used: Number(swaps.used) || 0, max: Number(swaps.max) || 0, resetAt: swaps.resetAt || null },
    expiresAt: typeof d.expiresAt === "string" ? d.expiresAt : new Date(Date.now() + 600000).toISOString(),
    message: err.message,
    kind,
  };
  marked = [];
  gateBusy = gateDone = gateExpired = false;
  gateError = "";
  return true;
}
export const gateOpen = () => !!gate;

const secondsLeft = () => (gate ? Math.max(0, Math.round((Date.parse(gate.expiresAt) - Date.now()) / 1000)) : 0);
const clock = (s: number) => Math.floor(s / 60) + ":" + (s % 60 < 10 ? "0" : "") + (s % 60);

export function gateView(c: Ctx): string {
  if (!gate) return "";
  const g = gate;
  let h = '<div class="dv-scrim" role="dialog" aria-modal="true"><div class="dv-sheet' + (gateDone ? " done" : "") + '"><button type="button" class="dv-x" data-gatex="1"' + (gateBusy ? " disabled" : "") + ' aria-label="' + c.esc(c.t("dv.cancel")) + '">' + c.icon("X", 16, "bold") + "</button>";
  if (gateDone) {
    return h + '<div class="dv-success"><span class="dv-success-ic">' + c.icon("CheckCircle", 44, "fill") + "</span><h2>" + c.esc(c.t("dv.doneTitle")) + "</h2><p>" + c.esc(c.t("dv.done")) + "</p></div></div></div>";
  }
  const left = secondsLeft();
  const swapsLeft = g.swaps.max > 0 ? Math.max(0, g.swaps.max - g.swaps.used) : null;
  const blocked = swapsLeft !== null && swapsLeft < g.remove;
  const ready = marked.length >= g.remove && !blocked && !gateExpired;
  h += '<div class="dv-hero" aria-hidden="true"><span class="dv-hero-dev old">' + deviceIcon(c, g.devices[0] || { platform: null, os: null }, 22) + '</span><span class="dv-hero-line"><i></i><i></i><i></i></span><span class="dv-hero-dev new">' + c.icon("Desktop", 22, true) + '</span><span class="dv-hero-lock">' + c.icon("ShieldCheck", 14, "fill") + "</span></div>" +
    '<h2 class="dv-h">' + c.esc(c.t("dv.title")) + '</h2><p class="dv-lead">' + c.esc(c.t(g.kind === "refresh" ? "dv.leadRefresh" : "dv.lead", { app: appName(g.app), n: g.limit })) + "</p>" +
    '<div class="dv-label"><span>' + c.esc(g.remove > 1 ? c.t("dv.pickN", { n: g.remove }) : c.t("dv.pick")) + "</span>" + (gateExpired ? "" : '<span class="dv-timer' + (left < 60 ? " low" : "") + '" id="ql-gate-timer">' + c.icon("Clock", 12, "bold") + '<span id="ql-gate-left">' + clock(left) + "</span></span>") + '</div><ul class="dv-list">';
  for (let i = 0; i < g.devices.length; i++) {
    const d = g.devices[i] as DeviceInfo;
    const on = marked.indexOf(d.id) >= 0;
    const label = c.esc(c.t(on ? "dv.undo" : "dv.remove"));
    h += deviceRow(c, d, on, '<button type="button" class="dv-bin' + (on ? " on" : "") + '" data-gatebin="' + c.esc(d.id) + '"' + (gateBusy || gateExpired || blocked ? " disabled" : "") + ' aria-pressed="' + on + '" title="' + label + '" aria-label="' + label + '">' + (on ? c.icon("ArrowCounterClockwise", 16, "bold") : c.icon("Trash", 17, "bold")) + "</button>", 0.05 + i * 0.06);
  }
  h += "</ul>";
  if (gateExpired) h += '<p class="dv-alert">' + c.icon("WarningCircle", 16, "fill") + c.esc(c.t("dv.expired")) + "</p>";
  else if (blocked) h += '<p class="dv-alert">' + c.icon("ShieldWarning", 16, "fill") + c.esc(c.t("dv.swapsNone", { date: g.swaps.resetAt ? dateText(g.swaps.resetAt, c.lang()) : "" })) + "</p>";
  else if (gateError) h += '<p class="dv-alert">' + c.icon("WarningCircle", 16, "fill") + c.esc(gateError) + "</p>";
  else if (swapsLeft !== null) h += '<p class="dv-note">' + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(c.t("dv.swapsLeft", { n: swapsLeft })) + "</p>";
  h += gateExpired ? '<button type="button" class="dv-go" data-gatex="1">' + c.esc(c.t("dv.again")) + "</button>"
    : '<button type="button" class="dv-go' + (ready ? " ready" : "") + '" id="ql-gate-go"' + (!ready || gateBusy ? " disabled" : "") + ">" + (gateBusy ? spinner(c, 16) : c.icon("Trash", 16, "bold")) + c.esc(c.t("dv.confirm")) + "</button>";
  return h + '<button type="button" class="dv-cancel" data-gatex="1"' + (gateBusy ? " disabled" : "") + ">" + (g.kind === "refresh" ? c.icon("SignOut", 14, "bold") + c.esc(c.t("dv.leave")) : c.esc(c.t("dv.cancel"))) + "</button>" +
    '<p class="dv-safe">' + c.icon("ShieldCheck", 13, true) + c.esc(c.t("dv.safe")) + "</p></div></div>";
}

let gateTimer: number | null = null;
export function bindGate(c: Ctx) {
  if (!gate) return;
  const g = gate;
  if (gateTimer === null) {
    gateTimer = window.setInterval(() => {
      if (!gate || gateDone) {
        if (gateTimer !== null) window.clearInterval(gateTimer);
        gateTimer = null;
        return;
      }
      const left = secondsLeft();
      const el = document.getElementById("ql-gate-left");
      if (el) el.innerHTML = clock(left);
      const box = document.getElementById("ql-gate-timer");
      if (box) box.className = "dv-timer" + (left < 60 ? " low" : "");
      if (left === 0 && !gateExpired) {
        gateExpired = true;
        c.rerenderKeep();
      }
    }, 1000);
  }
  c.onEach("data-gatex", () => {
    if (gateBusy) return;
    gate = null;
    // A running session past the limit: leaving means signing this device out.
    if (g.kind === "refresh") c.signOut(() => c.rerender());
    else c.rerender();
  });
  c.onEach("data-gatebin", (id) => {
    gateError = "";
    const at = marked.indexOf(id);
    if (at >= 0) marked.splice(at, 1);
    // With one to remove, the bin moves to the device tapped last.
    else if (g.remove === 1) marked = [id];
    else marked.push(id);
    c.rerenderKeep();
  });
  c.on("ql-gate-go", "click", () => {
    if (gateBusy || marked.length < g.remove) return;
    gateBusy = true;
    gateError = "";
    c.rerenderKeep();
    c.sessionCall("auth/devices/claim", { ticket: g.ticket, remove: marked }, (err) => {
      gateBusy = false;
      if (err) {
        if (err.code === "DEVICE_HOLD_EXPIRED") gateExpired = true;
        else gateError = err.message || c.t("au.err.generic");
        return c.rerenderKeep();
      }
      gateDone = true;
      signedIn();
      c.rerenderKeep();
      window.setTimeout(() => {
        gate = null;
        c.rerender();
      }, 1100);
    });
  });
}

export const ACCOUNT_CSS = [
  ".ql-ava{position:absolute;top:0;left:0;width:100%;height:100%;border-radius:50%;background:center/cover no-repeat}",
  ".pf-orb-badge{z-index:1}.au-form > * + .tg-back{margin-top:13px}",
  ".pf-methods li .pf-method-ic svg{display:block}",
].join("");
