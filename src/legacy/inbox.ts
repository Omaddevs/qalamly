// The inbox in the Office 2016/2019 pane, as the main app has it (src/modules/inbox/InboxView.tsx,
// src/components/InboxToast.tsx): the team's notifications, and support: a conversation with the
// team, with pictures both ways, in the same markup. Opened from the bell in the header.

import { fullTime, relativeTime } from "../modules/history/time";
import { loadSeen, pickAnnouncement, saveSeen, type Announcement } from "../services/inbox/announce";
import type { InboxState, Note, NoteKind, SupportMessage, SupportThread } from "../services/inbox/inboxApi";
import { formatBytes, IMAGE_MAX_MB, pictureIn, preparePicture, type Picture } from "../services/inbox/picture";
import { dayKey, imageRatio, teamAwake } from "../services/inbox/support";
import type { Ctx } from "./kit";

type InboxTab = "notes" | "support";
interface Pending { key: string; body: string; picture: Picture | null; state: "sending" | "failed"; error?: string }

const SUPPORT_MAX = 2000;
const LONG = 220;
const POLL_MS = 8000;
const TOAST_MS = 14000;
const WIDTH = 232; // a picture's width in a bubble (.ib-bubble.has-pic): IE11 has no aspect-ratio

let tab: InboxTab = "notes";
let shown = false;
let state: InboxState | null = null;
let asking = false;
let fresh: Record<string, boolean> = {};
let openNotes: Record<string, boolean> = {};
let messages: SupportMessage[] | null = null;
let loadingChat = false;
let chatFailed = false;
let pending: Pending[] = [];
let draft = "";
let pic: Picture | null = null;
let picBusy = false;
let picError = "";
let drag = false;
let viewer: string | null = null;
let images: Record<number, string> = {};
let imageState: Record<number, "wait" | "failed"> = {};
let count = -1;
let poller: number | null = null;
let toast: Announcement | null = null;
let toastAt = 0;
let justRead = false;

const unreadNotes = () => (state ? state.unread : 0);
const unreadSupport = () => (state ? state.support.unread : 0);

/** The bell's number: unread notifications and the team's unread answers. */
export function inboxBadge(): number {
  return unreadNotes() + unreadSupport();
}

/** Opened from the bell when only the team's answer is new: go straight to it. */
export function openInbox(to?: InboxTab) {
  tab = to || (unreadSupport() > 0 && !unreadNotes() ? "support" : "notes");
  shown = true;
  toast = null;
  fresh = {};
  openNotes = {};
  messages = null;
  chatFailed = false;
  count = -1;
}
export function closeInbox() {
  shown = false;
  viewer = null;
  if (poller !== null) window.clearInterval(poller);
  poller = null;
}

/** One look at the inbox (on start and once a minute), for the bell and the card under the header. */
export function pollInbox(c: Ctx) {
  if (!c.signedIn() || asking) return;
  asking = true;
  c.api<InboxState>("GET", "me/inbox", undefined, (err, res) => {
    asking = false;
    if (err || !res || !c.signedIn()) return;
    const before = JSON.stringify(state);
    state = res;
    const got = pickAnnouncement(res, loadSeen(), Date.now(), { notes: shown && tab === "notes", support: shown && tab === "support" });
    saveSeen(got.seen);
    if (got.show) showToast(c, got.show);
    else if (before !== JSON.stringify(res)) c.rerenderKeep();
  });
}

function showToast(c: Ctx, a: Announcement) {
  toast = a;
  toastAt = Date.now();
  c.rerenderKeep();
  window.setTimeout(() => {
    if (toast !== a) return;
    toast = null;
    c.rerenderKeep();
  }, TOAST_MS);
}

function kindIcon(c: Ctx, kind: NoteKind, size: number): string {
  return kind === "update" ? c.icon("Sparkle", size, "fill") : kind === "promo" ? c.icon("Gift", size, "fill") : kind === "warning" ? c.icon("WarningCircle", size, "fill") : c.icon("Lightbulb", size, "fill");
}

/** Something new: a card under the header (InboxToast.tsx); it goes away by itself. */
export function inboxToast(c: Ctx): string {
  if (!toast || shown) return "";
  const n = toast.kind === "note" ? toast.note : null;
  // A redraw keeps the time line where it was.
  const gone = Date.now() - toastAt;
  return '<div class="ib-toast k-' + (n ? n.kind : "support") + '" role="status"><span class="ib-toast-ic">' + (n ? kindIcon(c, n.kind, 20) : c.icon("ChatsCircle", 20, "fill")) + "</span>" +
    '<span class="ib-toast-txt"><small class="ib-toast-eyebrow">' + c.esc(c.t(n ? "ib.kind." + n.kind : "ib.team")) + "</small><b>" + c.esc(n ? n.title : c.t("ib.toast.support")) + "</b>" +
    '<span class="ib-toast-body">' + c.esc(n ? n.body : c.t("ib.toast.supportText")) + '</span><button type="button" class="pn-link" id="ql-toast-go">' + c.esc(c.t(n ? "ib.toast.open" : "ib.toast.reply")) + " " + c.icon("ArrowRight", 12, "bold") + "</button></span>" +
    '<button type="button" class="pn-close" id="ql-toast-x" aria-label="' + c.esc(c.t("pn.close")) + '">' + c.icon("X", 14, "bold") + "</button>" +
    '<span class="ib-toast-timer" style="animation-duration:' + TOAST_MS + "ms;animation-delay:-" + gone + 'ms" aria-hidden="true"></span></div>';
}
export function bindInboxToast(c: Ctx) {
  c.on("ql-toast-x", "click", () => {
    toast = null;
    c.rerenderKeep();
  });
  c.on("ql-toast-go", "click", () => c.openInbox(toast && toast.kind === "support" ? "support" : "notes"));
}

// ── the page ─────────────────────────────────────────────────────────────────

export function inboxView(c: Ctx): string {
  if (tab === "notes" && c.signedIn()) readNotes();
  const tabBtn = (id: InboxTab, icon: string, label: string, n: number) =>
    '<button type="button" role="tab" aria-selected="' + (tab === id) + '" class="ib-tab' + (tab === id ? " on" : "") + '" data-ibtab="' + id + '">' + icon + "<span>" + c.esc(c.t(label)) + "</span>" +
    (n > 0 ? '<b class="ib-tab-n">' + (n > 9 ? "9+" : n) + "</b>" : "") + "</button>";
  let h = '<div class="tr ib ib-on-' + tab + '"><section class="tr-head ib-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="ib-head-orb" aria-hidden="true">' + c.icon("Bell", 26, true) + (inboxBadge() > 0 ? "<i></i>" : "") + '</span><span class="tr-greet">' + c.icon("Tray", 15, true) + c.esc(c.t("ib.eyebrow")) + "</span>" +
    '<h2 class="tr-title ib-title">' + c.esc(c.t("ib.title")) + " <em>" + c.esc(c.t("ib.titleEm")) + '</em></h2><p class="tr-sub">' + c.esc(c.t("ib.sub")) + '</p><div class="ib-tabs" role="tablist">' +
    tabBtn("notes", tab === "notes" ? c.icon("Bell", 16, "fill") : c.icon("Bell", 16), "ib.tab.notes", unreadNotes()) +
    tabBtn("support", tab === "support" ? c.icon("ChatsCircle", 16, "fill") : c.icon("ChatsCircle", 16), "ib.tab.support", unreadSupport()) + "</div></section>";
  if (!c.signedIn()) {
    h += '<div class="ib-signin"><span class="ib-signin-ic">' + c.icon("Lock", 22, true) + "</span><b>" + c.esc(c.t("ib.signIn.title")) + "</b><p>" + c.esc(c.t("ib.signIn.text")) + "</p>" +
      '<button type="button" class="ib-btn" id="ql-go-login">' + c.icon("SignIn", 16, "bold") + c.esc(c.t("ib.signIn.go")) + "</button></div>";
  } else h += tab === "notes" ? notesHtml(c) : chatHtml(c);
  return h + "</div>";
}

const loadingHtml = (c: Ctx, size: number) => '<div class="ib-loading"><span class="spin ql-spin">' + c.icon("CircleNotch", size) + "</span></div>";

function notesHtml(c: Ctx): string {
  if (!state) return loadingHtml(c, 20);
  const list = state.notifications;
  if (!list.length) {
    return '<div class="ib-empty"><span class="ib-empty-art" aria-hidden="true">' + c.icon("BellSimpleZ", 30, true) + '<i class="z1">z</i><i class="z2">z</i></span><b>' + c.esc(c.t("ib.empty.title")) + "</b><p>" + c.esc(c.t("ib.empty.text")) + "</p>" +
      '<button type="button" class="ib-btn ghost" data-ibtab="support">' + c.icon("ChatsCircle", 16, "bold") + c.esc(c.t("ib.empty.ask")) + "</button></div>";
  }
  let h = '<ul class="ib-notes">';
  for (let i = 0; i < list.length; i++) h += noteHtml(c, list[i] as Note, i);
  return h + "</ul>";
}

function noteHtml(c: Ctx, n: Note, i: number): string {
  const long = n.body.length > LONG;
  const isOpen = !!openNotes[n.id];
  const isNew = !!fresh[n.id] || !n.read;
  const at = Date.parse(n.createdAt);
  const link = n.link && /^https:\/\//.test(n.link.url) ? n.link : null;
  return '<li class="ib-note k-' + c.esc(n.kind) + (isNew ? " fresh" : "") + '" style="animation-delay:' + Math.min(i, 6) * 50 + 'ms"><span class="ib-note-ic">' + kindIcon(c, n.kind, 18) + '</span><div class="ib-note-main">' +
    '<div class="ib-note-top"><span class="ib-kind">' + c.esc(c.t("ib.kind." + n.kind)) + '</span><time title="' + c.esc(fullTime(at, c.lang())) + '">' + c.esc(relativeTime(at, c.lang())) + "</time>" + (isNew ? '<span class="ib-new">' + c.esc(c.t("ib.new")) + "</span>" : "") + "</div>" +
    '<b class="ib-note-title">' + c.esc(n.title) + '</b><p class="ib-note-body' + (long && !isOpen ? " ql-clamp" : "") + '">' + c.esc(n.body) + "</p>" +
    (long || link ? '<div class="ib-note-foot">' + (long ? '<button type="button" class="ib-more" data-ibmore="' + c.esc(n.id) + '">' + c.esc(c.t(isOpen ? "ib.less" : "ib.more")) + "</button>" : "") +
      (link ? '<button type="button" class="ib-link" data-iblink="' + c.esc(link.url) + '">' + c.esc(link.label || c.t("ib.open")) + " " + c.icon("ArrowSquareOut", 13, "bold") + "</button>" : "") + "</div>" : "") + "</div></li>";
}

// ── support ──────────────────────────────────────────────────────────────────

function day(c: Ctx, iso: string): string {
  const d = new Date(iso);
  const label = d.toDateString() === new Date().toDateString() ? c.t("ib.today")
    : d.toDateString() === new Date(Date.now() - 86400000).toDateString() ? c.t("ib.yesterday")
    : relativeTime(d.getTime(), c.lang()).replace(/,.*$/, "");
  return '<div class="ib-day"><span>' + c.esc(label) + "</span></div>";
}

interface Bubble { author: "user" | "admin"; body: string; at: string; tail: boolean; intro?: boolean; status?: "sending" | "failed" | "sent" | "seen"; image?: { id?: number; url?: string; w: number | null; h: number | null } }

function bubble(c: Ctx, b: Bubble): string {
  const d = new Date(b.at);
  const p = (n: number) => (n < 10 ? "0" : "") + n;
  const im = b.image;
  let pict = "";
  if (im) {
    const url = im.url || (im.id !== undefined ? images[im.id] : "");
    const failed = im.id !== undefined && imageState[im.id] === "failed";
    pict = '<button type="button" class="ib-bpic' + (url ? "" : " wait") + (b.status === "sending" ? " sending" : "") + '" style="height:' + Math.min(320, Math.round(WIDTH * imageRatio(im.w, im.h))) + 'px"' +
      (url ? ' data-ibview="' + c.esc(url) + '"' : " disabled") + ' aria-label="' + c.esc(c.t("ib.image")) + '">' +
      (url ? '<span class="ql-cover" style="background-image:url(' + c.esc(url) + ')"></span>' : failed ? '<span class="ib-bpic-fail">' + c.icon("ImageSquare", 22) + c.esc(c.t("ib.imgFail")) + "</span>" : '<span class="spin ql-spin">' + c.icon("CircleNotch", 20) + "</span>") + "</button>";
  }
  return '<div class="ib-row ' + (b.author === "user" ? "me" : "team") + (b.tail ? " tail" : "") + (b.intro ? " intro" : "") + '">' +
    (b.author === "admin" ? '<span class="ib-av" aria-hidden="true">' + (b.tail ? c.nib(16) : "") + "</span>" : "") +
    '<div class="ib-bubble' + (b.status === "failed" ? " failed" : "") + (im ? " has-pic" : "") + (im && !b.body ? " pic-only" : "") + '">' + pict + (b.body ? '<span class="ib-text">' + c.esc(b.body) + "</span>" : "") +
    (b.intro ? "" : '<span class="ib-meta" title="' + c.esc(fullTime(d.getTime(), c.lang())) + '">' + p(d.getHours()) + ":" + p(d.getMinutes()) +
      (b.status === "sending" ? '<span class="spin ql-spin">' + c.icon("CircleNotch", 11) + "</span>" : b.status === "sent" ? c.icon("Check", 12, "bold") : b.status === "seen" ? '<span class="seen">' + c.icon("Checks", 13, "bold") + "</span>" : "") + "</span>") + "</div></div>";
}

function chatHtml(c: Ctx): string {
  const list = messages || [];
  const now = new Date().toISOString();
  const awake = teamAwake();
  const thread: SupportThread | null = state ? state.support : null;
  const read = thread && thread.teamReadAt ? Date.parse(thread.teamReadAt) : 0;
  let lastMine = -1;
  for (let i = 0; i < list.length; i++) if ((list[i] as SupportMessage).author === "user") lastMine = (list[i] as SupportMessage).id;

  let h = '<div class="ib-chat" id="ql-ibchat"><div class="ib-drop" id="ql-ibdrop" aria-hidden="true"' + (drag ? "" : ' style="display:none"') + ">" + c.icon("ImageSquare", 34, true) + "<b>" + c.esc(c.t("ib.drop")) + "</b></div>" +
    (viewer ? '<div class="ib-viewer" id="ql-ibviewer" role="dialog"><button type="button" class="ib-viewer-x" aria-label="' + c.esc(c.t("pn.close")) + '">' + c.icon("X", 18, "bold") + '</button><img src="' + c.esc(viewer) + '" alt=""></div>' : "") +
    '<div class="ib-agent"><span class="ib-agent-av">' + c.nib(22) + "<i" + (awake ? ' class="on"' : "") + '></i></span><span class="ib-agent-txt"><b>' + c.esc(c.t("ib.team")) + "</b><small>" + c.esc(c.t(awake ? "ib.online" : "ib.offline")) + "</small></span></div>" +
    '<div class="ib-msgs">' + bubble(c, { author: "admin", body: c.t("ib.hello"), at: list.length ? (list[0] as SupportMessage).createdAt : now, tail: true, intro: true });
  if (!messages && !chatFailed) h += loadingHtml(c, 18);
  if (chatFailed) h += '<div class="ib-chat-err">' + c.icon("WarningCircle", 16, "fill") + c.esc(c.t("ib.loadFail")) + "</div>";
  if (messages && !list.length && !pending.length) {
    const topic = (id: string, icon: string) => '<button type="button" class="ib-topic" data-ibtopic="' + id + '">' + icon + c.esc(c.t("ib.topic." + id)) + "</button>";
    h += '<div class="ib-topics"><span>' + c.esc(c.t("ib.topics")) + "</span><div>" + topic("pay", c.icon("CreditCard", 14, "bold")) + topic("bug", c.icon("Bug", 14, "bold")) + topic("idea", c.icon("Lightbulb", 14, "bold")) + topic("help", c.icon("Question", 14, "bold")) + "</div></div>";
  }
  for (let i = 0; i < list.length; i++) {
    const m = list[i] as SupportMessage;
    const prev = list[i - 1];
    const next = list[i + 1];
    h += '<div class="ib-row-wrap">' + (!prev || dayKey(prev.createdAt) !== dayKey(m.createdAt) ? day(c, m.createdAt) : "") +
      bubble(c, { author: m.author, body: m.body, at: m.createdAt, tail: !next || next.author !== m.author, image: m.image ? { id: m.id, w: m.image.w, h: m.image.h } : undefined,
        status: m.author === "user" && m.id === lastMine ? (read >= Date.parse(m.createdAt) ? "seen" : "sent") : undefined }) + "</div>";
  }
  for (let i = 0; i < pending.length; i++) {
    const p = pending[i] as Pending;
    h += '<div class="ib-row-wrap">' + bubble(c, { author: "user", body: p.body, at: now, tail: true, status: p.state, image: p.picture ? { url: p.picture.url, w: p.picture.w, h: p.picture.h } : undefined }) +
      (p.state === "failed" ? '<button type="button" class="ib-retry" data-ibretry="' + p.key + '">' + c.icon("WarningCircle", 13, "fill") + c.esc(p.error || c.t("ib.failed")) + "</button>" : "") + "</div>";
  }
  if (thread && thread.status === "closed" && list.length) h += '<div class="ib-closed">' + c.icon("Checks", 14, "bold") + c.esc(c.t("ib.closed")) + "</div>";
  h += '</div><div class="ib-composer">';
  if (pic || picBusy || picError) {
    h += '<div class="ib-attached">' + (picError
      ? '<span class="ib-pic-err">' + c.icon("WarningCircle", 15, "fill") + c.esc(picError) + '<button type="button" id="ql-iberrx" aria-label="' + c.esc(c.t("pn.close")) + '">' + c.icon("X", 12, "bold") + "</button></span>"
      : picBusy || !pic ? '<span class="ib-pic loading"><span class="spin ql-spin">' + c.icon("CircleNotch", 18) + "</span></span>"
      : '<span class="ib-pic"><img src="' + c.esc(pic.url) + '" alt="" data-ibview="' + c.esc(pic.url) + '"><span class="ib-pic-meta"><b>' + c.esc(c.t("ib.image")) + "</b><small>" + pic.w + "\u00d7" + pic.h + " \u00b7 " + formatBytes(pic.size) + "</small></span>" +
        '<button type="button" class="ib-pic-x" id="ql-ibnopic" aria-label="' + c.esc(c.t("ib.remove")) + '">' + c.icon("X", 12, "bold") + "</button></span>") + "</div>";
  }
  return h + '<label class="ib-clip" title="' + c.esc(c.t("ib.attachHint")) + '">' + c.icon("Paperclip", 19, "bold") + '<input type="file" accept="image/*" class="ib-file" id="ql-ibfile" aria-label="' + c.esc(c.t("ib.attach")) + '"></label>' +
    '<textarea id="ql-ibtext" rows="1" maxlength="' + SUPPORT_MAX + '" placeholder="' + c.esc(c.t(pic ? "ib.captionPh" : "ib.placeholder")) + '">' + c.esc(draft) + "</textarea>" +
    '<button type="button" class="ib-send" id="ql-ibsend"' + (canSend() ? "" : " disabled") + ' aria-label="' + c.esc(c.t("ib.send")) + '">' + c.icon("ArrowUp", 18, "bold") + "</button>" +
    '<small class="ib-hint"><span>' + c.esc(c.t("ib.hint")) + '</span><span id="ql-ibcount">' + counter() + "</span></small></div></div>";
}

const canSend = () => (/\S/.test(draft) || !!pic) && !picBusy;
const counter = () => (draft.length > SUPPORT_MAX * 0.8 ? draft.length + "/" + SUPPORT_MAX : "");

function merge(more: SupportMessage[]): boolean {
  let added = false;
  const list = messages || [];
  for (let i = 0; i < more.length; i++) {
    const m = more[i] as SupportMessage;
    let known = false;
    for (let k = 0; k < list.length; k++) if ((list[k] as SupportMessage).id === m.id) known = true;
    if (!known) {
      list.push(m);
      added = true;
    }
  }
  messages = list;
  return added;
}
function setThread(t: SupportThread) {
  if (state) state = { notifications: state.notifications, unread: state.unread, support: t };
}

/** The conversation: all of it once, then only what is new. */
function loadChat(c: Ctx, first: boolean) {
  if (loadingChat) return;
  loadingChat = true;
  const list = messages || [];
  const after = first || !list.length ? 0 : (list[list.length - 1] as SupportMessage).id;
  c.api<{ messages: SupportMessage[]; thread: SupportThread }>("GET", "me/support" + (after ? "?after=" + after : ""), undefined, (err, res) => {
    loadingChat = false;
    if (!shown || !c.signedIn()) return;
    if (err || !res) {
      if (first) {
        chatFailed = true;
        c.rerenderKeep();
      }
      return;
    }
    const was = JSON.stringify(state ? state.support : null);
    if (first) messages = [];
    const added = merge(res.messages);
    setThread(res.thread);
    chatFailed = false;
    if (res.thread.unread > 0) {
      c.api<{ thread: SupportThread }>("POST", "me/support/read", undefined, (e, r) => {
        if (e || !r) return;
        setThread(r.thread);
        c.rerenderKeep();
      });
    }
    if (first || added || was !== JSON.stringify(res.thread)) c.rerenderKeep();
  });
}

function loadImages(c: Ctx) {
  const list = messages || [];
  for (let i = 0; i < list.length; i++) {
    const m = list[i] as SupportMessage;
    if (!m.image || images[m.id] || imageState[m.id]) continue;
    imageState[m.id] = "wait";
    c.blobUrl("me/support/images/" + m.id, (url) => {
      if (url) images[m.id] = url;
      else imageState[m.id] = "failed";
      if (shown) c.rerenderKeep();
    });
  }
}

function attach(c: Ctx, file: File | null) {
  if (!file) return;
  picError = "";
  picBusy = true;
  c.rerender();
  preparePicture(file).then((p) => {
    dropPic();
    pic = p;
    picBusy = false;
    c.rerender();
    focusBox();
  }, (e: { kind?: string }) => {
    picBusy = false;
    picError = e && e.kind === "big" ? c.t("ib.imgBig", { mb: IMAGE_MAX_MB }) : c.t("ib.imgBad");
    c.rerender();
  });
}
function dropPic() {
  if (pic) URL.revokeObjectURL(pic.url);
  pic = null;
}
function focusBox() {
  const el = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
  if (!el) return;
  el.focus();
  el.setSelectionRange(el.value.length, el.value.length);
}

function deliver(c: Ctx, p: Pending) {
  p.state = "sending";
  p.error = undefined;
  c.rerender();
  const body: { text: string; image?: { data: string; w: number; h: number } } = { text: p.body };
  if (p.picture) body.image = { data: p.picture.data, w: p.picture.w, h: p.picture.h };
  c.api<{ message: SupportMessage; thread: SupportThread }>("POST", "me/support", body, (err, res) => {
    if (err || !res) {
      p.state = "failed";
      p.error = err ? err.message : undefined;
      return c.rerenderKeep();
    }
    if (p.picture && res.message.image) images[res.message.id] = p.picture.url;
    merge([res.message]);
    setThread(res.thread);
    pending = pending.filter((x) => x !== p);
    c.rerenderKeep();
  });
}

function send(c: Ctx) {
  if (!canSend()) return;
  const p: Pending = { key: "p" + Date.now(), body: draft.replace(/^\s+|\s+$/g, ""), picture: pic, state: "sending" };
  pending.push(p);
  draft = "";
  pic = null;
  picError = "";
  const box = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
  if (box) box.value = "";
  deliver(c, p);
  focusBox();
}

export function bindInbox(c: Ctx) {
  c.onEach("data-ibtab", (v) => {
    openInbox(v === "support" ? "support" : "notes");
    c.rerender();
  });
  c.on("ql-go-login", "click", () => c.openAccount());
  if (poller !== null && tab !== "support") {
    window.clearInterval(poller);
    poller = null;
  }
  if (!c.signedIn()) return;
  if (tab === "notes") return bindNotes(c);

  if (!messages && !chatFailed) loadChat(c, true);
  if (poller === null) poller = window.setInterval(() => { if (!document.hidden) loadChat(c, !messages); }, POLL_MS);
  loadImages(c);
  const total = (messages ? messages.length : 0) + pending.length;
  if (messages && total !== count) {
    count = total;
    window.scrollTo(0, document.documentElement.scrollHeight);
  }
  c.onEach("data-ibtopic", (k) => {
    draft = c.t("ib.topic." + k + ".text");
    c.rerender();
    focusBox();
  });
  c.onEach("data-ibretry", (k) => {
    for (let i = 0; i < pending.length; i++) if ((pending[i] as Pending).key === k) deliver(c, pending[i] as Pending);
  });
  c.onEach("data-ibview", (url) => {
    viewer = url;
    c.rerenderKeep();
  });
  const view = document.getElementById("ql-ibviewer");
  if (view) view.addEventListener("click", (e) => {
    if ((e.target as Element).tagName === "IMG") return;
    viewer = null;
    c.rerenderKeep();
  });
  const file = document.getElementById("ql-ibfile") as HTMLInputElement | null;
  if (file) file.addEventListener("change", () => attach(c, (file.files && file.files[0]) || null));
  c.on("ql-iberrx", "click", () => {
    picError = "";
    c.rerender();
  });
  c.on("ql-ibnopic", "click", () => {
    dropPic();
    c.rerender();
  });
  c.on("ql-ibsend", "click", () => send(c));

  const box = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
  if (box) {
    // The textarea grows with the text, up to a point.
    const grow = () => {
      box.style.height = "auto";
      box.style.height = Math.max(44, Math.min(box.scrollHeight + 2, 140)) + "px";
    };
    grow();
    box.addEventListener("input", () => {
      draft = box.value;
      grow();
      const btn = document.getElementById("ql-ibsend") as HTMLButtonElement | null;
      if (btn) btn.disabled = !canSend();
      const n = document.getElementById("ql-ibcount");
      if (n) {
        n.innerHTML = counter();
        n.className = draft.length >= SUPPORT_MAX ? "over" : "";
      }
    });
    box.addEventListener("keydown", (e) => {
      if (e.keyCode !== 13 || e.shiftKey) return;
      e.preventDefault();
      send(c);
    });
    // A pasted picture (Internet Explorer keeps it on window.clipboardData).
    box.addEventListener("paste", (e) => {
      const data = (e as ClipboardEvent).clipboardData || (window as unknown as { clipboardData?: DataTransfer }).clipboardData;
      const f = data ? pictureIn(data.files) : null;
      if (!f) return;
      e.preventDefault();
      attach(c, f);
    });
  }
  const chat = document.getElementById("ql-ibchat");
  if (chat) {
    const over = (e: DragEvent, on: boolean) => {
      const types = e.dataTransfer ? e.dataTransfer.types : null;
      let files = false;
      if (types) for (let i = 0; i < types.length; i++) if (types[i] === "Files") files = true;
      if (!files) return;
      e.preventDefault();
      drag = on;
      const el = document.getElementById("ql-ibdrop");
      if (el) el.style.display = on ? "" : "none";
    };
    chat.addEventListener("dragenter", (e) => over(e, true));
    chat.addEventListener("dragover", (e) => over(e, true));
    chat.addEventListener("dragleave", (e) => { if (e.target === chat) over(e, false); });
    chat.addEventListener("drop", (e) => {
      e.preventDefault();
      drag = false;
      const list = e.dataTransfer ? e.dataTransfer.files : null;
      const f = pictureIn(list);
      if (f) return attach(c, f);
      if (list && list.length) picError = c.t("ib.imgBad");
      c.rerender();
    });
  }
}

/** Seeing the list reads it (before it is drawn); the cards stay marked "new" while it is open. */
function readNotes() {
  if (!state) return;
  for (let i = 0; i < state.notifications.length; i++) {
    const n = state.notifications[i] as Note;
    if (n.read) continue;
    justRead = true;
    fresh[n.id] = true;
    n.read = true;
  }
  if (state.unread) justRead = true;
  state.unread = 0;
}

/** Four lines of a long text, ending in "\u2026" (the main app's -webkit-line-clamp, which IE11 lacks). */
function clampNotes() {
  const els = document.querySelectorAll(".ib-note-body.ql-clamp");
  for (let i = 0; i < els.length; i++) {
    const el = els[i] as HTMLElement;
    const text = el.textContent || "";
    const max = Math.ceil(4 * 13 * 1.55) + 1;
    if (el.offsetHeight <= max) continue;
    let lo = 0;
    let hi = text.length;
    while (hi - lo > 1) {
      const mid = (lo + hi) >> 1;
      el.textContent = text.slice(0, mid) + "\u2026";
      if (el.offsetHeight <= max) lo = mid;
      else hi = mid;
    }
    el.textContent = text.slice(0, lo).replace(/\s+$/, "") + "\u2026";
  }
}

function bindNotes(c: Ctx) {
  if (!state) {
    pollInbox(c);
    return;
  }
  c.onEach("data-ibmore", (id) => {
    openNotes[id] = !openNotes[id];
    c.rerenderKeep();
  });
  c.onEach("data-iblink", (url) => c.openLink(url));
  clampNotes();
  if (!justRead) return;
  justRead = false;
  c.api("POST", "me/notifications/read", { all: true }, () => undefined);
  c.refreshHeader();
}

export function resetInbox() {
  closeInbox();
  tab = "notes";
  state = null;
  toast = null;
  messages = null;
  pending = [];
  chatFailed = false;
  draft = "";
  pic = null;
  picError = "";
  images = {};
  imageState = {};
}

// Pictures fill their frame: IE11 has no object-fit. The composer sticks by itself where it can.
export const INBOX_CSS = [
  ".ql-cover{display:block;width:100%;height:100%;background:center/cover no-repeat}",
  ".k-update .ib-note-ic,.k-update .ib-toast-ic{background:#c6f432}.ib-composer > .ib-send{margin-right:0}.ib-msgs{padding-bottom:18px}",
  ".ib-bpic{display:block}.ib-bpic.wait{text-align:center}.ib-bpic .ql-spin,.ib-bpic-fail{margin-top:24%}",
  ".ib-bpic.sending .ql-cover{opacity:.6}",
  ".ql-spin{display:inline-block;line-height:0}",
].join("");
