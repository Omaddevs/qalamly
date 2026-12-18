// The inbox in the lite pane, like the main app's (src/modules/inbox): the team's notifications
// and the support conversation, with pictures both ways. Opened from the bell in the header.

import type { Ctx } from "./kit";

interface Note { id: string; kind: string; title: string; body: string; link: { url: string; label: string | null } | null; createdAt: string; read: boolean }
interface Thread { status: "open" | "closed"; unread: number; teamReadAt: string | null }
interface Msg { id: number; author: "user" | "admin"; body: string; createdAt: string; image: { mime: string; w: number | null; h: number | null } | null }

const MAX_MB = 8;
let tab: "notes" | "support" = "notes";
let notes: Note[] = [];
let unread = 0;
let supportUnread = 0;
let msgs: Msg[] = [];
let thread: Thread | null = null;
let loaded = false;
let loading = false;
let failed = false;
let sending = false;
let draft = "";
let picture: { name: string; data: string; w: number; h: number } | null = null;
let error = "";
const images: Record<number, string> = {};

/** The bell's number: unread notifications and the team's unread answers. */
export function inboxBadge(): number {
  return unread + supportUnread;
}

/** One look at the inbox (on start and now and then), for the bell. */
export function pollInbox(c: Ctx) {
  if (!c.signedIn()) return;
  c.api<{ notifications: Note[]; unread: number; support: Thread }>("GET", "me/inbox", undefined, (err, res) => {
    if (err || !res) return;
    const before = inboxBadge();
    notes = res.notifications || [];
    unread = res.unread || 0;
    supportUnread = res.support ? res.support.unread || 0 : 0;
    thread = res.support || thread;
    if (inboxBadge() !== before) c.rerenderKeep();
  });
}

function day(iso: string, c: Ctx): string {
  const d = new Date(iso);
  if (isNaN(d.getTime())) return "";
  const p = (n: number) => (n < 10 ? "0" : "") + n;
  const today = new Date();
  const same = d.getFullYear() === today.getFullYear() && d.getMonth() === today.getMonth() && d.getDate() === today.getDate();
  return (same ? c.t("ib.today") + " " : p(d.getDate()) + "." + p(d.getMonth() + 1) + " ") + p(d.getHours()) + ":" + p(d.getMinutes());
}

function loadSupport(c: Ctx) {
  const after = msgs.length ? (msgs[msgs.length - 1] as Msg).id : 0;
  c.api<{ messages: Msg[]; thread: Thread }>("GET", "me/support" + (after ? "?after=" + after : ""), undefined, (err, res) => {
    loading = false;
    if (err || !res) {
      failed = true;
      return c.rerender();
    }
    for (let i = 0; i < res.messages.length; i++) msgs.push(res.messages[i] as Msg);
    thread = res.thread;
    loaded = true;
    if (thread && thread.unread) {
      supportUnread = 0;
      c.api("POST", "me/support/read", {}, () => undefined);
    }
    c.rerender();
    const box = document.getElementById("ql-ibmsgs");
    if (box) box.scrollTop = box.scrollHeight;
  });
}

export function inboxView(c: Ctx): string {
  let h = c.hero("Bell", "ib.eyebrow", "ib.title", "ib.titleEm", "ib.sub");
  if (!c.signedIn()) {
    return h + '<div class="ql-card"><b>' + c.esc(c.t("ib.signIn.title")) + '</b><p class="ql-small">' + c.esc(c.t("ib.signIn.text")) + "</p>" +
      '<button class="ql-btn" id="ql-go-login" type="button">' + c.icon("SignIn", 15) + c.esc(c.t("ib.signIn.go")) + "</button></div>";
  }
  h += '<div class="ql-card"><span class="ql-seg ql-seg-wide"><a data-ibtab="notes"' + (tab === "notes" ? ' class="on"' : "") + ">" + c.esc(c.t("ib.tab.notes")) + (unread ? " (" + unread + ")" : "") + "</a>" +
    '<a data-ibtab="support"' + (tab === "support" ? ' class="on"' : "") + ">" + c.esc(c.t("ib.tab.support")) + (supportUnread ? " (" + supportUnread + ")" : "") + "</a></span>";
  if (tab === "notes") {
    if (!notes.length) {
      return h + '<div class="ql-empty"><b>' + c.esc(c.t("ib.empty.title")) + '</b><p class="ql-small">' + c.esc(c.t("ib.empty.text")) + "</p>" +
        '<button class="ql-btn sec" data-ibtab="support" type="button">' + c.esc(c.t("ib.empty.ask")) + "</button></div></div>";
    }
    h += '<ul class="ql-notes">';
    for (let i = 0; i < notes.length; i++) {
      const n = notes[i] as Note;
      h += '<li class="ql-note ' + c.esc(n.kind) + (n.read ? "" : " new") + '"><span class="ql-kind">' + c.esc(c.t("ib.kind." + n.kind)) + "</span>" +
        (n.read ? "" : ' <span class="ql-small"><b>' + c.esc(c.t("ib.new")) + "</b></span>") + '<span class="ql-small" style="float:right">' + c.esc(day(n.createdAt, c)) + "</span>" +
        "<h4>" + c.esc(n.title) + '</h4><p style="white-space:pre-wrap">' + c.esc(n.body) + "</p>" +
        (n.link && /^https:\/\//.test(n.link.url) ? '<a class="ql-btn sec" href="' + c.esc(n.link.url) + '" target="_blank">' + c.esc(n.link.label || c.t("ib.open")) + "</a>" : "") + "</li>";
    }
    return h + "</ul></div>";
  }
  // support
  if (!loaded) {
    if (!loading && !failed) {
      loading = true;
      loadSupport(c);
    }
    return h + '<p class="ql-status' + (failed ? " err" : "") + '">' + c.esc(c.t(failed ? "ib.loadFail" : "bl.loading")) + "</p></div>";
  }
  h += '<div class="ql-team">' + c.icon("ChatCircleDots", 16) + "<b>" + c.esc(c.t("ib.team")) + "</b></div>" +
    '<div class="ql-chatbox" id="ql-ibmsgs"><div class="ql-msg assistant">' + c.esc(c.t("ib.hello")) + "</div>";
  for (let i = 0; i < msgs.length; i++) {
    const m = msgs[i] as Msg;
    h += '<div class="ql-msg ' + (m.author === "user" ? "user" : "assistant") + '">' +
      (m.image ? (images[m.id] ? '<img class="ql-pic" src="' + images[m.id] + '" alt="">' : '<span class="ql-small" data-ibimg="' + m.id + '">' + c.icon("Image", 14) + " " + c.esc(c.t("ib.image")) + "</span>") + (m.body ? "<br>" : "") : "") +
      c.esc(m.body) + '<span class="ql-time">' + c.esc(day(m.createdAt, c)) +
      (m.author === "user" && thread && thread.teamReadAt && thread.teamReadAt >= m.createdAt ? " · " + c.esc(c.t("ib.seen")) : "") + "</span></div>";
  }
  h += "</div>";
  if (thread && thread.status === "closed") h += '<p class="ql-small">' + c.esc(c.t("ib.closed")) + "</p>";
  if (!msgs.length) {
    h += '<p class="ql-small" style="margin:8px 2px 4px">' + c.esc(c.t("ib.topics")) + "</p><div>";
    const topics = ["pay", "bug", "idea", "help"];
    for (let i = 0; i < topics.length; i++) h += '<button class="ql-chip sm" type="button" data-ibtopic="' + topics[i] + '">' + c.esc(c.t("ib.topic." + topics[i])) + "</button>";
    h += "</div>";
  }
  h += '<div class="ql-composer" style="margin-top:10px"><div class="ql-composer-in"><textarea id="ql-ibtext" maxlength="2000" placeholder="' + c.esc(c.t("ib.placeholder")) + '">' + c.esc(draft) + "</textarea>" +
    (picture ? '<p class="ql-small">' + c.icon("Image", 13) + " " + c.esc(picture.name) + ' <a id="ql-ibnopic" style="cursor:pointer;text-decoration:underline">' + c.esc(c.t("ib.remove")) + "</a></p>" : "") +
    '<div class="ql-tools"><label class="ql-attach" title="' + c.esc(c.t("ib.attach")) + '">' + c.icon("Paperclip", 16) + '<input type="file" id="ql-ibfile" accept="image/png,image/jpeg"></label><span class="ql-sp"></span>' +
    '<button class="ql-btn send" id="ql-ibsend" type="button"' + (sending ? " disabled" : "") + ">" + c.icon("PaperPlaneRight", 16) + c.esc(c.t(sending ? "ib.sending" : "ib.send")) + "</button></div></div></div>" +
    '<div class="ql-status' + (error ? " err" : "") + '" id="ql-st">' + c.esc(error) + "</div>";
  return h + "</div>";
}

function pick(c: Ctx, input: HTMLInputElement) {
  error = "";
  const f = input.files && input.files[0];
  if (!f) return;
  if (!/^image\/(png|jpeg)$/.test(f.type)) {
    error = c.t("ib.imgBad");
    return c.rerender();
  }
  if (f.size > MAX_MB * 1024 * 1024) {
    error = c.t("ib.imgBig", { mb: MAX_MB });
    return c.rerender();
  }
  const reader = new FileReader();
  reader.onload = () => {
    const url = String(reader.result || "");
    const img = new Image();
    img.onload = () => {
      picture = { name: f.name, data: url.slice(url.indexOf("base64,") + 7), w: img.width, h: img.height };
      c.rerender();
    };
    img.onerror = () => {
      error = c.t("ib.imgBad");
      c.rerender();
    };
    img.src = url;
  };
  reader.readAsDataURL(f);
}

function send(c: Ctx) {
  const el = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
  draft = el ? el.value : draft;
  const text = draft.replace(/^\s+|\s+$/g, "");
  if ((!text && !picture) || sending) return;
  sending = true;
  error = "";
  c.rerender();
  const body: { text: string; image?: { data: string; w: number; h: number } } = { text };
  if (picture) body.image = { data: picture.data, w: picture.w, h: picture.h };
  c.api<{ message: Msg; thread: Thread }>("POST", "me/support", body, (err, res) => {
    sending = false;
    if (err || !res) {
      error = err ? c.errorText(err) : c.t("ib.failed");
      return c.rerender();
    }
    msgs.push(res.message);
    thread = res.thread;
    draft = "";
    picture = null;
    c.rerender();
    const box = document.getElementById("ql-ibmsgs");
    if (box) box.scrollTop = box.scrollHeight;
  });
}

export function bindInbox(c: Ctx) {
  c.onEach("data-ibtab", (v) => {
    tab = v === "support" ? "support" : "notes";
    if (tab === "support") loaded = false;
    c.rerender();
  });
  c.on("ql-go-login", "click", () => c.openAccount());
  // Opening the notifications reads them.
  if (tab === "notes" && unread) {
    unread = 0;
    c.api("POST", "me/notifications/read", { all: true }, () => undefined);
  }
  c.onEach("data-ibtopic", (k) => {
    draft = c.t("ib.topic." + k + ".text");
    c.rerender();
    const el = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
    if (el) el.focus();
  });
  c.onEach("data-ibimg", (id) => {
    c.blobUrl("me/support/images/" + id, (url) => {
      if (url) {
        images[Number(id)] = url;
        c.rerender();
      }
    });
  });
  const file = document.getElementById("ql-ibfile") as HTMLInputElement | null;
  if (file) file.addEventListener("change", () => {
    const el = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
    if (el) draft = el.value;
    pick(c, file);
  });
  c.on("ql-ibnopic", "click", () => {
    picture = null;
    c.rerender();
  });
  c.on("ql-ibsend", "click", () => send(c));
  const ta = document.getElementById("ql-ibtext") as HTMLTextAreaElement | null;
  if (ta) ta.addEventListener("keydown", (e) => {
    const k = e as KeyboardEvent;
    if (k.keyCode === 13 && !k.shiftKey) {
      k.preventDefault();
      send(c);
    }
  });
  // Pictures already fetched show at once; the rest on a click, so a long conversation stays light.
  const box = document.getElementById("ql-ibmsgs");
  if (box && tab === "support") box.scrollTop = box.scrollHeight;
}

export function resetInbox() {
  notes = [];
  unread = 0;
  supportUnread = 0;
  msgs = [];
  thread = null;
  loaded = false;
  failed = false;
  draft = "";
  picture = null;
}
