// History in the lite pane: the account's copy on the server (backend/src/me/history.ts), the same
// the main app keeps in step on every device. Office 2016's Internet Explorer has no IndexedDB
// worth trusting, so the lite pane keeps nothing of its own: it reads the server's list, and puts
// its own chats and results there, in the main app's shapes (src/services/history/store.ts).

import type { Ctx } from "./kit";
import { mdToHtml, mdToText } from "./md";

interface Message { id?: string; role: "user" | "assistant"; text: string }
interface ChatData { id: string; app: string; title: string; createdAt: number; updatedAt: number; rev?: number; pinned?: boolean; messages: Message[] }
interface ActivityData { id: string; app: string; kind: string; label: string; input?: string; output: string; note?: string; summary?: boolean; at: number }
interface Item { id: string; kind: "chat" | "activity"; app: string; rev: number; deleted?: boolean; data?: Record<string, unknown> }

let items: Record<string, Item> = {};
let cursor = 0;
let loaded = false;
let loading = false;
let syncOff = false;
let failed = false;
let tab: "chats" | "activity" = "chats";
let open: string | null = null;
let query = "";
/** The delete button was pressed once: the second press deletes (Office add-ins have no confirm()). */
let confirming = false;

function randomId(): string {
  const chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
  let s = "";
  for (let i = 0; i < 16; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}
export const newId = randomId;

function put(c: Ctx, item: Item) {
  if (!c.signedIn() || syncOff) return;
  items[item.id] = item;
  c.api("PUT", "me/history/items", { items: [item] }, (err) => {
    if (err && err.code === "HISTORY_SYNC_OFF") syncOff = true;
  });
}

/** A result to keep: translate, writer, translit, formula, cellsTranslate (the main app's kinds). */
export function logActivity(c: Ctx, kind: string, label: string, input: string, output: string, note?: string) {
  if (!output) return;
  const at = Date.now();
  const data: ActivityData = { id: randomId(), app: c.app(), kind, label, input: input.slice(0, 20000), output: output.slice(0, 40000), at };
  if (note) data.note = note;
  put(c, { id: data.id, kind: "activity", app: c.app(), rev: at, data: data as unknown as Record<string, unknown> });
}

/** The chat as it stands, after each answer. */
export function saveChat(c: Ctx, id: string, createdAt: number, messages: Message[]) {
  if (!messages.length) return;
  const now = Date.now();
  const first = (messages[0] as Message).text.replace(/\s+/g, " ");
  const data: ChatData = {
    id, app: c.app(), title: first.length > 60 ? first.slice(0, 57) + "…" : first, createdAt, updatedAt: now, rev: now,
    messages: messages.map((m, i) => ({ id: id + "-" + i, role: m.role, text: m.text })),
  };
  const old = items[id];
  if (old && old.data) {
    const o = old.data as unknown as ChatData;
    if (o.title) data.title = o.title;
    if (o.pinned) data.pinned = true;
  }
  put(c, { id, kind: "chat", app: c.app(), rev: now, data: data as unknown as Record<string, unknown> });
}

function load(c: Ctx) {
  if (loading) return;
  loading = true;
  failed = false;
  c.api<{ items: Item[]; cursor: number; more: boolean }>("GET", "me/history?since=" + cursor, undefined, (err, res) => {
    if (err || !res) {
      loading = false;
      if (err && err.code === "HISTORY_SYNC_OFF") syncOff = true;
      else failed = true;
      return c.rerender();
    }
    for (let i = 0; i < res.items.length; i++) {
      const it = res.items[i] as Item;
      if (it.deleted) delete items[it.id];
      else items[it.id] = it;
    }
    cursor = res.cursor;
    loading = false;
    if (res.more) return load(c);
    loaded = true;
    c.rerender();
  });
}

function list(c: Ctx, kind: "chat" | "activity"): Item[] {
  const out: Item[] = [];
  const q = query.replace(/^\s+|\s+$/g, "").toLowerCase();
  for (const id in items) {
    if (!Object.prototype.hasOwnProperty.call(items, id)) continue;
    const it = items[id] as Item;
    if (it.kind !== kind || !it.data || (it.app !== c.app() && it.app !== "web")) continue;
    if (q) {
      const d = it.data as Record<string, unknown>;
      const hay = (String(d.title || "") + " " + String(d.label || "") + " " + String(d.input || "") + " " + String(d.output || "")).toLowerCase();
      if (hay.indexOf(q) < 0 && !(kind === "chat" && JSON.stringify(d.messages || "").toLowerCase().indexOf(q) >= 0)) continue;
    }
    out.push(it);
  }
  out.sort((a, b) => {
    const pa = a.kind === "chat" && (a.data as unknown as ChatData).pinned ? 1 : 0;
    const pb = b.kind === "chat" && (b.data as unknown as ChatData).pinned ? 1 : 0;
    return pb - pa || b.rev - a.rev;
  });
  return out;
}

function group(at: number): string {
  const day = (t: number) => {
    const d = new Date(t);
    return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  };
  const days = Math.round((day(Date.now()) - day(at)) / 86400000);
  return days <= 0 ? "today" : days === 1 ? "yesterday" : days < 7 ? "week" : days < 30 ? "month" : "older";
}
function time(at: number): string {
  const d = new Date(at);
  const p = (n: number) => (n < 10 ? "0" : "") + n;
  return group(at) === "today" || group(at) === "yesterday" ? p(d.getHours()) + ":" + p(d.getMinutes()) : p(d.getDate()) + "." + p(d.getMonth() + 1) + "." + d.getFullYear();
}

export function historyView(c: Ctx): string {
  let h = c.hero("ClockCounterClockwise", "nav.history", "hist.title", "", "hist.sub");
  if (!c.signedIn()) return h + '<div class="ql-card"><p class="ql-sub" style="margin:4px">' + c.esc(c.t("hist.signIn")) + "</p></div>" + c.needLogin();
  if (syncOff) {
    return h + '<div class="ql-card"><b>' + c.esc(c.t("hist.sync.offerTitle")) + '</b><p class="ql-small">' + c.esc(c.t("hist.sync.offerText")) + "</p>" +
      '<button class="ql-btn" id="ql-hon" type="button">' + c.esc(c.t("hist.sync.turnOn")) + "</button></div>";
  }
  if (!loaded) {
    if (!loading && !failed) load(c);
    return h + '<div class="ql-card">' + (failed ? '<p class="ql-status err">' + c.esc(c.t("hist.sync.failed")) + '</p><button class="ql-btn sec" id="ql-hretry" type="button">' + c.esc(c.t("bl.retry")) + "</button>"
      : '<p class="ql-status">' + c.esc(c.t("bl.loading")) + "</p>") + "</div>";
  }
  if (open && items[open]) return h + detail(c, items[open] as Item);
  h += '<div class="ql-card"><span class="ql-seg ql-seg-wide"><a data-htab="chats"' + (tab === "chats" ? ' class="on"' : "") + ">" + c.esc(c.t("hist.tab.chats")) + "</a>" +
    '<a data-htab="activity"' + (tab === "activity" ? ' class="on"' : "") + ">" + c.esc(c.t("hist.tab.activity")) + "</a></span>" +
    '<input type="text" id="ql-hq" placeholder="' + c.esc(c.t(tab === "chats" ? "hist.searchChats" : "hist.searchActivity")) + '" value="' + c.esc(query) + '">';
  const rows = list(c, tab === "chats" ? "chat" : "activity");
  if (!rows.length) {
    const empty = query ? ["hist.noMatch", "hist.noMatchText"] : tab === "chats" ? ["hist.emptyChats", "hist.emptyChatsText"] : ["hist.emptyActivity", c.app() === "excel" ? "hist.emptyActivityTextX" : "hist.emptyActivityText"];
    return h + '<div class="ql-empty"><b>' + c.esc(c.t(empty[0] as string)) + '</b><p class="ql-small">' + c.esc(c.t(empty[1] as string)) + "</p></div></div>";
  }
  let last = "";
  h += '<ul class="ql-hist">';
  for (let i = 0; i < rows.length && i < 200; i++) {
    const it = rows[i] as Item;
    const d = it.data as Record<string, unknown>;
    const g = it.kind === "chat" && d.pinned ? "pinned" : group(it.rev);
    if (g !== last) {
      h += '<li class="ql-hist-g">' + c.esc(c.t("hist.group." + g)) + "</li>";
      last = g;
    }
    const title = it.kind === "chat" ? String(d.title || "") : c.t("hist.kind." + String(d.kind || "")) + " · " + String(d.label || "");
    const sub = it.kind === "chat" ? c.t("hist.turns", { count: Math.ceil(((d.messages as unknown[]) || []).length / 2) }) : String(d.output || "").slice(0, 90);
    h += '<li class="ql-hist-i" data-hopen="' + c.esc(it.id) + '"><span class="ql-hist-t"><b>' + c.esc(title) + '</b><br><span class="ql-small">' + c.esc(sub) + "</span></span>" +
      '<span class="ql-small">' + c.esc(time(it.rev)) + "</span></li>";
  }
  return h + "</ul><p class=\"ql-small\">" + c.esc(c.t("hist.privateSynced")) + "</p></div>";
}

function detail(c: Ctx, it: Item): string {
  const d = it.data as Record<string, unknown>;
  let h = '<div class="ql-card"><div class="ql-pay-head"><button class="ql-btn sec" id="ql-hback" type="button">' + c.icon("ArrowLeft", 14) + "</button><b>" +
    c.esc(it.kind === "chat" ? String(d.title || "") : c.t("hist.kind." + String(d.kind || "")) + " · " + String(d.label || "")) + "</b></div>";
  if (it.kind === "chat") {
    const ms = (d.messages as Message[]) || [];
    for (let i = 0; i < ms.length; i++) {
      const m = ms[i] as Message;
      h += '<div class="ql-msg ' + m.role + '"><b>' + c.esc(m.role === "user" ? c.t("you") : c.t("ai")) + "</b>" +
        (m.role === "assistant" ? '<div class="ql-md">' + mdToHtml(m.text) + "</div>" : c.esc(m.text)) + "</div>";
    }
    h += '<button class="ql-btn" id="ql-hcont" type="button">' + c.icon("ChatCircleDots", 15) + c.esc(c.t("hist.continue")) + "</button>";
  } else {
    if (d.input) h += '<span class="ql-cap">' + c.esc(c.t("hist.input")) + '</span><div class="ql-out ql-in">' + c.esc(String(d.input)) + "</div>";
    h += '<span class="ql-cap" style="margin-top:10px">' + c.esc(c.t("hist.output")) + '</span><div class="ql-out ql-md">' + mdToHtml(String(d.output || "")) + "</div>";
    if (d.note) h += '<p class="ql-small">' + c.esc(String(d.note)) + "</p>";
    if (!d.summary) {
      h += '<button class="ql-btn sec" id="ql-hput" type="button">' + c.icon("ArrowRight", 13) + c.esc(c.t(c.app() === "excel" ? "hist.toCell" : "common.insert")) + "</button>" +
        '<button class="ql-btn sec" id="ql-hcopy" type="button">' + c.icon("Copy", 13) + c.esc(c.t("common.copy")) + "</button>";
    }
  }
  h += '<button class="ql-btn sec' + (confirming ? " danger" : "") + '" id="ql-hdel" type="button">' + c.icon("Trash", 13) +
    c.esc(confirming ? c.t(it.kind === "chat" ? "hist.deleteAsk" : "hist.delete") + (it.kind === "chat" ? "" : "?") : c.t("hist.delete")) + "</button>";
  return h + '<div class="ql-status" id="ql-st"></div></div>';
}

export function bindHistory(c: Ctx) {
  c.on("ql-hretry", "click", () => load(c));
  c.on("ql-hon", "click", () => {
    c.api("PUT", "me/history/settings", { sync: true }, (err) => {
      if (!err) {
        syncOff = false;
        loaded = false;
        cursor = 0;
        items = {};
      }
      c.rerender();
    });
  });
  c.onEach("data-htab", (v) => {
    tab = v === "activity" ? "activity" : "chats";
    c.rerender();
  });
  const hq = document.getElementById("ql-hq") as HTMLInputElement | null;
  if (hq) {
    hq.addEventListener("keyup", () => {
      if (hq.value === query) return;
      query = hq.value;
      c.rerender();
      const again = document.getElementById("ql-hq") as HTMLInputElement | null;
      if (again) {
        again.focus();
        again.setSelectionRange(again.value.length, again.value.length);
      }
    });
  }
  c.onEach("data-hopen", (id) => {
    open = id;
    confirming = false;
    c.rerender();
  });
  c.on("ql-hback", "click", () => {
    open = null;
    confirming = false;
    c.rerender();
  });
  const it = open ? items[open] : undefined;
  if (!it || !it.data) return;
  const d = it.data as Record<string, unknown>;
  c.on("ql-hcont", "click", () => {
    const ms = ((d.messages as Message[]) || []).map((m) => ({ role: m.role, text: m.text }));
    open = null;
    c.openChat(it.id, Number(d.createdAt) || it.rev, ms);
  });
  const out = String(d.output || "");
  c.on("ql-hput", "click", () => {
    const done = (err: string | null) => c.status("ql-st", err ? c.t("errOffice", { m: err }) : c.t(c.app() === "excel" ? "insertedX" : "inserted"), err ? "err" : "ok");
    if (c.app() === "excel") c.writeText(mdToText(out), done);
    else c.writeHtml(mdToHtml(out), done);
  });
  c.on("ql-hcopy", "click", () => c.status("ql-st", c.copyText(mdToText(out)) ? c.t("copied") : c.t("errGeneric"), "ok"));
  c.on("ql-hdel", "click", () => {
    if (!confirming) {
      confirming = true;
      return c.rerender();
    }
    confirming = false;
    delete items[it.id];
    open = null;
    c.api("PUT", "me/history/items", { items: [{ id: it.id, kind: it.kind, app: it.app, rev: Date.now(), deleted: true }] }, () => undefined);
    c.rerender();
  });
}

/** Signed out: forget the list. */
export function resetHistory() {
  items = {};
  cursor = 0;
  loaded = false;
  syncOff = false;
  failed = false;
  open = null;
  query = "";
}

/** Come back to the list fresh next time (other devices may have added to it). */
export function refreshHistory() {
  open = null;
  if (loaded) {
    loaded = false;
  }
}
