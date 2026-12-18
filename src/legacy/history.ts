// History in the lite pane: the account's copy on the server (backend/src/me/history.ts), the same
// the main app keeps in step on every device. Office 2016's Internet Explorer has no IndexedDB
// worth trusting, so the lite pane keeps nothing of its own: it reads the server's list, and puts
// its own chats and results there, in the main app's shapes (src/services/history/store.ts).

import { chatSearchText, groupByDay, matchesQuery, plainSnippet } from "../services/history/list";
import { fullTime, relativeTime } from "../modules/history/time";
import type { Ctx } from "./kit";
import { mdToWordHtml } from "./md";
import { mdView } from "./mdview";
import { bindPickers, moreMenu } from "./ui";

interface Message { id?: string; role: "user" | "assistant"; text: string; actions?: unknown[]; excelActions?: unknown[]; droppedFiles?: string[]; atts?: Array<{ name: string }> }
interface ChatData { id: string; app: string; title: string; createdAt: number; updatedAt: number; rev?: number; pinned?: boolean; renamed?: boolean; messages: Message[] }
interface ActivityData { id: string; app: string; kind: string; label: string; input?: string; output: string; note?: string; summary?: boolean; at: number }
interface Item { id: string; kind: "chat" | "activity"; app: string; rev: number; deleted?: boolean; data?: Record<string, unknown> }

let items: Record<string, Item> = {};
let cursor = 0;
let loaded = false;
let loading = false;
let syncOff = false;
let failed = false;
let tab: "chats" | "activity" = "chats";
let query = "";
let filter = "all";
/** The activity rows shown in full. */
let opened: Record<string, boolean> = {};
/** The chat being renamed, and the one asked about before deleting. */
let renaming: string | null = null;
let deleting: string | null = null;
/** "Delete everything?" or "turn sync off?" is being asked. */
let asking: "clear" | "sync" | null = null;
let lastSync = 0;
let syncBusy = false;
let flash: { id: string; ok: boolean; text: string } | null = null;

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
    messages: messages.map((m, i) => {
      const out: Message = { id: id + "-" + i, role: m.role, text: m.text };
      // Files stay on the device; the history keeps their names.
      const names = (m.droppedFiles || []).concat((m.atts || []).map((a) => a.name));
      if (names.length) out.droppedFiles = names;
      return out;
    }),
  };
  const old = items[id];
  if (old && old.data) {
    const o = old.data as unknown as ChatData;
    // A message another device wrote keeps what this pane does not show (its actions, its id).
    for (let i = 0; i < data.messages.length; i++) {
      const was = (o.messages || [])[i];
      const now = data.messages[i] as Message;
      if (was && was.role === now.role && was.text === now.text) data.messages[i] = was;
    }
    if (o.title) data.title = o.title;
    if (o.pinned) data.pinned = true;
    if (o.renamed) data.renamed = true;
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
    lastSync = Date.now();
    c.rerender();
  });
}

function list(c: Ctx, kind: "chat" | "activity"): Item[] {
  const out: Item[] = [];
  for (const id in items) {
    if (!Object.prototype.hasOwnProperty.call(items, id)) continue;
    const it = items[id] as Item;
    if (it.kind === kind && it.data && !it.deleted && it.app === c.app()) out.push(it);
  }
  return out.sort((a, b) => timeOf(b) - timeOf(a));
}
const chatOf = (it: Item) => it.data as unknown as ChatData;
const actOf = (it: Item) => it.data as unknown as ActivityData;
const timeOf = (it: Item) => (it.kind === "chat" ? chatOf(it).updatedAt : actOf(it).at) || it.rev;

function kindIcon(c: Ctx, kind: string, size: number): string {
  if (kind === "writer") return c.icon("MagicWand", size, true);
  if (kind === "translit") return c.icon("TextAa", size, true);
  if (kind === "scan") return c.icon("Scan", size, true);
  if (kind === "compare") return c.icon("GitDiff", size, true);
  if (kind === "formula") return c.icon("Function", size, true);
  return c.icon("Translate", size, true);
}

/** The History tab (HistoryView.tsx): same markup. */
export function historyView(c: Ctx): string {
  const chats = list(c, "chat");
  const acts = list(c, "activity");
  const onChats = tab === "chats";
  const count = (n: number) => (n ? '<span class="hist-count">' + n + "</span>" : "");
  let h = '<div class="tr hist"><section class="hist-head"><div class="hist-title-row"><span class="hist-badge">' + c.icon("ClockCounterClockwise", 18, true) + "</span>" +
    '<div class="hist-title-text"><h2 class="hist-title">' + c.esc(c.t("hist.title")) + '</h2><p class="hist-sub">' + c.esc(c.t("hist.sub")) + "</p></div>" +
    '<button type="button" class="tr-chip hist-new" id="ql-hnew">' + c.icon("NotePencil", 14, "bold") + c.esc(c.t("hist.newChat")) + "</button></div>" +
    '<label class="hist-search">' + c.icon("MagnifyingGlass", 15) + '<input type="text" id="ql-hq" value="' + c.esc(query) + '" placeholder="' + c.esc(c.t(onChats ? "hist.searchChats" : "hist.searchActivity")) + '" aria-label="' + c.esc(c.t("hist.search")) + '">' +
    (query ? '<button type="button" class="hist-search-x" id="ql-hqx" aria-label="' + c.esc(c.t("hist.clearSearch")) + '">' + c.icon("X", 13, "bold") + "</button>" : "") + "</label>" +
    '<div class="tr-seg hist-tabs" role="tablist"><button type="button" role="tab" aria-selected="' + onChats + '" class="' + (onChats ? "on" : "") + '" data-htab="chats">' +
    (onChats ? c.icon("ChatCircleText", 14, true) : c.icon("ChatCircleText", 14)) + c.esc(c.t("hist.tab.chats")) + count(chats.length) + "</button>" +
    '<button type="button" role="tab" aria-selected="' + !onChats + '" class="' + (onChats ? "" : "on") + '" data-htab="activity">' +
    (onChats ? c.icon("ClockCounterClockwise", 14) : c.icon("ClockCounterClockwise", 14, true)) + c.esc(c.t("hist.tab.activity")) + count(acts.length) + "</button></div></section>";
  if (!c.signedIn()) {
    if (onChats) {
      h += '<div class="tl-notice info" role="status">' + c.icon("SignIn", 16, "bold") + "<span>" + c.esc(c.t("hist.signIn")) + '</span><button type="button" class="tr-chip" id="ql-hsign">' + c.esc(c.t("chat.signInBtn")) + "</button></div>";
    }
  } else {
    if (!loaded && !loading && !failed && !syncOff) load(c);
    h += syncCard(c);
  }
  const ready = loaded || chats.length + acts.length > 0 || failed || syncOff || !c.signedIn();
  if (!ready) h += '<div class="hist-loading"><span></span><span></span><span></span></div>';
  else h += onChats ? chatList(c, chats) : activityList(c, acts);
  return h + '<p class="hist-private">' + c.esc(c.t(c.signedIn() && !syncOff ? "hist.privateSynced" : "hist.private")) + "</p></div>";
}

function syncCard(c: Ctx): string {
  const off = syncBusy ? " disabled" : "";
  const turn = (size: number) => c.icon("ArrowsClockwise", size, "bold").replace('class="ql-ic"', 'class="ql-ic au-spin"');
  if (syncOff) {
    return '<div class="hist-sync offer"><span class="hist-sync-ic">' + c.icon("Devices", 20, true) + '</span><div class="hist-sync-text"><b>' + c.esc(c.t("hist.sync.offerTitle")) + "</b><span>" + c.esc(c.t("hist.sync.offerText")) + "</span>" +
      (failed ? '<span class="hist-sync-err">' + c.icon("WarningCircle", 13, "fill") + c.esc(c.t("hist.sync.failed")) + "</span>" : "") + "</div>" +
      '<button type="button" class="tr-chip ok" id="ql-hon"' + off + ">" + (syncBusy ? turn(13) : c.icon("CloudCheck", 13, "bold")) + c.esc(c.t("hist.sync.turnOn")) + "</button></div>";
  }
  if (asking === "sync") {
    return '<div class="hist-confirm" role="alert">' + c.icon("CloudSlash", 16, "fill") + "<span>" + c.esc(c.t("hist.sync.offAsk")) + "</span>" +
      '<button type="button" class="tr-chip danger" id="ql-hoff"' + off + ">" + c.esc(c.t("hist.sync.turnOff")) + '</button><button type="button" class="tr-chip" data-hcancel="1">' + c.esc(c.t("tl.cancel")) + "</button></div>";
  }
  return '<div class="hist-sync on' + (failed ? " bad" : "") + '">' + (failed ? c.icon("CloudWarning", 16, true) : c.icon("CloudCheck", 16, true)) + '<span class="hist-sync-line">' +
    c.esc(failed ? c.t("hist.sync.error") : loading ? c.t("hist.sync.busy") : lastSync ? c.t("hist.sync.done", { time: relativeTime(lastSync, c.lang()) }) : c.t("hist.sync.on")) + "</span>" +
    '<button type="button" class="icon-btn" id="ql-hsync" title="' + c.esc(c.t("hist.sync.now")) + '" aria-label="' + c.esc(c.t("hist.sync.now")) + '"' + (loading ? " disabled" : "") + ">" + (loading ? turn(15) : c.icon("ArrowsClockwise", 15)) + "</button>" +
    '<button type="button" class="hist-sync-off" id="ql-hoffask">' + c.esc(c.t("hist.sync.turnOff")) + "</button></div>";
}

function empty(c: Ctx, ic: string, title: string, text: string): string {
  return '<div class="hist-empty"><span class="hist-empty-ic">' + ic + "</span><b>" + c.esc(c.t(title)) + "</b><span>" + c.esc(c.t(text)) + "</span></div>";
}
function groupTitle(c: Ctx, g: string): string {
  return '<h3 class="hist-group">' + (g === "pinned" ? c.icon("PushPin", 12, "fill") : "") + c.esc(c.t("hist.group." + g)) + "</h3>";
}
function clearAll(c: Ctx, n: number, label: string): string {
  if (!n) return "";
  if (asking === "clear") {
    return '<div class="hist-confirm" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(c.t("hist.clearAsk", { count: n })) + "</span>" +
      '<button type="button" class="tr-chip danger" id="ql-hclear">' + c.esc(c.t("hist.delete")) + '</button><button type="button" class="tr-chip" data-hcancel="1">' + c.esc(c.t("tl.cancel")) + "</button></div>";
  }
  return '<button type="button" class="hist-clear" id="ql-hclearask">' + c.icon("Trash", 14) + c.esc(c.t(label)) + "</button>";
}

function chatList(c: Ctx, all: Item[]): string {
  if (!all.length) return empty(c, c.icon("ChatCircleText", 22, true), "hist.emptyChats", "hist.emptyChatsText");
  const shown = all.filter((it) => matchesQuery(query, chatSearchText(chatOf(it))));
  if (!shown.length) return empty(c, c.icon("MagnifyingGlass", 22, true), "hist.noMatch", "hist.noMatchText");
  const groups = groupByDay(shown, timeOf, (it) => !!chatOf(it).pinned);
  let h = "";
  for (let g = 0; g < groups.length; g++) {
    const gr = groups[g] as (typeof groups)[number];
    h += '<section class="hist-section">' + groupTitle(c, gr.group) + '<ul class="hist-list">';
    for (let i = 0; i < gr.items.length; i++) h += chatRow(c, gr.items[i] as Item);
    h += "</ul></section>";
  }
  return h + clearAll(c, all.filter((it) => !chatOf(it).pinned).length, "hist.clearChats");
}

function chatRow(c: Ctx, it: Item): string {
  const d = chatOf(it);
  const id = c.esc(it.id);
  if (deleting === it.id) {
    return '<li class="hist-row confirm"><span class="hist-row-ask">' + c.esc(c.t("hist.deleteAsk")) + '</span><button type="button" class="tr-chip danger" data-hdel="' + id + '">' + c.esc(c.t("hist.delete")) +
      '</button><button type="button" class="tr-chip" data-hcancel="1">' + c.esc(c.t("tl.cancel")) + "</button></li>";
  }
  if (renaming === it.id) {
    return '<li class="hist-row"><div class="hist-rename"><input type="text" id="ql-hname" maxlength="120" value="' + c.esc(d.title) + '" aria-label="' + c.esc(c.t("hist.rename")) + '">' +
      '<button type="button" class="icon-btn" id="ql-hsave" aria-label="' + c.esc(c.t("hist.save")) + '">' + c.icon("Check", 16) + "</button></div></li>";
  }
  const ms = d.messages || [];
  let last = "";
  let hit: string | null = null;
  let turns = 0;
  let acted = false;
  for (let i = 0; i < ms.length; i++) {
    const m = ms[i] as Message;
    const text = m.text || "";
    if (m.role === "assistant" && /\S/.test(text)) last = text;
    if (m.role === "user") turns++;
    if ((m.actions && m.actions.length) || (m.excelActions && m.excelActions.length)) acted = true;
    if (hit === null && /\S/.test(query) && matchesQuery(query, text)) hit = text;
  }
  const preview = plainSnippet(hit !== null ? hit : last);
  return '<li class="hist-row"><button type="button" class="hist-row-main" data-hopen="' + id + '"><span class="hist-row-top"><span class="hist-row-title">' + c.esc(d.title || "") + "</span>" +
    '<span class="hist-row-time" title="' + c.esc(fullTime(timeOf(it), c.lang())) + '">' + c.esc(relativeTime(timeOf(it), c.lang())) + "</span></span>" +
    (preview ? '<span class="hist-row-preview">' + c.esc(preview) + "</span>" : "") +
    '<span class="hist-row-meta"><span>' + c.esc(c.t("hist.turns", { count: turns })) + "</span>" + (acted ? '<span class="hist-tag">' + c.esc(c.t("hist.acted")) + "</span>" : "") + "</span></button>" +
    moreMenu(c, "h:" + it.id, c.t("hist.more"), [
      { value: "open", label: c.t("hist.continue"), icon: c.icon("ChatCircleText", 16) },
      { value: "pin", label: c.t(d.pinned ? "hist.unpin" : "hist.pin"), icon: d.pinned ? c.icon("PushPinSlash", 16) : c.icon("PushPin", 16) },
      { value: "rename", label: c.t("hist.rename"), icon: c.icon("PencilSimple", 16) },
      { value: "delete", label: c.t("hist.delete"), icon: c.icon("Trash", 16) },
    ]) + "</li>";
}

function activityList(c: Ctx, all: Item[]): string {
  if (!all.length) return empty(c, c.icon("ClockCounterClockwise", 22, true), "hist.emptyActivity", c.app() === "excel" ? "hist.emptyActivityTextX" : "hist.emptyActivityText");
  const kinds: string[] = [];
  for (let i = 0; i < all.length; i++) {
    const k = actOf(all[i] as Item).kind;
    if (kinds.indexOf(k) < 0) kinds.push(k);
  }
  if (kinds.indexOf(filter) < 0) filter = "all";
  let h = "";
  if (kinds.length > 1) {
    h += '<div class="hist-kinds" role="group" aria-label="' + c.esc(c.t("hist.filter")) + '"><button type="button" class="' + (filter === "all" ? "on" : "") + '" data-hkind="all">' + c.esc(c.t("hist.kind.all")) + "</button>";
    for (let i = 0; i < kinds.length; i++) {
      const k = kinds[i] as string;
      h += '<button type="button" class="' + (filter === k ? "on" : "") + '" data-hkind="' + c.esc(k) + '">' + kindIcon(c, k, 13) + c.esc(c.t("hist.kind." + k)) + "</button>";
    }
    h += "</div>";
  }
  const shown = all.filter((it) => {
    const a = actOf(it);
    return (filter === "all" || a.kind === filter) && matchesQuery(query, a.label, a.input, a.output, a.note);
  });
  if (!shown.length) h += empty(c, c.icon("MagnifyingGlass", 22, true), "hist.noMatch", "hist.noMatchText");
  const groups = groupByDay(shown, timeOf);
  for (let g = 0; g < groups.length; g++) {
    const gr = groups[g] as (typeof groups)[number];
    h += '<section class="hist-section">' + groupTitle(c, gr.group) + '<ul class="hist-list">';
    for (let i = 0; i < gr.items.length; i++) h += activityRow(c, gr.items[i] as Item);
    h += "</ul></section>";
  }
  return h + clearAll(c, all.length, "hist.clearActivity");
}

/** Whether the entry's result can go into the open document again, and how. */
function insertTarget(c: Ctx, a: ActivityData): "word" | "wordPlain" | "cell" | null {
  if (a.summary) return null;
  if (c.app() === "excel") return a.kind === "formula" && /^\s*=/.test(a.output) ? "cell" : null;
  if (a.kind === "cellsTranslate" || a.kind === "formula") return null;
  return a.kind === "translit" ? "wordPlain" : "word";
}

function activityRow(c: Ctx, it: Item): string {
  const a = actOf(it);
  const id = c.esc(it.id);
  const isOpen = !!opened[it.id];
  let h = '<li class="hist-row act' + (isOpen ? " open" : "") + '"><button type="button" class="hist-row-main" aria-expanded="' + isOpen + '" data-hact="' + id + '"><span class="hist-row-top">' +
    '<span class="hist-kind k-' + c.esc(a.kind) + '">' + kindIcon(c, a.kind, 14) + '</span><span class="hist-row-title">' + c.esc(c.t("hist.kind." + a.kind)) + '<span class="hist-row-label">' + c.esc(a.label || "") + "</span></span>" +
    '<span class="hist-row-time" title="' + c.esc(fullTime(timeOf(it), c.lang())) + '">' + c.esc(relativeTime(timeOf(it), c.lang())) + "</span>" + c.icon("CaretDown", 13).replace('class="ql-ic"', 'class="ql-ic hist-caret"') + "</span>" +
    (isOpen ? "" : '<span class="hist-row-preview">' + c.esc(plainSnippet(a.input || a.output || "")) + "</span>") + "</button>";
  if (isOpen) {
    const markdown = a.kind === "writer" || a.kind === "scan" || a.kind === "compare";
    const target = insertTarget(c, a);
    h += '<div class="hist-detail">' +
      (a.input ? '<div class="hist-io in"><span class="hist-io-cap">' + c.esc(c.t("hist.input")) + '</span><div class="hist-io-text">' + c.esc(a.input) + "</div></div>" : "") +
      '<div class="hist-io out"><span class="hist-io-cap">' + c.esc(c.t("hist.output")) + "</span>" +
      (a.kind === "formula" ? '<code class="hist-formula">' + c.esc(a.output) + "</code>" : markdown ? mdView(a.output) : '<div class="hist-io-text">' + c.esc(a.output) + "</div>") +
      (a.note ? '<div class="hist-io-note">' + mdView(a.note) + "</div>" : "") + '</div><div class="hist-detail-bar">' +
      (flash && flash.id === it.id ? '<span class="hist-flash' + (flash.ok ? "" : " bad") + '">' + (flash.ok ? c.icon("Check", 13, "bold") : c.icon("WarningCircle", 13, "fill")) + c.esc(flash.text) + "</span>" : "") +
      (a.summary ? "" : '<button type="button" class="tr-chip" data-hcopy="' + id + '">' + c.icon("Copy", 13, "bold") + c.esc(c.t("common.copy")) + "</button>") +
      (target ? '<button type="button" class="tr-chip ok" data-hput="' + id + '">' + c.icon("FilePlus", 13, "bold") + c.esc(c.t(target === "cell" ? "hist.toCell" : "common.insert")) + "</button>" : "") +
      '<button type="button" class="icon-btn" data-hdel="' + id + '" title="' + c.esc(c.t("hist.delete")) + '" aria-label="' + c.esc(c.t("hist.delete")) + '">' + c.icon("Trash", 16) + "</button></div></div>";
  }
  return h + "</li>";
}

function remove(c: Ctx, ids: string[]) {
  const gone: Item[] = [];
  for (let i = 0; i < ids.length; i++) {
    const it = items[ids[i] as string];
    if (!it) continue;
    gone.push({ id: it.id, kind: it.kind, app: it.app, rev: Math.max(Date.now(), it.rev + 1), deleted: true });
    delete items[it.id];
  }
  deleting = null;
  asking = null;
  // The server takes at most 50 at once.
  for (let i = 0; i < gone.length; i += 50) c.api("PUT", "me/history/items", { items: gone.slice(i, i + 50) }, () => undefined);
  c.rerender();
}

/** Pin or rename: the chat's own time stays, its version moves on. */
function change(c: Ctx, id: string, patch: { title?: string; pinned?: boolean }) {
  const it = items[id];
  if (!it || !it.data) return;
  const d = chatOf(it);
  const rev = Math.max(Date.now(), it.rev + 1);
  if (patch.title) {
    d.title = patch.title.replace(/\s+/g, " ").replace(/^ | $/g, "").slice(0, 120);
    d.renamed = true;
  }
  if (patch.pinned !== undefined) d.pinned = patch.pinned;
  d.rev = rev;
  put(c, { id, kind: "chat", app: it.app, rev, data: it.data });
}

function openChat(c: Ctx, id: string) {
  const it = items[id];
  if (!it || !it.data) return;
  const d = chatOf(it);
  c.openChat(id, Number(d.createdAt) || it.rev, (d.messages || []).map((m) => ({ role: m.role, text: m.text, droppedFiles: m.droppedFiles })));
}

function setSync(c: Ctx, on: boolean) {
  syncBusy = true;
  failed = false;
  c.rerenderKeep();
  c.api("PUT", "me/history/settings", { sync: on }, (err) => {
    syncBusy = false;
    asking = null;
    if (err) failed = true;
    else {
      syncOff = !on;
      items = {};
      cursor = 0;
      loaded = false;
    }
    c.rerenderKeep();
  });
}

export function bindHistory(c: Ctx) {
  c.on("ql-hsign", "click", () => c.openAccount());
  c.on("ql-hnew", "click", () => c.openChat("", 0, []));
  c.on("ql-hon", "click", () => setSync(c, true));
  c.on("ql-hoff", "click", () => setSync(c, false));
  c.on("ql-hsync", "click", () => {
    load(c);
    c.rerenderKeep();
  });
  c.on("ql-hoffask", "click", () => {
    asking = "sync";
    c.rerenderKeep();
  });
  c.onEach("data-hcancel", () => {
    asking = null;
    deleting = null;
    c.rerenderKeep();
  });
  c.onEach("data-htab", (v) => {
    tab = v === "activity" ? "activity" : "chats";
    asking = null;
    c.rerender();
  });
  const hq = document.getElementById("ql-hq") as HTMLInputElement | null;
  if (hq) {
    hq.addEventListener("keyup", () => {
      if (hq.value === query) return;
      query = hq.value;
      // render() gives the box its focus and caret back.
      c.rerender();
    });
  }
  c.on("ql-hqx", "click", () => {
    query = "";
    c.rerender();
  });
  c.onEach("data-hkind", (v) => {
    filter = v;
    c.rerender();
  });
  c.onEach("data-hopen", (id) => openChat(c, id));
  c.onEach("data-hact", (id) => {
    opened[id] = !opened[id];
    c.rerender();
  });
  c.onEach("data-hdel", (id) => remove(c, [id]));
  c.on("ql-hclearask", "click", () => {
    asking = "clear";
    c.rerender();
  });
  c.on("ql-hclear", "click", () => remove(c, list(c, tab === "chats" ? "chat" : "activity").filter((it) => it.kind !== "chat" || !chatOf(it).pinned).map((it) => it.id)));
  bindPickers(c, (key, v) => {
    const id = key.slice(2);
    if (v === "open") return openChat(c, id);
    if (v === "pin") change(c, id, { pinned: !chatOf(items[id] as Item).pinned });
    else if (v === "rename") renaming = id;
    else deleting = id;
    c.rerender();
    const box = document.getElementById("ql-hname") as HTMLInputElement | null;
    if (box) box.select();
  });
  const name = document.getElementById("ql-hname") as HTMLInputElement | null;
  if (name) {
    const save = (keep: boolean) => {
      if (!renaming) return;
      const id = renaming;
      renaming = null;
      if (keep && /\S/.test(name.value) && name.value !== chatOf(items[id] as Item).title) change(c, id, { title: name.value });
      c.rerender();
    };
    c.on("ql-hsave", "click", () => save(true));
    name.addEventListener("keydown", (e) => {
      const k = (e as KeyboardEvent).keyCode;
      if (k === 13) save(true);
      else if (k === 27) save(false);
    });
  }
  const say = (id: string, ok: boolean, text: string) => {
    const f = { id, ok, text };
    flash = f;
    c.rerenderKeep();
    setTimeout(() => {
      if (flash !== f) return;
      flash = null;
      c.rerenderKeep();
    }, 2400);
  };
  c.onEach("data-hcopy", (id) => {
    const a = actOf(items[id] as Item);
    if (a.kind === "formula" || a.kind === "translit" ? c.copyText(a.output) : c.copyRich(a.output)) say(id, true, c.t("ai.copied"));
  });
  c.onEach("data-hput", (id) => {
    const a = actOf(items[id] as Item);
    const target = insertTarget(c, a);
    const done = (err: string | null) => say(id, !err, err ? c.t("chat.err.insert") : c.t(target === "cell" ? "insertedX" : "ai.inserted"));
    if (target === "cell") {
      Excel.run((ctx) => {
        ctx.workbook.getSelectedRange().getCell(0, 0).formulas = [[a.output.replace(/^\s+|\s+$/g, "")]];
        return ctx.sync();
      }).then(() => done(null), () => done("?"));
    } else if (target === "wordPlain") c.writeText(a.output, done);
    else c.writeHtml(mdToWordHtml(a.output), done);
  });
}

/** Signed out: forget the list. */
export function resetHistory() {
  items = {};
  cursor = 0;
  loaded = false;
  syncOff = false;
  failed = false;
  opened = {};
  renaming = null;
  deleting = null;
  asking = null;
  lastSync = 0;
  query = "";
}

/** Come back to the list fresh next time (other devices may have added to it). */
export function refreshHistory() {
  renaming = null;
  deleting = null;
  asking = null;
  if (loaded && !loading) loaded = false;
}
