import { useEffect, useMemo, useRef, useState } from "react";
import { Menu, MenuItem, MenuList, MenuPopover, MenuTrigger, Tooltip } from "@fluentui/react-components";
import type { Icon } from "@phosphor-icons/react";
import {
  ArrowsClockwise, CaretDown, ChatCircleText, CloudCheck, CloudSlash, CloudWarning, Devices, Check, ClockCounterClockwise, Copy, DotsThreeVertical, FilePlus, Function as FunctionIcon,
  GitDiff, MagicWand, MagnifyingGlass, NotePencil, PencilSimple, PushPin, PushPinSlash, Scan, SignIn, TextAa, Translate,
  Trash, WarningCircle, X,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import {
  chatSearchText, deleteActivity, deleteChats, groupByDay, listActivity, listChats, matchesQuery, setCurrentChat, updateChat,
  type ActivityKind, type ActivityRecord, type ChatRecord, type DayGroup,
} from "../../services/history/store";
import { historyApp, useHistoryList, useHistoryOwner } from "../../services/history/useHistory";
import { insertAfterSelection, insertBlocksAfterSelection } from "../../services/office/document";
import { readSelection, writeFormula } from "../../services/office/excelCells";
import { copyRich } from "../chat/clipboard";
import { parseMarkdown } from "../chat/markdown";
import { MarkdownView } from "../chat/MarkdownView";
import { fullTime, relativeTime } from "./time";
import { pullHistory, setHistorySync, syncNow, useHistorySync } from "../../services/history/sync";

type Tab = "chats" | "activity";

const KIND_ICON: Record<ActivityKind, Icon> = {
  translate: Translate, writer: MagicWand, translit: TextAa, scan: Scan, compare: GitDiff, formula: FunctionIcon, cellsTranslate: Translate,
};

/** A message's text on one line, without Markdown marks, for a list preview. */
export function plainSnippet(text: string, max = 110): string {
  const flat = text
    .replace(/```[\s\S]*?```/g, " ")
    .replace(/^\s*(#{1,6}|>>|\^\^|[-*+]|\d+[.)]|\|)\s*/gm, "")
    .replace(/[*_`|]+/g, "")
    .replace(/\s+/g, " ")
    .trim();
  return flat.length > max ? `${flat.slice(0, max - 1).trimEnd()}…` : flat;
}

export function HistoryView({ inWord = false, inExcel = false, onOpenChat, onOpenAccount }: {
  inWord?: boolean; inExcel?: boolean; onOpenChat: () => void; onOpenAccount?: () => void;
}) {
  const { t } = useI18n();
  const { user } = useAuth();
  const owner = useHistoryOwner();
  const app = historyApp(inWord, inExcel);
  const [tab, setTab] = useState<Tab>("chats");
  const [query, setQuery] = useState("");
  const chats = useHistoryList(() => listChats(owner, app), [owner, app]);
  const activity = useHistoryList(() => listActivity(owner, app), [owner, app]);
  const sync = useHistorySync();
  useEffect(() => {
    if (sync.on) void pullHistory();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sync.on]);

  const open = (id: string | null) => {
    setCurrentChat(owner, app, id);
    onOpenChat();
  };

  return (
    <div className="tr hist">
      <section className="hist-head">
        <div className="hist-title-row">
          <span className="hist-badge"><ClockCounterClockwise size={18} weight="duotone" /></span>
          <div className="hist-title-text">
            <h2 className="hist-title">{t("hist.title")}</h2>
            <p className="hist-sub">{t("hist.sub")}</p>
          </div>
          <button type="button" className="tr-chip hist-new" onClick={() => open(null)}>
            <NotePencil size={14} weight="bold" />{t("hist.newChat")}
          </button>
        </div>
        <label className="hist-search">
          <MagnifyingGlass size={15} />
          <input type="search" value={query} placeholder={t(tab === "chats" ? "hist.searchChats" : "hist.searchActivity")}
            onChange={(e) => setQuery(e.target.value)} aria-label={t("hist.search")} />
          {query ? <button type="button" className="hist-search-x" aria-label={t("hist.clearSearch")} onClick={() => setQuery("")}><X size={13} weight="bold" /></button> : null}
        </label>
        <div className="tr-seg hist-tabs" role="tablist">
          <button type="button" role="tab" aria-selected={tab === "chats"} className={tab === "chats" ? "on" : ""} onClick={() => setTab("chats")}>
            <ChatCircleText size={14} weight={tab === "chats" ? "duotone" : "regular"} />{t("hist.tab.chats")}
            {chats.items.length ? <span className="hist-count">{chats.items.length}</span> : null}
          </button>
          <button type="button" role="tab" aria-selected={tab === "activity"} className={tab === "activity" ? "on" : ""} onClick={() => setTab("activity")}>
            <ClockCounterClockwise size={14} weight={tab === "activity" ? "duotone" : "regular"} />{t("hist.tab.activity")}
            {activity.items.length ? <span className="hist-count">{activity.items.length}</span> : null}
          </button>
        </div>
      </section>

      {user ? <SyncCard /> : null}

      {!user && tab === "chats" ? (
        <div className="tl-notice info" role="status">
          <SignIn size={16} weight="bold" />
          <span>{t("hist.signIn")}</span>
          {onOpenAccount ? <button type="button" className="tr-chip" onClick={onOpenAccount}>{t("chat.signInBtn")}</button> : null}
        </div>
      ) : null}

      {tab === "chats"
        ? <ChatList items={chats.items} ready={chats.ready} query={query} onOpen={open} />
        : <ActivityList items={activity.items} ready={activity.ready} query={query} inWord={inWord} inExcel={inExcel} />}

      <p className="hist-private">{t(user && sync.on ? "hist.privateSynced" : "hist.private")}</p>
    </div>
  );
}

/** Sync across devices: offered until it is on, then its state, a sync button and turning it off. */
function SyncCard() {
  const { t, locale } = useI18n();
  const sync = useHistorySync();
  const [asking, setAsking] = useState(false);
  const [failed, setFailed] = useState(false);
  const turn = async (on: boolean) => {
    setFailed(false);
    try {
      await setHistorySync(on);
      setAsking(false);
    } catch {
      setFailed(true);
    }
  };
  if (sync.on === null && !sync.error) return null;

  if (sync.on !== true) {
    return (
      <div className="hist-sync offer">
        <span className="hist-sync-ic"><Devices size={20} weight="duotone" /></span>
        <div className="hist-sync-text">
          <b>{t("hist.sync.offerTitle")}</b>
          <span>{t("hist.sync.offerText")}</span>
          {failed || (sync.on === null && sync.error) ? <span className="hist-sync-err"><WarningCircle size={13} weight="fill" />{t("hist.sync.failed")}</span> : null}
        </div>
        <button type="button" className="tr-chip ok" disabled={sync.busy} onClick={() => void turn(true)}>
          {sync.busy ? <ArrowsClockwise size={13} weight="bold" className="au-spin" /> : <CloudCheck size={13} weight="bold" />}{t("hist.sync.turnOn")}
        </button>
      </div>
    );
  }

  if (asking) {
    return (
      <div className="hist-confirm" role="alert">
        <CloudSlash size={16} weight="fill" />
        <span>{t("hist.sync.offAsk")}</span>
        <button type="button" className="tr-chip danger" disabled={sync.busy} onClick={() => void turn(false)}>{t("hist.sync.turnOff")}</button>
        <button type="button" className="tr-chip" onClick={() => setAsking(false)}>{t("tl.cancel")}</button>
      </div>
    );
  }

  return (
    <div className={`hist-sync on ${sync.error ? "bad" : ""}`}>
      {sync.error ? <CloudWarning size={16} weight="duotone" /> : <CloudCheck size={16} weight="duotone" />}
      <span className="hist-sync-line">
        {sync.error ? t("hist.sync.error")
          : sync.busy ? t("hist.sync.busy")
          : sync.lastSync ? t("hist.sync.done", { time: relativeTime(sync.lastSync, locale) }) : t("hist.sync.on")}
      </span>
      <Tooltip content={t("hist.sync.now")} relationship="label">
        <button type="button" className="icon-btn" disabled={sync.busy} onClick={() => void syncNow()}>
          <ArrowsClockwise size={15} className={sync.busy ? "au-spin" : undefined} />
        </button>
      </Tooltip>
      <button type="button" className="hist-sync-off" onClick={() => setAsking(true)}>{t("hist.sync.turnOff")}</button>
    </div>
  );
}

function GroupTitle({ group }: { group: DayGroup }) {
  const { t } = useI18n();
  return <h3 className="hist-group">{group === "pinned" ? <PushPin size={12} weight="fill" /> : null}{t(`hist.group.${group}` as MessageKey)}</h3>;
}

function Empty({ icon: Glyph, title, text }: { icon: Icon; title: string; text: string }) {
  return (
    <div className="hist-empty">
      <span className="hist-empty-ic"><Glyph size={22} weight="duotone" /></span>
      <b>{title}</b>
      <span>{text}</span>
    </div>
  );
}

/** "Delete everything in this list?", asked in place. */
function ClearAll({ count, label, onClear }: { count: number; label: string; onClear: () => Promise<void> }) {
  const { t } = useI18n();
  const [asking, setAsking] = useState(false);
  if (!count) return null;
  return asking ? (
    <div className="hist-confirm" role="alert">
      <WarningCircle size={16} weight="fill" />
      <span>{t("hist.clearAsk", { count })}</span>
      <button type="button" className="tr-chip danger" onClick={() => void onClear().then(() => setAsking(false))}>{t("hist.delete")}</button>
      <button type="button" className="tr-chip" onClick={() => setAsking(false)}>{t("tl.cancel")}</button>
    </div>
  ) : (
    <button type="button" className="hist-clear" onClick={() => setAsking(true)}><Trash size={14} />{label}</button>
  );
}

// ---- Chats ----------------------------------------------------------------------------------

function ChatList({ items, ready, query, onOpen }: { items: ChatRecord[]; ready: boolean; query: string; onOpen: (id: string) => void }) {
  const { t } = useI18n();
  const shown = useMemo(() => items.filter((c) => matchesQuery(query, chatSearchText(c))), [items, query]);
  const groups = useMemo(() => groupByDay(shown, (c) => c.updatedAt, (c) => !!c.pinned), [shown]);

  if (!ready) return <div className="hist-loading"><span /><span /><span /></div>;
  if (!items.length) return <Empty icon={ChatCircleText} title={t("hist.emptyChats")} text={t("hist.emptyChatsText")} />;
  if (!shown.length) return <Empty icon={MagnifyingGlass} title={t("hist.noMatch")} text={t("hist.noMatchText")} />;
  return (
    <>
      {groups.map(({ group, items: list }) => (
        <section key={group} className="hist-section">
          <GroupTitle group={group} />
          <ul className="hist-list">
            {list.map((c) => <ChatRow key={c.id} chat={c} query={query} onOpen={() => onOpen(c.id)} />)}
          </ul>
        </section>
      ))}
      <ClearAll count={items.filter((c) => !c.pinned).length} label={t("hist.clearChats")}
        onClear={() => deleteChats(items.filter((c) => !c.pinned).map((c) => c.id))} />
    </>
  );
}

function ChatRow({ chat, query, onOpen }: { chat: ChatRecord; query: string; onOpen: () => void }) {
  const { t, locale } = useI18n();
  const [renaming, setRenaming] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [title, setTitle] = useState(chat.title);
  const inputRef = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (renaming) inputRef.current?.select();
  }, [renaming]);

  const last = [...chat.messages].reverse().find((m) => m.role === "assistant" && m.text.trim());
  // While searching, show the message that matched; else the last answer.
  const hit = query.trim() ? chat.messages.find((m) => matchesQuery(query, m.text)) : undefined;
  const preview = plainSnippet((hit ?? last)?.text ?? "");
  const turns = chat.messages.filter((m) => m.role === "user").length;
  const acted = chat.messages.some((m) => m.actions?.length || m.excelActions?.length);

  const saveTitle = async () => {
    setRenaming(false);
    if (title.trim() && title.trim() !== chat.title) await updateChat(chat.id, { title });
    else setTitle(chat.title);
  };

  if (deleting) {
    return (
      <li className="hist-row confirm">
        <span className="hist-row-ask">{t("hist.deleteAsk")}</span>
        <button type="button" className="tr-chip danger" onClick={() => void deleteChats([chat.id])}>{t("hist.delete")}</button>
        <button type="button" className="tr-chip" onClick={() => setDeleting(false)}>{t("tl.cancel")}</button>
      </li>
    );
  }

  return (
    <li className="hist-row">
      {renaming ? (
        <form className="hist-rename" onSubmit={(e) => { e.preventDefault(); void saveTitle(); }}>
          <input ref={inputRef} value={title} maxLength={120} aria-label={t("hist.rename")} onChange={(e) => setTitle(e.target.value)}
            onBlur={() => void saveTitle()} onKeyDown={(e) => { if (e.key === "Escape") { setTitle(chat.title); setRenaming(false); } }} />
          <button type="submit" className="icon-btn" aria-label={t("hist.save")}><Check size={16} /></button>
        </form>
      ) : (
        <button type="button" className="hist-row-main" onClick={onOpen}>
          <span className="hist-row-top">
            <span className="hist-row-title">{chat.title}</span>
            <time className="hist-row-time" dateTime={new Date(chat.updatedAt).toISOString()} title={fullTime(chat.updatedAt, locale)}>
              {relativeTime(chat.updatedAt, locale)}
            </time>
          </span>
          {preview ? <span className="hist-row-preview">{preview}</span> : null}
          <span className="hist-row-meta">
            <span>{t("hist.turns", { count: turns })}</span>
            {acted ? <span className="hist-tag">{t("hist.acted")}</span> : null}
          </span>
        </button>
      )}
      {renaming ? null : (
        <Menu positioning="below-end">
          <MenuTrigger disableButtonEnhancement>
            <button type="button" className="icon-btn hist-more" aria-label={t("hist.more")}><DotsThreeVertical size={18} weight="bold" /></button>
          </MenuTrigger>
          <MenuPopover>
            <MenuList>
              <MenuItem icon={<ChatCircleText size={16} />} onClick={onOpen}>{t("hist.continue")}</MenuItem>
              <MenuItem icon={chat.pinned ? <PushPinSlash size={16} /> : <PushPin size={16} />} onClick={() => void updateChat(chat.id, { pinned: !chat.pinned })}>
                {t(chat.pinned ? "hist.unpin" : "hist.pin")}
              </MenuItem>
              <MenuItem icon={<PencilSimple size={16} />} onClick={() => setRenaming(true)}>{t("hist.rename")}</MenuItem>
              <MenuItem icon={<Trash size={16} />} onClick={() => setDeleting(true)}>{t("hist.delete")}</MenuItem>
            </MenuList>
          </MenuPopover>
        </Menu>
      )}
    </li>
  );
}

// ---- Activity -------------------------------------------------------------------------------

function ActivityList({ items, ready, query, inWord, inExcel }: { items: ActivityRecord[]; ready: boolean; query: string; inWord: boolean; inExcel: boolean }) {
  const { t } = useI18n();
  const [kind, setKind] = useState<ActivityKind | "all">("all");
  const kinds = useMemo(() => [...new Set(items.map((a) => a.kind))], [items]);
  useEffect(() => {
    if (kind !== "all" && !kinds.includes(kind)) setKind("all");
  }, [kind, kinds]);
  const shown = useMemo(
    () => items.filter((a) => (kind === "all" || a.kind === kind) && matchesQuery(query, a.label, a.input, a.output, a.note)),
    [items, kind, query],
  );
  const groups = useMemo(() => groupByDay(shown, (a) => a.at), [shown]);

  if (!ready) return <div className="hist-loading"><span /><span /><span /></div>;
  if (!items.length) return <Empty icon={ClockCounterClockwise} title={t("hist.emptyActivity")} text={t(inExcel ? "hist.emptyActivityTextX" : "hist.emptyActivityText")} />;
  return (
    <>
      {kinds.length > 1 ? (
        <div className="hist-kinds" role="group" aria-label={t("hist.filter")}>
          <button type="button" className={kind === "all" ? "on" : ""} onClick={() => setKind("all")}>{t("hist.kind.all")}</button>
          {kinds.map((k) => {
            const Glyph = KIND_ICON[k];
            return (
              <button key={k} type="button" className={kind === k ? "on" : ""} onClick={() => setKind(k)}>
                <Glyph size={13} weight="duotone" />{t(`hist.kind.${k}` as MessageKey)}
              </button>
            );
          })}
        </div>
      ) : null}
      {!shown.length ? <Empty icon={MagnifyingGlass} title={t("hist.noMatch")} text={t("hist.noMatchText")} /> : groups.map(({ group, items: list }) => (
        <section key={group} className="hist-section">
          <GroupTitle group={group} />
          <ul className="hist-list">
            {list.map((a) => <ActivityRow key={a.id} entry={a} inWord={inWord} inExcel={inExcel} />)}
          </ul>
        </section>
      ))}
      <ClearAll count={items.length} label={t("hist.clearActivity")} onClear={() => deleteActivity(items.map((a) => a.id))} />
    </>
  );
}

/** Whether the entry's result can go into the open document again, and how. */
function insertTarget(entry: ActivityRecord, inWord: boolean, inExcel: boolean): "word" | "wordPlain" | "cell" | null {
  if (entry.summary) return null;
  if (inExcel) return entry.kind === "formula" && entry.output.trim().startsWith("=") ? "cell" : null;
  if (!inWord || entry.kind === "cellsTranslate" || entry.kind === "formula") return null;
  return entry.kind === "translit" ? "wordPlain" : "word";
}

function ActivityRow({ entry, inWord, inExcel }: { entry: ActivityRecord; inWord: boolean; inExcel: boolean }) {
  const { t, locale } = useI18n();
  const [open, setOpen] = useState(false);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  const [working, setWorking] = useState(false);
  const Glyph = KIND_ICON[entry.kind];
  const target = insertTarget(entry, inWord, inExcel);
  const markdown = entry.kind === "writer" || entry.kind === "scan" || entry.kind === "compare";

  const flash = (ok: boolean, text: string) => {
    setNote({ ok, text });
    window.setTimeout(() => setNote((cur) => (cur?.text === text ? null : cur)), 2400);
  };
  const copy = async () => {
    const ok = entry.kind === "formula" || entry.kind === "translit"
      ? await navigator.clipboard.writeText(entry.output).then(() => true, () => false)
      : await copyRich(entry.output);
    if (ok) flash(true, t("ai.copied"));
  };
  const insert = async () => {
    setWorking(true);
    try {
      if (target === "cell") {
        const sel = await readSelection();
        const res = await writeFormula(sel.sheet, sel.cell, entry.output.trim());
        flash(!res.error, t("hist.putInCell", { cell: sel.cell }));
      } else if (target === "wordPlain") {
        await insertAfterSelection(entry.output);
        flash(true, t("ai.inserted"));
      } else {
        await insertBlocksAfterSelection(parseMarkdown(entry.output));
        flash(true, t("ai.inserted"));
      }
    } catch {
      flash(false, t("chat.err.insert"));
    } finally {
      setWorking(false);
    }
  };

  return (
    <li className={`hist-row act ${open ? "open" : ""}`}>
      <button type="button" className="hist-row-main" aria-expanded={open} onClick={() => setOpen((o) => !o)}>
        <span className="hist-row-top">
          <span className={`hist-kind k-${entry.kind}`}><Glyph size={14} weight="duotone" /></span>
          <span className="hist-row-title">{t(`hist.kind.${entry.kind}` as MessageKey)}<span className="hist-row-label">{entry.label}</span></span>
          <time className="hist-row-time" dateTime={new Date(entry.at).toISOString()} title={fullTime(entry.at, locale)}>{relativeTime(entry.at, locale)}</time>
          <CaretDown size={13} className="hist-caret" />
        </span>
        {!open ? <span className="hist-row-preview">{plainSnippet(entry.input || entry.output)}</span> : null}
      </button>
      {open ? (
        <div className="hist-detail">
          {entry.input ? (
            <div className="hist-io in">
              <span className="hist-io-cap">{t("hist.input")}</span>
              <div className="hist-io-text">{entry.input}</div>
            </div>
          ) : null}
          <div className="hist-io out">
            <span className="hist-io-cap">{t("hist.output")}</span>
            {entry.kind === "formula" ? <code className="hist-formula">{entry.output}</code>
              : markdown ? <MarkdownView text={entry.output} /> : <div className="hist-io-text">{entry.output}</div>}
            {entry.note ? <div className="hist-io-note"><MarkdownView text={entry.note} /></div> : null}
          </div>
          <div className="hist-detail-bar">
            {note ? <span className={`hist-flash ${note.ok ? "" : "bad"}`}>{note.ok ? <Check size={13} weight="bold" /> : <WarningCircle size={13} weight="fill" />}{note.text}</span> : null}
            {entry.summary ? null : <button type="button" className="tr-chip" onClick={() => void copy()}><Copy size={13} weight="bold" />{t("common.copy")}</button>}
            {target ? (
              <button type="button" className="tr-chip ok" disabled={working} onClick={() => void insert()}>
                <FilePlus size={13} weight="bold" />{t(target === "cell" ? "hist.toCell" : "common.insert")}
              </button>
            ) : !inWord && !inExcel && !entry.summary && entry.kind !== "cellsTranslate" ? (
              <Tooltip content={t("tl.notInWord")} relationship="description">
                <button type="button" className="tr-chip" disabled><FilePlus size={13} weight="bold" />{t("common.insert")}</button>
              </Tooltip>
            ) : null}
            <Tooltip content={t("hist.delete")} relationship="label">
              <button type="button" className="icon-btn" onClick={() => void deleteActivity([entry.id])}><Trash size={16} /></button>
            </Tooltip>
          </div>
        </div>
      ) : null}
    </li>
  );
}
