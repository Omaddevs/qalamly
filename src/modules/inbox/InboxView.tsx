// The inbox: notifications from the team, and support — a conversation with the team, like a
// messenger. Opened from the header's bell (or a card under the header).

import { useEffect, useLayoutEffect, useMemo, useRef, useState, type ClipboardEvent, type DragEvent, type KeyboardEvent } from "react";
import {
  ArrowSquareOut, ArrowUp, Bell, BellSimpleZ, Bug, ChatsCircle, Checks, Check, CircleNotch, CreditCard, ImageSquare, Lightbulb,
  Lock, Paperclip, Question, SignIn, Tray, WarningCircle, X,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type Locale, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { useInbox, type InboxTab } from "../../hooks/useInbox";
import { QalamNib } from "../../components/Logo";
import {
  getSupport, readSupport, rememberImage, sendSupport, SUPPORT_MAX, supportImageUrl, type Note, type SupportMessage,
} from "../../services/inbox/inboxApi";
import { formatBytes, IMAGE_MAX_MB, pictureIn, PictureProblem, preparePicture, type Picture } from "../../services/inbox/picture";
import { ApiError } from "../../services/api/client";
import { openExternal } from "../../services/office/dialog";
import { fullTime, relativeTime } from "../history/time";
import { KindIcon } from "./kinds";

export function InboxView({ tab, onTab, onOpenAccount }: { tab: InboxTab; onTab: (tab: InboxTab) => void; onOpenAccount?: () => void }) {
  const { t } = useI18n();
  const { user } = useAuth();
  const { state, setWatching } = useInbox();

  useEffect(() => {
    setWatching(user ? tab : null);
    return () => setWatching(null);
  }, [tab, user, setWatching]);

  const notesUnread = state?.unread ?? 0;
  const supportUnread = state?.support.unread ?? 0;

  // Opened from the bell when only the team's answer is new: go straight to it.
  const first = useRef(true);
  useEffect(() => {
    if (!first.current || !state) return;
    first.current = false;
    if (tab === "notes" && supportUnread > 0 && notesUnread === 0) onTab("support");
  }, [state, tab, supportUnread, notesUnread, onTab]);
  return (
    <div className={`tr ib ib-on-${tab}`}>
      <section className="tr-head ib-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="ib-head-orb" aria-hidden>
          <Bell size={26} weight="duotone" />
          {notesUnread + supportUnread > 0 && <i />}
        </span>
        <span className="tr-greet"><Tray size={15} weight="duotone" />{t("ib.eyebrow")}</span>
        <h2 className="tr-title ib-title">{t("ib.title")} <em>{t("ib.titleEm")}</em></h2>
        <p className="tr-sub">{t("ib.sub")}</p>
        <div className="ib-tabs" role="tablist">
          {(["notes", "support"] as const).map((id) => {
            const n = id === "notes" ? notesUnread : supportUnread;
            const Ic = id === "notes" ? Bell : ChatsCircle;
            return (
              <button key={id} type="button" role="tab" aria-selected={tab === id} className={`ib-tab${tab === id ? " on" : ""}`} onClick={() => onTab(id)}>
                <Ic size={16} weight={tab === id ? "fill" : "regular"} />
                <span>{t(id === "notes" ? "ib.tab.notes" : "ib.tab.support")}</span>
                {n > 0 && <b className="ib-tab-n">{n > 9 ? "9+" : n}</b>}
              </button>
            );
          })}
        </div>
      </section>

      {!user ? (
        <div className="ib-signin">
          <span className="ib-signin-ic"><Lock size={22} weight="duotone" /></span>
          <b>{t("ib.signIn.title")}</b>
          <p>{t("ib.signIn.text")}</p>
          {onOpenAccount && (
            <button type="button" className="ib-btn" onClick={onOpenAccount}><SignIn size={16} weight="bold" />{t("ib.signIn.go")}</button>
          )}
        </div>
      ) : tab === "notes" ? <NotesPanel onSupport={() => onTab("support")} /> : <SupportChat />}
    </div>
  );
}

/* ───────── notifications ───────── */

function NotesPanel({ onSupport }: { onSupport: () => void }) {
  const { t, locale } = useI18n();
  const { state, markAllRead } = useInbox();
  // What was unread when the list opened stays highlighted while it is open.
  const [fresh, setFresh] = useState<Set<string>>(() => new Set());
  const notes = state?.notifications ?? null;

  // Seeing the list reads it; the cards stay marked "new" while it is open.
  useEffect(() => {
    if (!notes?.some((n) => !n.read)) return;
    setFresh((f) => new Set([...f, ...notes.filter((n) => !n.read).map((n) => n.id)]));
    void markAllRead();
  }, [notes, markAllRead]);

  if (!notes) return <div className="ib-loading"><CircleNotch size={20} className="spin" /></div>;
  if (!notes.length) {
    return (
      <div className="ib-empty">
        <span className="ib-empty-art" aria-hidden>
          <BellSimpleZ size={30} weight="duotone" />
          <i className="z1">z</i><i className="z2">z</i>
        </span>
        <b>{t("ib.empty.title")}</b>
        <p>{t("ib.empty.text")}</p>
        <button type="button" className="ib-btn ghost" onClick={onSupport}><ChatsCircle size={16} weight="bold" />{t("ib.empty.ask")}</button>
      </div>
    );
  }
  return (
    <ul className="ib-notes">
      {notes.map((n, i) => <NoteCard key={n.id} n={n} fresh={fresh.has(n.id)} locale={locale} delay={i} />)}
    </ul>
  );
}

const LONG = 220;

function NoteCard({ n, fresh, locale, delay }: { n: Note; fresh: boolean; locale: Locale; delay: number }) {
  const { t } = useI18n();
  const [open, setOpen] = useState(false);
  const long = n.body.length > LONG;
  const at = Date.parse(n.createdAt);
  return (
    <li className={`ib-note k-${n.kind}${fresh ? " fresh" : ""}`} style={{ animationDelay: `${Math.min(delay, 6) * 50}ms` }}>
      <span className="ib-note-ic"><KindIcon kind={n.kind} size={18} /></span>
      <div className="ib-note-main">
        <div className="ib-note-top">
          <span className="ib-kind">{t(`ib.kind.${n.kind}` as MessageKey)}</span>
          <time dateTime={n.createdAt} title={fullTime(at, locale)}>{relativeTime(at, locale)}</time>
          {fresh && <span className="ib-new">{t("ib.new")}</span>}
        </div>
        <b className="ib-note-title">{n.title}</b>
        <p className={`ib-note-body${long && !open ? " clamp" : ""}`}>{n.body}</p>
        <div className="ib-note-foot">
          {long && (
            <button type="button" className="ib-more" onClick={() => setOpen(!open)}>{open ? t("ib.less") : t("ib.more")}</button>
          )}
          {n.link && (
            <button type="button" className="ib-link" onClick={() => openExternal(n.link!.url)}>
              {n.link.label || t("ib.open")} <ArrowSquareOut size={13} weight="bold" />
            </button>
          )}
        </div>
      </div>
    </li>
  );
}

/* ───────── support ───────── */

interface Pending {
  key: string;
  body: string;
  picture: Picture | null;
  state: "sending" | "failed";
  error?: string;
}

const TOPICS: { id: string; icon: Icon }[] = [
  { id: "pay", icon: CreditCard },
  { id: "bug", icon: Bug },
  { id: "idea", icon: Lightbulb },
  { id: "help", icon: Question },
];

const POLL_MS = 8_000;

/** The team answers fastest in the Tashkent daytime. */
const teamAwake = (now = new Date()) => {
  const h = (now.getUTCHours() + 5) % 24;
  return h >= 9 && h < 22;
};

const dayKey = (iso: string) => new Date(iso).toDateString();

function SupportChat() {
  const { t, locale } = useI18n();
  const { state, setThread } = useInbox();
  const [messages, setMessages] = useState<SupportMessage[] | null>(null);
  const [pending, setPending] = useState<Pending[]>([]);
  const [text, setText] = useState("");
  const [error, setError] = useState(false);
  const [pic, setPic] = useState<Picture | null>(null);
  const [picBusy, setPicBusy] = useState(false);
  const [picError, setPicError] = useState<string | null>(null);
  const [drag, setDrag] = useState(false);
  const [viewer, setViewer] = useState<string | null>(null);
  const lastId = useRef(0);
  const endRef = useRef<HTMLDivElement>(null);
  const boxRef = useRef<HTMLTextAreaElement>(null);
  const thread = state?.support ?? null;

  const merge = (more: SupportMessage[]) => {
    if (!more.length) return;
    lastId.current = Math.max(lastId.current, ...more.map((m) => m.id));
    setMessages((cur) => {
      const known = new Set((cur ?? []).map((m) => m.id));
      return [...(cur ?? []), ...more.filter((m) => !known.has(m.id))];
    });
  };

  // The conversation: all of it once, then only what is new.
  useEffect(() => {
    let alive = true;
    const load = (first: boolean) => getSupport(locale, first ? 0 : lastId.current).then((r) => {
      if (!alive) return;
      if (first) setMessages(r.messages);
      merge(r.messages);
      setThread(r.thread);
      setError(false);
      if (r.thread.unread > 0) readSupport(locale).then((x) => alive && setThread(x.thread)).catch(() => {});
    }).catch(() => alive && first && setError(true));
    void load(true);
    const id = window.setInterval(() => { if (document.visibilityState === "visible") void load(false); }, POLL_MS);
    return () => {
      alive = false;
      window.clearInterval(id);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [locale, setThread]);

  const count = (messages?.length ?? 0) + pending.length;
  useLayoutEffect(() => {
    endRef.current?.scrollIntoView({ block: "end" });
  }, [count]);

  // The textarea grows with the text, up to a point.
  useLayoutEffect(() => {
    const el = boxRef.current;
    if (!el) return;
    el.style.height = "auto";
    el.style.height = `${Math.min(el.scrollHeight, 140)}px`;
  }, [text]);

  const deliver = async (p: Pending) => {
    setPending((xs) => xs.map((x) => (x.key === p.key ? { ...x, state: "sending", error: undefined } : x)));
    try {
      const r = await sendSupport(locale, p.body, p.picture ? { data: p.picture.data, w: p.picture.w, h: p.picture.h } : undefined);
      if (p.picture && r.message.image) rememberImage(r.message.id, p.picture.url);
      merge([r.message]);
      setThread(r.thread);
      setPending((xs) => xs.filter((x) => x.key !== p.key));
    } catch (err) {
      const msg = err instanceof ApiError ? err.serverMessage : undefined;
      setPending((xs) => xs.map((x) => (x.key === p.key ? { ...x, state: "failed", error: msg } : x)));
    }
  };

  const attach = async (file: File | null) => {
    if (!file) return;
    setPicError(null);
    setPicBusy(true);
    try {
      const next = await preparePicture(file);
      setPic((old) => {
        if (old) URL.revokeObjectURL(old.url);
        return next;
      });
      boxRef.current?.focus();
    } catch (err) {
      setPicError(err instanceof PictureProblem && err.kind === "big" ? t("ib.imgBig", { mb: IMAGE_MAX_MB }) : t("ib.imgBad"));
    } finally {
      setPicBusy(false);
    }
  };
  const dropPic = () => {
    setPic((old) => {
      if (old) URL.revokeObjectURL(old.url);
      return null;
    });
  };
  const onPaste = (e: ClipboardEvent<HTMLTextAreaElement>) => {
    const items = Array.from(e.clipboardData?.items ?? []).filter((i) => i.kind === "file").map((i) => i.getAsFile()).filter((f): f is File => !!f);
    const file = pictureIn(e.clipboardData?.files) ?? pictureIn(items);
    if (!file) return;
    e.preventDefault();
    void attach(file);
  };
  const onDrag = (e: DragEvent<HTMLDivElement>, on: boolean) => {
    if (!Array.from(e.dataTransfer?.types ?? []).includes("Files")) return;
    e.preventDefault();
    setDrag(on);
  };
  const onDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setDrag(false);
    const file = pictureIn(e.dataTransfer?.files);
    if (file) void attach(file);
    else if (e.dataTransfer?.files?.length) setPicError(t("ib.imgBad"));
  };

  const send = () => {
    const body = text.trim();
    if ((!body && !pic) || body.length > SUPPORT_MAX || picBusy) return;
    const p: Pending = { key: `p${Date.now()}`, body, picture: pic, state: "sending" };
    setPending((xs) => [...xs, p]);
    setText("");
    setPic(null);
    setPicError(null);
    void deliver(p);
    boxRef.current?.focus();
  };

  const onKey = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      send();
    }
  };

  const pickTopic = (id: string) => {
    setText(t(`ib.topic.${id}.text` as MessageKey));
    window.setTimeout(() => {
      const el = boxRef.current;
      if (!el) return;
      el.focus();
      el.setSelectionRange(el.value.length, el.value.length);
    }, 0);
  };

  const awake = teamAwake();
  const teamRead = thread?.teamReadAt ? Date.parse(thread.teamReadAt) : 0;
  const lastMine = useMemo(() => [...(messages ?? [])].reverse().find((m) => m.author === "user")?.id, [messages]);
  const nowIso = new Date().toISOString();

  return (
    <div className={`ib-chat${drag ? " dragging" : ""}`} onDragOver={(e) => onDrag(e, true)} onDragEnter={(e) => onDrag(e, true)}
      onDragLeave={(e) => { if (e.currentTarget === e.target) setDrag(false); }} onDrop={onDrop}>
      {drag && <div className="ib-drop" aria-hidden><ImageSquare size={34} weight="duotone" /><b>{t("ib.drop")}</b></div>}
      {viewer && <Viewer url={viewer} onClose={() => setViewer(null)} />}
      <div className="ib-agent">
        <span className="ib-agent-av"><QalamNib height={22} /><i className={awake ? "on" : ""} /></span>
        <span className="ib-agent-txt">
          <b>{t("ib.team")}</b>
          <small>{awake ? t("ib.online") : t("ib.offline")}</small>
        </span>
      </div>

      <div className="ib-msgs" aria-live="polite">
        <Bubble author="admin" body={t("ib.hello")} at={messages?.[0]?.createdAt ?? nowIso} locale={locale} intro />
        {messages === null && !error && <div className="ib-loading"><CircleNotch size={18} className="spin" /></div>}
        {error && (
          <div className="ib-chat-err"><WarningCircle size={16} weight="fill" />{t("ib.loadFail")}</div>
        )}
        {messages?.length === 0 && pending.length === 0 && (
          <div className="ib-topics">
            <span>{t("ib.topics")}</span>
            <div>
              {TOPICS.map(({ id, icon: Ic }) => (
                <button key={id} type="button" className="ib-topic" onClick={() => pickTopic(id)}>
                  <Ic size={14} weight="bold" />{t(`ib.topic.${id}` as MessageKey)}
                </button>
              ))}
            </div>
          </div>
        )}
        {messages?.map((m, i) => {
          const prev = messages[i - 1];
          const newDay = !prev || dayKey(prev.createdAt) !== dayKey(m.createdAt);
          return (
            <div key={m.id} className="ib-row-wrap">
              {newDay && <DaySep iso={m.createdAt} locale={locale} />}
              <Bubble author={m.author} body={m.body} at={m.createdAt} locale={locale} onView={setViewer}
                image={m.image ? { id: m.id, w: m.image.w, h: m.image.h } : undefined}
                tail={!messages[i + 1] || messages[i + 1]!.author !== m.author}
                status={m.author === "user" && m.id === lastMine ? (teamRead >= Date.parse(m.createdAt) ? "seen" : "sent") : undefined} />
            </div>
          );
        })}
        {pending.map((p) => (
          <div key={p.key} className="ib-row-wrap">
            <Bubble author="user" body={p.body} at={nowIso} locale={locale} tail status={p.state} onView={setViewer}
              image={p.picture ? { url: p.picture.url, w: p.picture.w, h: p.picture.h } : undefined} />
            {p.state === "failed" && (
              <button type="button" className="ib-retry" onClick={() => void deliver(p)}>
                <WarningCircle size={13} weight="fill" />{p.error ?? t("ib.failed")}
              </button>
            )}
          </div>
        ))}
        {thread?.status === "closed" && (messages?.length ?? 0) > 0 && <div className="ib-closed"><Checks size={14} weight="bold" />{t("ib.closed")}</div>}
        <div ref={endRef} />
      </div>

      <div className="ib-composer">
        {(pic || picBusy || picError) && (
          <div className="ib-attached">
            {picError ? (
              <span className="ib-pic-err"><WarningCircle size={15} weight="fill" />{picError}
                <button type="button" onClick={() => setPicError(null)} aria-label={t("pn.close")}><X size={12} weight="bold" /></button>
              </span>
            ) : picBusy ? (
              <span className="ib-pic loading"><CircleNotch size={18} className="spin" /></span>
            ) : pic ? (
              <span className="ib-pic">
                <img src={pic.url} alt="" onClick={() => setViewer(pic.url)} />
                <span className="ib-pic-meta"><b>{t("ib.image")}</b><small>{pic.w}×{pic.h} · {formatBytes(pic.size)}</small></span>
                <button type="button" className="ib-pic-x" onClick={dropPic} aria-label={t("ib.remove")}><X size={12} weight="bold" /></button>
              </span>
            ) : null}
          </div>
        )}
        {/* The file field itself lies over the clip, unseen, and takes the click: Office on Mac opens
            the file picker only for a click on the field, never for one made from code. */}
        <label className="ib-clip" title={t("ib.attachHint")}>
          <Paperclip size={19} weight="bold" aria-hidden />
          <input type="file" accept="image/*" className="ib-file" aria-label={t("ib.attach")}
            onChange={(e) => { void attach(e.target.files?.[0] ?? null); e.target.value = ""; }} />
        </label>
        <textarea ref={boxRef} rows={1} value={text} maxLength={SUPPORT_MAX} placeholder={pic ? t("ib.captionPh") : t("ib.placeholder")}
          onChange={(e) => setText(e.target.value)} onKeyDown={onKey} onPaste={onPaste} aria-label={t("ib.placeholder")} />
        <button type="button" className="ib-send" disabled={(!text.trim() && !pic) || picBusy} onClick={send} aria-label={t("ib.send")}>
          <ArrowUp size={18} weight="bold" />
        </button>
        <small className="ib-hint">
          <span>{t("ib.hint")}</span>
          {text.length > SUPPORT_MAX * 0.8 && <span className={text.length >= SUPPORT_MAX ? "over" : ""}>{text.length}/{SUPPORT_MAX}</span>}
        </small>
      </div>
    </div>
  );
}

function DaySep({ iso, locale }: { iso: string; locale: Locale }) {
  const { t } = useI18n();
  const d = new Date(iso);
  const today = new Date();
  const yesterday = new Date(Date.now() - 86_400_000);
  const label = d.toDateString() === today.toDateString() ? t("ib.today")
    : d.toDateString() === yesterday.toDateString() ? t("ib.yesterday")
    : relativeTime(d.getTime(), locale).replace(/,.*$/, "");
  return <div className="ib-day"><span>{label}</span></div>;
}

type BubbleImage = { id?: number; url?: string; w: number | null; h: number | null };

function Bubble({ author, body, at, locale, tail = true, status, intro, image, onView }: {
  author: "user" | "admin"; body: string; at: string; locale: Locale; tail?: boolean;
  status?: "sending" | "failed" | "sent" | "seen"; intro?: boolean; image?: BubbleImage; onView?: (url: string) => void;
}) {
  const { t } = useI18n();
  const d = new Date(at);
  const clock = `${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
  return (
    <div className={`ib-row ${author === "user" ? "me" : "team"}${tail ? " tail" : ""}${intro ? " intro" : ""}`}>
      {author === "admin" && <span className="ib-av" aria-hidden>{tail ? <QalamNib height={16} /> : null}</span>}
      <div className={`ib-bubble${status === "failed" ? " failed" : ""}${image ? " has-pic" : ""}${image && !body ? " pic-only" : ""}`}>
        {image && <BubblePic image={image} onView={onView} sending={status === "sending"} />}
        {body && <span className="ib-text">{body}</span>}
        {!intro && (
          <span className="ib-meta" title={fullTime(d.getTime(), locale)}>
            {clock}
            {status === "sending" && <CircleNotch size={11} className="spin" aria-label={t("ib.sending")} />}
            {status === "sent" && <Check size={12} weight="bold" aria-label={t("ib.sent")} />}
            {status === "seen" && <Checks size={13} weight="bold" className="seen" aria-label={t("ib.seen")} />}
          </span>
        )}
      </div>
    </div>
  );
}

/** A picture in a message: space kept at its shape while it loads; a tap opens it large. */
function BubblePic({ image, onView, sending }: { image: BubbleImage; onView?: (url: string) => void; sending?: boolean }) {
  const { t } = useI18n();
  const [url, setUrl] = useState<string | null>(image.url ?? null);
  const [failed, setFailed] = useState(false);
  useEffect(() => {
    if (image.url || image.id == null) return undefined;
    let live = true;
    supportImageUrl(image.id).then((u) => live && setUrl(u), () => live && setFailed(true));
    return () => { live = false; };
  }, [image.id, image.url]);
  const ratio = image.w && image.h ? Math.min(Math.max(image.h / image.w, 0.3), 2.2) : 0.62;
  return (
    <button type="button" className={`ib-bpic${url ? "" : " wait"}${sending ? " sending" : ""}`} style={{ aspectRatio: `${1 / ratio}` }}
      onClick={() => url && onView?.(url)} aria-label={t("ib.image")} disabled={!url}>
      {url ? <img src={url} alt="" /> : failed ? <span className="ib-bpic-fail"><ImageSquare size={22} />{t("ib.imgFail")}</span> : <CircleNotch size={20} className="spin" />}
    </button>
  );
}

/** The picture large, over the pane; a tap or Esc closes it. */
function Viewer({ url, onClose }: { url: string; onClose: () => void }) {
  const { t } = useI18n();
  useEffect(() => {
    const on = (e: globalThis.KeyboardEvent) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", on);
    return () => window.removeEventListener("keydown", on);
  }, [onClose]);
  return (
    <div className="ib-viewer" role="dialog" aria-modal="true" onClick={onClose}>
      <button type="button" className="ib-viewer-x" onClick={onClose} aria-label={t("pn.close")}><X size={18} weight="bold" /></button>
      <img src={url} alt="" onClick={(e) => e.stopPropagation()} />
    </div>
  );
}
