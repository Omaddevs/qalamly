// Yordam: the support inbox. Conversations on the left (unanswered first), the open one on the
// right with who the user is (plan, app, platform), the messages, and an answer box with ready
// replies. New messages arrive by themselves: the list is asked every 15 s, the open
// conversation every 5 s.

import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ClipboardEvent, type DragEvent, type KeyboardEvent } from "react";
import {
  ArrowLeft, ArrowSquareOut, ChatsCircle, Check, Checks, CircleNotch, ImageSquare, Lifebuoy, LockSimple, LockSimpleOpen, MagnifyingGlass,
  PaperPlaneTilt, Paperclip, TelegramLogo, UserCircle, X,
} from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, type ListedThread, type Product, type SupportDetail, type SupportMsg } from "./api";
import { QalamNib } from "../components/Logo";
import { formatBytes, IMAGE_MAX_MB, pictureIn, PictureProblem, preparePicture, type Picture } from "../services/inbox/picture";
import { openSupport, openUser } from "./nav";
import { ago, APP_LABEL, countryName, dateOnly, dateTime, displayName, flag, PLATFORM_LABEL } from "./format";
import { Avatar, Empty, ErrorBox, PageHead, PlanBadge, RefreshButton, Segmented, Skeleton, useAction, useLoad, useToast } from "./ui";

type Status = "unread" | "open" | "closed" | "all";

const QUICK = [
  "Assalomu alaykum! Murojaatingiz uchun rahmat, hozir tekshirib koʻramiz.",
  "Toʻlovingiz tasdiqlandi, obunangiz faol. Yaxshi ishlashingizni tilaymiz!",
  "Iltimos, xato qaysi amalda va qachon chiqqanini batafsilroq yozing.",
  "Muammo tuzatildi. Add-in'ni yopib qayta oching — hammasi ishlashi kerak.",
  "Taklifingiz uchun katta rahmat! Uni rejamizga qoʻshdik.",
];

const LIST_MS = 15_000;
const THREAD_MS = 5_000;

export function SupportPage({ userId }: { userId: string | null }) {
  const [status, setStatus] = useState<Status>("open");
  const [q, setQ] = useState("");
  const [query, setQuery] = useState("");
  const list = useLoad(() => admin.threads({ status, q: query, page: 1 }), [status, query]);
  const reload = list.reload;

  useEffect(() => {
    const id = window.setTimeout(() => setQuery(q.trim()), 300);
    return () => window.clearTimeout(id);
  }, [q]);
  useEffect(() => {
    const id = window.setInterval(() => { if (document.visibilityState === "visible") reload(); }, LIST_MS);
    return () => window.clearInterval(id);
  }, [reload]);

  const counts = list.data?.counts;
  return (
    <div className="ad-page ad-page-wide">
      <PageHead title="Yordam" sub="Foydalanuvchilar add-in'dan yozgan xabarlar — javobingiz ularga darhol boradi">
        <RefreshButton onClick={reload} busy={list.busy} />
      </PageHead>
      <div className={`ad-sp ${userId ? "has-thread" : ""}`}>
        <aside className="ad-card ad-sp-list">
          <div className="ad-search">
            <MagnifyingGlass size={16} />
            <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Ism, email yoki matn…" />
          </div>
          <Segmented value={status} onChange={setStatus} options={[
            { value: "open", label: "Ochiq", count: counts?.open },
            { value: "unread", label: "Javobsiz", count: counts?.unread },
            { value: "closed", label: "Yopilgan" },
            { value: "all", label: "Hammasi" },
          ]} />
          {list.error && !list.data ? <ErrorBox error={list.error} onRetry={reload} /> : !list.data ? <Skeleton h={240} /> : list.data.items.length === 0 ? (
            <Empty>{status === "unread" ? "Hammasiga javob berilgan 🎉" : "Murojaat yoʻq."}</Empty>
          ) : (
            <ul className="ad-threads">
              {list.data.items.map((t) => <ThreadItem key={t.user.id} t={t} on={t.user.id === userId} />)}
            </ul>
          )}
        </aside>
        <section className="ad-card ad-sp-thread">
          {userId ? <Conversation key={userId} userId={userId} onChange={reload} /> : (
            <div className="ad-sp-blank">
              <span><Lifebuoy size={34} weight="duotone" /></span>
              <b>Suhbatni tanlang</b>
              <p className="ad-muted">Chapdan murojaatni oching. Javobsizlari tepada turadi.</p>
            </div>
          )}
        </section>
      </div>
    </div>
  );
}

function ThreadItem({ t, on }: { t: ListedThread; on: boolean }) {
  return (
    <li className={`${on ? "on" : ""}${t.unread ? " unread" : ""}${t.status === "closed" ? " closed" : ""}`} onClick={() => openSupport(t.user.id)}>
      <Avatar name={t.user.name} fallback={t.user.email ?? t.user.phone} url={t.user.avatarUrl} size={38} />
      <div className="ad-thread-main">
        <div className="ad-thread-top">
          <b>{displayName(t.user)}</b>
          <time title={dateTime(t.updatedAt)}>{ago(t.updatedAt)}</time>
        </div>
        <div className="ad-thread-sub">
          <span>{t.lastAuthor === "admin" ? <><Checks size={13} className={t.userUnread ? "" : "seen"} /> Siz: </> : null}{t.lastText}</span>
          {t.unread > 0 && <b className="ad-unread">{t.unread}</b>}
          {t.status === "closed" && <LockSimple size={13} className="ad-muted" />}
        </div>
      </div>
    </li>
  );
}

function Conversation({ userId, onChange }: { userId: string; onChange: () => void }) {
  const toast = useToast();
  const [d, setD] = useState<SupportDetail | null>(null);
  const [error, setError] = useState<Error | null>(null);
  const [text, setText] = useState("");
  const [telegram, setTelegram] = useState(false);
  const [sending, setSending] = useState(false);
  const [pic, setPic] = useState<Picture | null>(null);
  const [drag, setDrag] = useState(false);
  const [viewer, setViewer] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const act = useAction();
  const lastId = useRef(0);
  const endRef = useRef<HTMLDivElement>(null);
  const boxRef = useRef<HTMLTextAreaElement>(null);

  const merge = useCallback((next: SupportDetail, more: SupportMsg[]) => {
    if (more.length) lastId.current = Math.max(lastId.current, ...more.map((m) => m.id));
    setD((cur) => {
      if (!cur) return next;
      const known = new Set(cur.messages.map((m) => m.id));
      return { ...next, messages: [...cur.messages, ...more.filter((m) => !known.has(m.id))] };
    });
  }, []);

  useEffect(() => {
    let live = true;
    const load = (first: boolean) => admin.thread(userId, first ? 0 : lastId.current).then((r) => {
      if (!live) return;
      merge(r, r.messages);
      setError(null);
      if (first) setTelegram(false);
      // Opening reads the conversation (and new messages in it): the list's counts change.
      if (first || r.messages.some((m) => m.author === "user")) onChange();
    }, (e: unknown) => live && first && setError(e instanceof Error ? e : new Error(String(e))));
    void load(true);
    const id = window.setInterval(() => { if (document.visibilityState === "visible") void load(false); }, THREAD_MS);
    return () => {
      live = false;
      window.clearInterval(id);
    };
  }, [userId, merge, onChange]);

  const count = d?.messages.length ?? 0;
  useLayoutEffect(() => {
    endRef.current?.scrollIntoView({ block: "end" });
  }, [count]);
  useLayoutEffect(() => {
    const el = boxRef.current;
    if (!el) return;
    el.style.height = "auto";
    el.style.height = `${Math.min(el.scrollHeight, 220)}px`;
  }, [text]);

  const attach = async (file: File | null) => {
    if (!file) return;
    try {
      const next = await preparePicture(file);
      setPic((old) => {
        if (old) URL.revokeObjectURL(old.url);
        return next;
      });
      boxRef.current?.focus();
    } catch (e) {
      toast(e instanceof PictureProblem && e.kind === "big" ? `Rasm ${IMAGE_MAX_MB} MB dan katta` : "Bu faylni rasm sifatida ochib boʻlmadi", "err");
    }
  };
  const onPaste = (e: ClipboardEvent<HTMLTextAreaElement>) => {
    const file = pictureIn(e.clipboardData?.files);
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
    void attach(pictureIn(e.dataTransfer?.files));
  };

  const send = async () => {
    const body = text.trim();
    if ((!body && !pic) || sending) return;
    setSending(true);
    try {
      const r = await admin.reply(userId, body, telegram, pic ? { data: pic.data, w: pic.w, h: pic.h } : undefined);
      if (pic && r.message.image) remember(r.message.id, pic.url);
      setPic(null);
      setText("");
      merge({ ...(d as SupportDetail), thread: r.thread }, [r.message]);
      if (telegram && !r.telegram) toast("Add-in'ga yuborildi, Telegramga yetmadi", "err");
      onChange();
    } catch (e) {
      toast(e instanceof Error ? e.message : String(e), "err");
    } finally {
      setSending(false);
      boxRef.current?.focus();
    }
  };
  const onKey = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) {
      e.preventDefault();
      void send();
    }
  };
  const setStatus = async (status: "open" | "closed") => {
    const r = await act.run(() => admin.setThreadStatus(userId, status), status === "closed" ? "Murojaat yopildi" : "Qayta ochildi");
    if (r && d) {
      setD({ ...d, thread: r.thread });
      onChange();
    }
  };

  const lastMine = useMemo(() => [...(d?.messages ?? [])].reverse().find((m) => m.author === "admin")?.id, [d?.messages]);

  if (error && !d) return <ErrorBox error={error} />;
  if (!d) return <Skeleton h={420} />;
  const u = d.user;
  const subs = Object.entries(u.subscriptions).filter(([, s]) => s?.active) as [Product, { expiresAt: string; unitsLeft: number }][];
  const readAt = d.thread?.userReadAt ? Date.parse(d.thread.userReadAt) : 0;

  return (
    <div className={`ad-conv${drag ? " dragging" : ""}`} onDragOver={(e) => onDrag(e, true)} onDragEnter={(e) => onDrag(e, true)}
      onDragLeave={(e) => { if (e.currentTarget === e.target) setDrag(false); }} onDrop={onDrop}>
      {drag && <div className="ad-drop"><ImageSquare size={36} weight="duotone" /><b>Rasmni shu yerga tashlang</b></div>}
      {viewer && <Viewer url={viewer} onClose={() => setViewer(null)} />}
      <header className="ad-conv-head">
        <button className="ad-btn ad-btn-icon ad-btn-ghost ad-conv-back" onClick={() => (window.location.hash = "support")} aria-label="Orqaga"><ArrowLeft size={18} /></button>
        <Avatar name={u.name} fallback={u.email ?? u.phone} url={u.avatarUrl} size={40} />
        <div className="ad-conv-who">
          <b>{displayName(u)} <PlanBadge plan={u.plan} blocked={u.blocked} /></b>
          <span className="ad-muted">
            {[u.email ?? u.phone, u.app && APP_LABEL[u.app], u.platform && (PLATFORM_LABEL[u.platform] ?? u.platform), u.country && `${flag(u.country)} ${countryName(u.country)}`]
              .filter(Boolean).join(" · ")}
          </span>
        </div>
        <div className="ad-conv-tools">
          <button className="ad-btn ad-btn-sm" onClick={() => openUser(u.id)}><UserCircle size={15} /> Profil</button>
          {d.thread && (d.thread.status === "open" ? (
            <button className="ad-btn ad-btn-sm" disabled={act.busy} onClick={() => void setStatus("closed")}><LockSimple size={15} /> Yopish</button>
          ) : (
            <button className="ad-btn ad-btn-sm" disabled={act.busy} onClick={() => void setStatus("open")}><LockSimpleOpen size={15} /> Qayta ochish</button>
          ))}
        </div>
      </header>

      <div className="ad-conv-facts">
        <span>Roʻyxatdan: <b>{dateOnly(u.createdAt)}</b></span>
        <span>Oxirgi faollik: <b>{ago(u.lastSeenAt)}</b></span>
        {subs.length ? subs.map(([p, s]) => <span key={p}>{PRODUCT_LABEL[p]}: <b>{dateOnly(s.expiresAt)} gacha</b>, {s.unitsLeft} birlik</span>) : <span>Obuna yoʻq</span>}
        {u.officeVersion && <span>Office {u.officeVersion}</span>}
      </div>

      <div className="ad-conv-msgs">
        {d.messages.length === 0 && (
          <div className="ad-sp-blank small">
            <span><ChatsCircle size={28} weight="duotone" /></span>
            <b>Suhbatni siz boshlang</b>
            <p className="ad-muted">Xabaringiz foydalanuvchining add-in'ida qoʻngʻiroqcha va karta bilan chiqadi.</p>
          </div>
        )}
        {d.messages.map((m, i) => {
          const prev = d.messages[i - 1];
          const day = !prev || new Date(prev.createdAt).toDateString() !== new Date(m.createdAt).toDateString();
          const tail = !d.messages[i + 1] || d.messages[i + 1]!.author !== m.author;
          return (
            <div key={m.id} className="ad-msg-wrap">
              {day && <div className="ad-msg-day"><span>{dateOnly(m.createdAt)}</span></div>}
              <div className={`ad-msg ${m.author === "admin" ? "me" : "them"}${tail ? " tail" : ""}`}>
                {m.author === "admin" && tail && <span className="ad-msg-av"><QalamNib height={14} /></span>}
                <div className={`ad-msg-bubble${m.image ? " has-pic" : ""}`}>
                  {m.image && <MsgPic id={m.id} w={m.image.w} h={m.image.h} onView={setViewer} />}
                  {m.body && <span>{m.body}</span>}
                  <span className="ad-msg-meta" title={dateTime(m.createdAt)}>
                    {m.author === "user" && (m.app || m.platform) ? `${[m.app && (APP_LABEL[m.app] ?? m.app), m.platform && (PLATFORM_LABEL[m.platform] ?? m.platform)].filter(Boolean).join(" · ")} · ` : ""}
                    {new Date(m.createdAt).toLocaleTimeString("ru-RU", { hour: "2-digit", minute: "2-digit" })}
                    {m.author === "admin" && m.id === lastMine && (readAt >= Date.parse(m.createdAt) ? <Checks size={13} className="seen" /> : <Check size={12} />)}
                  </span>
                </div>
              </div>
            </div>
          );
        })}
        {d.thread?.status === "closed" && <div className="ad-msg-day"><span><LockSimple size={11} /> Yopilgan — foydalanuvchi yozsa qayta ochiladi</span></div>}
        <div ref={endRef} />
      </div>

      <footer className="ad-conv-compose">
        <div className="ad-quick">
          {QUICK.map((x) => <button key={x} type="button" className="ad-chip" onClick={() => { setText((cur) => (cur ? `${cur}\n${x}` : x)); boxRef.current?.focus(); }} title={x}>{x.length > 34 ? `${x.slice(0, 33)}…` : x}</button>)}
        </div>
        {pic && (
          <div className="ad-attached">
            <img src={pic.url} alt="" onClick={() => setViewer(pic.url)} />
            <span><b>Rasm</b><small className="ad-muted">{pic.w}×{pic.h} · {formatBytes(pic.size)}</small></span>
            <button className="ad-btn ad-btn-icon ad-btn-ghost ad-btn-sm" onClick={() => { URL.revokeObjectURL(pic.url); setPic(null); }} aria-label="Olib tashlash"><X size={14} /></button>
          </div>
        )}
        <div className="ad-compose-row">
          <input ref={fileRef} type="file" accept="image/png,image/jpeg,image/webp,image/gif" hidden
            onChange={(e) => { void attach(e.target.files?.[0] ?? null); e.target.value = ""; }} />
          <button className="ad-btn ad-btn-icon ad-compose-clip" onClick={() => fileRef.current?.click()} title="Rasm biriktirish (yoki Ctrl+V / tortib tashlang)" aria-label="Rasm biriktirish">
            <Paperclip size={18} />
          </button>
          <textarea onPaste={onPaste} ref={boxRef} className="ad-input" rows={2} value={text} onChange={(e) => setText(e.target.value)} onKeyDown={onKey} maxLength={2000}
            placeholder={`${displayName(u)}ga javob… (⌘/Ctrl + Enter — yuborish)`} />
          <button className="ad-btn ad-btn-primary ad-compose-send" disabled={(!text.trim() && !pic) || sending} onClick={() => void send()}>
            <PaperPlaneTilt size={17} weight="bold" /> {sending ? "…" : "Yuborish"}
          </button>
        </div>
        <div className="ad-compose-foot">
          {u.telegram ? (
            <label className="ad-check"><input type="checkbox" checked={telegram} onChange={(e) => setTelegram(e.target.checked)} /> <TelegramLogo size={15} weight="fill" className="m-telegram" /> Telegramga ham</label>
          ) : <span className="ad-muted">Telegram ulanmagan — javob faqat add-in'da</span>}
          <span className="ad-muted">{text.length} / 2000</span>
          <button className="ad-link" onClick={() => openUser(u.id)}>Hisob tafsilotlari <ArrowSquareOut size={12} /></button>
        </div>
      </footer>
    </div>
  );
}

const pics = new Map<number, Promise<string>>();
/** A picture this panel just sent: shown from memory, not downloaded again. */
const remember = (id: number, url: string) => pics.set(id, Promise.resolve(url));
const picUrl = (id: number) => {
  let p = pics.get(id);
  if (!p) {
    p = admin.supportImage(id).then((b) => URL.createObjectURL(b));
    p.catch(() => pics.delete(id));
    pics.set(id, p);
  }
  return p;
};

function MsgPic({ id, w, h, onView }: { id: number; w: number | null; h: number | null; onView: (url: string) => void }) {
  const [url, setUrl] = useState<string | null>(null);
  const [failed, setFailed] = useState(false);
  useEffect(() => {
    let live = true;
    picUrl(id).then((u) => live && setUrl(u), () => live && setFailed(true));
    return () => { live = false; };
  }, [id]);
  const ratio = w && h ? Math.min(Math.max(h / w, 0.3), 2.2) : 0.62;
  return (
    <button type="button" className={`ad-msg-pic${url ? "" : " wait"}`} style={{ aspectRatio: `${1 / ratio}` }} onClick={() => url && onView(url)} disabled={!url}>
      {url ? <img src={url} alt="" /> : failed ? <span className="ad-muted">Rasm yuklanmadi</span> : <CircleNotch size={20} className="ad-spin" />}
    </button>
  );
}

function Viewer({ url, onClose }: { url: string; onClose: () => void }) {
  useEffect(() => {
    const on = (e: globalThis.KeyboardEvent) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", on);
    return () => window.removeEventListener("keydown", on);
  }, [onClose]);
  return (
    <div className="ad-viewer" onClick={onClose}>
      <button className="ad-btn ad-btn-icon ad-viewer-x" onClick={onClose} aria-label="Yopish"><X size={18} /></button>
      <img src={url} alt="" onClick={(e) => e.stopPropagation()} />
      <a className="ad-btn ad-btn-sm ad-viewer-open" href={url} target="_blank" rel="noreferrer" onClick={(e) => e.stopPropagation()}><ArrowSquareOut size={14} /> Yangi oynada</a>
    </div>
  );
}
