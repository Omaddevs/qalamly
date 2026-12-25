// Xabarnomalar: write a notification for the add-in — to everyone, paying or free accounts, one
// app's users, or a single account — and watch it on a live copy of the task pane while typing.
// Below, everything sent: how many it reaches, how many read it, and taking one back.

import { useEffect, useRef, useState, type ReactNode } from "react";
import {
  ArrowSquareOut, Bell, CalendarBlank, Gift, Lightbulb, LinkSimple, MagnifyingGlass, Megaphone, PaperPlaneTilt,
  Sparkle, TelegramLogo, Trash, Users as UsersIcon, WarningCircle, X,
} from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, type Audience, type NewNote, type NoteKind, type Product, type SentNote } from "./api";
import { QalamNib } from "../components/Logo";
import { openUser } from "./nav";
import { ago, dateTime, displayName, fmt, pct } from "./format";
import { Avatar, Card, Empty, ErrorBox, Field, Modal, PageHead, Pager, RefreshButton, Skeleton, useAction, useLoad } from "./ui";

const TITLE_MAX = 120;
const BODY_MAX = 2000;

export const KIND_META: Record<NoteKind, { label: string; icon: ReactNode; small: ReactNode }> = {
  info: { label: "Maʼlumot", icon: <Lightbulb size={18} weight="fill" />, small: <Lightbulb size={14} weight="fill" /> },
  update: { label: "Yangilik", icon: <Sparkle size={18} weight="fill" />, small: <Sparkle size={14} weight="fill" /> },
  promo: { label: "Maxsus taklif", icon: <Gift size={18} weight="fill" />, small: <Gift size={14} weight="fill" /> },
  warning: { label: "Muhim", icon: <WarningCircle size={18} weight="fill" />, small: <WarningCircle size={14} weight="fill" /> },
};
const AUDIENCE_LABEL: Record<Audience, string> = { all: "Hammaga", paid: "Obunachilarga", free: "Bepul foydalanuvchilarga", user: "Bitta foydalanuvchiga" };

/** Ready texts to start from. */
const PRESETS: { label: string; kind: NoteKind; title: string; body: string }[] = [
  { label: "Yangi funksiya", kind: "update", title: "Yangi imkoniyat: …", body: "Salom! Qalamly'da yangi imkoniyat paydo boʻldi: …\n\nSinab koʻring va fikringizni Yordam boʻlimida yozing." },
  { label: "Chegirma", kind: "promo", title: "Faqat shu hafta: −20%", body: "Pro tarifiga obuna boʻling va 20% tejang. Taklif yakshanbagacha amal qiladi." },
  { label: "Texnik ishlar", kind: "warning", title: "Qisqa texnik tanaffus", body: "Bugun 23:00–23:30 da server yangilanadi. Bu vaqtda AI funksiyalar ishlamasligi mumkin." },
  { label: "Rahmat", kind: "info", title: "Biz bilan ekaningiz uchun rahmat!", body: "Qalamly'dan foydalanayotganingiz uchun rahmat. Taklif va savollaringizni Yordam boʻlimida kutamiz." },
];

type Target = { id: string; name: string | null; email: string | null; phone: string | null };

function readPresetTarget(): Target | null {
  try {
    const raw = sessionStorage.getItem("qalamly.admin.noteTo");
    sessionStorage.removeItem("qalamly.admin.noteTo");
    return raw ? (JSON.parse(raw) as Target) : null;
  } catch {
    return null;
  }
}

export function NotificationsPage() {
  const [page, setPage] = useState(1);
  const list = useLoad(() => admin.notes(page), [page]);
  return (
    <div className="ad-page">
      <PageHead title="Xabarnomalar" sub="Add-in foydalanuvchilariga eʼlon, yangilik va takliflar — qoʻngʻiroqcha orqali darhol yetib boradi">
        <RefreshButton onClick={list.reload} busy={list.busy} />
      </PageHead>
      <Composer onSent={() => { setPage(1); list.reload(); }} />
      <Card title="Yuborilganlar" sub="Qamrov — kimga koʻrinadi; oʻqilgan — kim ochib koʻrgan">
        {list.error && !list.data ? <ErrorBox error={list.error} onRetry={list.reload} /> : !list.data ? <Skeleton h={160} /> : list.data.items.length === 0 ? (
          <Empty>Hali hech narsa yuborilmagan. Birinchi xabarni yuqorida yozing.</Empty>
        ) : (
          <>
            <ul className="ad-sent">
              {list.data.items.map((n) => <SentRow key={n.id} n={n} onChange={list.reload} />)}
            </ul>
            <Pager page={list.data.page} pages={Math.ceil(list.data.total / list.data.limit)} total={list.data.total} onPage={setPage} />
          </>
        )}
      </Card>
    </div>
  );
}

function Composer({ onSent }: { onSent: () => void }) {
  const preset = useRef(readPresetTarget()).current;
  const [kind, setKind] = useState<NoteKind>("update");
  const [audience, setAudience] = useState<Audience>(preset ? "user" : "all");
  const [target, setTarget] = useState<Target | null>(preset);
  const [app, setApp] = useState<"" | Product>("");
  const [title, setTitle] = useState("");
  const [body, setBody] = useState("");
  const [linkOn, setLinkOn] = useState(false);
  const [url, setUrl] = useState("");
  const [label, setLabel] = useState("");
  const [days, setDays] = useState<number | null>(null);
  const [telegram, setTelegram] = useState(true);
  const [reach, setReach] = useState<number | null>(null);
  const [confirm, setConfirm] = useState(false);
  const { busy, run } = useAction();

  useEffect(() => {
    if (audience === "user" && !target) { setReach(0); return; }
    let live = true;
    const id = window.setTimeout(() => {
      admin.noteAudience(audience, app, target?.id).then((r) => live && setReach(r.count), () => live && setReach(null));
    }, 200);
    return () => { live = false; window.clearTimeout(id); };
  }, [audience, app, target]);

  const urlOk = !linkOn || /^https:\/\/[^\s]+\.[^\s]+$/.test(url.trim());
  const ready = title.trim() && body.trim() && title.length <= TITLE_MAX && body.length <= BODY_MAX && urlOk && (audience !== "user" || target);

  const payload = (): NewNote => ({
    audience, userId: audience === "user" ? target?.id : undefined, app, kind, title: title.trim(), body: body.trim(),
    link: linkOn && url.trim() ? { url: url.trim(), label: label.trim() } : null, days, telegram: audience === "user" && telegram,
  });

  const send = async () => {
    setConfirm(false);
    const r = await run(() => admin.sendNote(payload()), "Yuborildi! Foydalanuvchilar bir daqiqa ichida koʻradi.");
    if (!r) return;
    setTitle("");
    setBody("");
    setUrl("");
    setLabel("");
    setLinkOn(false);
    onSent();
  };

  const usePreset = (p: (typeof PRESETS)[number]) => {
    setKind(p.kind);
    setTitle(p.title);
    setBody(p.body);
  };

  return (
    <div className="ad-nt-grid">
      <Card title={<span className="ad-row-gap"><Megaphone size={17} weight="duotone" /> Yangi xabarnoma</span>} sub="Matn oddiy: qator tashlash saqlanadi">
        <div className="ad-presets">
          {PRESETS.map((p) => <button key={p.label} type="button" className="ad-chip" onClick={() => usePreset(p)}>{KIND_META[p.kind].small} {p.label}</button>)}
        </div>

        <span className="ad-field-label">Turi</span>
        <div className="ad-kinds">
          {(Object.keys(KIND_META) as NoteKind[]).map((k) => (
            <button key={k} type="button" className={`ad-kind k-${k}${kind === k ? " on" : ""}`} onClick={() => setKind(k)}>
              <span>{KIND_META[k].icon}</span>{KIND_META[k].label}
            </button>
          ))}
        </div>

        <div className="ad-form-row">
          <Field label="Kimga">
            <select className="ad-select ad-w100" value={audience} onChange={(e) => setAudience(e.target.value as Audience)}>
              {(Object.keys(AUDIENCE_LABEL) as Audience[]).map((a) => <option key={a} value={a}>{AUDIENCE_LABEL[a]}</option>)}
            </select>
          </Field>
          <Field label="Ilova">
            <select className="ad-select ad-w100" value={app} onChange={(e) => setApp(e.target.value as "" | Product)}>
              <option value="">Barcha ilovalar</option>
              <option value="word">Faqat Word</option>
              <option value="excel">Faqat Excel</option>
              <option value="powerpoint">Faqat PowerPoint</option>
            </select>
          </Field>
          <Field label="Muddat">
            <select className="ad-select ad-w100" value={days ?? ""} onChange={(e) => setDays(e.target.value ? Number(e.target.value) : null)}>
              <option value="">Doimiy</option>
              <option value="1">1 kun</option>
              <option value="3">3 kun</option>
              <option value="7">1 hafta</option>
              <option value="30">1 oy</option>
            </select>
          </Field>
        </div>

        {audience === "user" && <UserPicker value={target} onChange={setTarget} />}

        <Field label="Sarlavha" hint={<Counter n={title.length} max={TITLE_MAX} />}>
          <input className="ad-input" value={title} onChange={(e) => setTitle(e.target.value)} maxLength={TITLE_MAX + 20} placeholder="Masalan: Excel uchun yangi formulalar" />
        </Field>
        <Field label="Matn" hint={<Counter n={body.length} max={BODY_MAX} />}>
          <textarea className="ad-input" rows={5} value={body} onChange={(e) => setBody(e.target.value)} maxLength={BODY_MAX + 50}
            placeholder="Nima oʻzgardi, foydalanuvchi nima qilishi kerak…" />
        </Field>

        <label className="ad-check ad-mb"><input type="checkbox" checked={linkOn} onChange={(e) => setLinkOn(e.target.checked)} /> <LinkSimple size={15} /> Havola tugmasi qoʻshish</label>
        {linkOn && (
          <div className="ad-form-row">
            <Field label="Havola (https://…)" hint={!urlOk ? <span className="ad-bad-ink">Toʻliq https:// manzil kiriting</span> : undefined}>
              <input className="ad-input" value={url} onChange={(e) => setUrl(e.target.value)} placeholder="https://qalamly.uz/…" />
            </Field>
            <Field label="Tugma matni">
              <input className="ad-input" value={label} onChange={(e) => setLabel(e.target.value)} maxLength={40} placeholder="Batafsil" />
            </Field>
          </div>
        )}
        {audience === "user" && (
          <label className="ad-check ad-mb"><input type="checkbox" checked={telegram} onChange={(e) => setTelegram(e.target.checked)} /> <TelegramLogo size={15} weight="fill" className="m-telegram" /> Telegramga ham yuborish (hisob ulangan boʻlsa)</label>
        )}

        <div className="ad-nt-send">
          <span className="ad-reach">
            <UsersIcon size={16} weight="duotone" />
            {reach == null ? "…" : <><b>{fmt(reach)}</b> ta hisobga boradi</>}
            {app && <span className="ad-badge">{PRODUCT_LABEL[app]}</span>}
          </span>
          <button className="ad-btn ad-btn-primary" disabled={!ready || busy} onClick={() => (audience === "user" ? void send() : setConfirm(true))}>
            <PaperPlaneTilt size={16} weight="bold" /> {busy ? "Yuborilmoqda…" : "Yuborish"}
          </button>
        </div>
      </Card>

      <Card title="Jonli koʻrinish" sub="Add-in'da aynan shunday chiqadi" className="ad-pv-card">
        <Preview kind={kind} title={title} body={body} link={linkOn && url ? (label.trim() || "Batafsil") : null} />
      </Card>

      {confirm && (
        <Modal title="Yuborishni tasdiqlang" onClose={() => setConfirm(false)} footer={
          <>
            <button className="ad-btn" onClick={() => setConfirm(false)}>Bekor qilish</button>
            <button className="ad-btn ad-btn-primary" onClick={() => void send()}><PaperPlaneTilt size={16} /> Ha, yuborish</button>
          </>
        }>
          <p><b>{AUDIENCE_LABEL[audience]}</b>{app ? ` (${PRODUCT_LABEL[app]})` : ""} — <b>{fmt(reach ?? 0)}</b> ta hisob bu xabarni qoʻngʻiroqchada koʻradi.</p>
          <p className="ad-muted ad-mt">Keyin “Yuborilganlar”dan qaytarib olish mumkin.</p>
        </Modal>
      )}
    </div>
  );
}

function Counter({ n, max }: { n: number; max: number }) {
  return <span className={n > max ? "ad-bad-ink" : n > max * 0.85 ? "ad-warn-ink" : ""}>{n} / {max}</span>;
}

function UserPicker({ value, onChange }: { value: Target | null; onChange: (t: Target | null) => void }) {
  const [q, setQ] = useState("");
  const [items, setItems] = useState<Target[]>([]);
  useEffect(() => {
    if (q.trim().length < 2) { setItems([]); return; }
    let live = true;
    const id = window.setTimeout(() => {
      admin.users({ q: q.trim(), filter: "all", method: "", app: "", platform: "", sort: "seen", page: 1, limit: 6 })
        .then((r) => live && setItems(r.items), () => live && setItems([]));
    }, 250);
    return () => { live = false; window.clearTimeout(id); };
  }, [q]);
  if (value) {
    return (
      <div className="ad-picked">
        <Avatar name={value.name} fallback={value.email ?? value.phone} size={28} />
        <span><b>{displayName(value)}</b><small className="ad-muted">{value.email ?? value.phone}</small></span>
        <button className="ad-btn ad-btn-icon ad-btn-ghost ad-btn-sm" onClick={() => onChange(null)} aria-label="Boshqasini tanlash"><X size={14} /></button>
      </div>
    );
  }
  return (
    <div className="ad-picker">
      <div className="ad-search">
        <MagnifyingGlass size={16} />
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Ism, email yoki telefon…" autoFocus />
      </div>
      {items.length > 0 && (
        <ul className="ad-people">
          {items.map((u) => (
            <li key={u.id} onClick={() => { onChange(u); setQ(""); }}>
              <Avatar name={u.name} fallback={u.email ?? u.phone} size={28} />
              <div className="ad-people-main"><b>{displayName(u)}</b><span className="ad-muted">{u.email ?? u.phone}</span></div>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

/** A small copy of the task pane: the header with the bell, the card under it, and the list item. */
function Preview({ kind, title, body, link }: { kind: NoteKind; title: string; body: string; link: string | null }) {
  const t = title.trim() || "Sarlavha shu yerda";
  const b = body.trim() || "Xabar matni shu yerda koʻrinadi. Foydalanuvchi uni qoʻngʻiroqcha orqali yoki ekran tepasidagi kartada oʻqiydi.";
  return (
    <div className="ad-pv">
      <div className="ad-pv-pane">
        <div className="ad-pv-head">
          <span className="ad-pv-brand"><QalamNib height={18} /><span className="wm-qalam">qalam</span><span className="wm-ly">ly</span></span>
          <span className="ad-pv-bell"><Bell size={17} weight="duotone" /><i>1</i></span>
        </div>
        <div className={`ad-pv-toast k-${kind}`} key={kind}>
          <span className="ad-pv-ic">{KIND_META[kind].icon}</span>
          <span className="ad-pv-txt">
            <small>{KIND_META[kind].label}</small>
            <b>{t}</b>
            <span>{b}</span>
            <em>Ochish →</em>
          </span>
          <span className="ad-pv-timer" />
        </div>
        <div className="ad-pv-label">Xabarlar boʻlimida</div>
        <div className={`ad-pv-note k-${kind}`}>
          <span className="ad-pv-ic sm">{KIND_META[kind].small}</span>
          <span className="ad-pv-txt">
            <span className="ad-pv-top"><small>{KIND_META[kind].label}</small><i>Yangi</i><time>hozir</time></span>
            <b>{t}</b>
            <span className="ad-pv-body">{b}</span>
            {link && <span className="ad-pv-link">{link} <ArrowSquareOut size={11} weight="bold" /></span>}
          </span>
        </div>
      </div>
    </div>
  );
}

function SentRow({ n, onChange }: { n: SentNote; onChange: () => void }) {
  const { busy, run } = useAction();
  const [ask, setAsk] = useState(false);
  const rate = n.reach ? Math.min(1, n.reads / n.reach) : 0;
  const remove = async () => {
    setAsk(false);
    if (await run(() => admin.deleteNote(n.id), "Qaytarib olindi")) onChange();
  };
  return (
    <li className={`ad-sent-row k-${n.kind}${n.expired ? " expired" : ""}`}>
      <span className="ad-sent-ic">{KIND_META[n.kind].icon}</span>
      <div className="ad-sent-main">
        <div className="ad-sent-top">
          <b>{n.title}</b>
          <span className="ad-badge">{n.audience === "user" ? "Shaxsiy" : AUDIENCE_LABEL[n.audience]}</span>
          {n.app && <span className="ad-badge">{PRODUCT_LABEL[n.app]}</span>}
          {n.expired ? <span className="ad-badge warn">Muddati tugagan</span> : n.expiresAt ? <span className="ad-badge"><CalendarBlank size={11} /> {dateTime(n.expiresAt)} gacha</span> : null}
        </div>
        <p className="ad-sent-body">{n.body}</p>
        <div className="ad-sent-foot ad-muted">
          <span title={dateTime(n.createdAt)}>{ago(n.createdAt)}</span>
          {n.user && <button className="ad-link" onClick={() => openUser(n.user!.id)}>{displayName(n.user)}</button>}
          {n.link && <a className="ad-link" href={n.link.url} target="_blank" rel="noreferrer">{n.link.label || n.link.url}</a>}
        </div>
      </div>
      <div className="ad-sent-stats">
        <span><b>{fmt(n.reads)}</b> / {fmt(n.reach)} oʻqidi</span>
        <div className="ad-meter"><div style={{ width: `${rate * 100}%` }} /></div>
        <small className="ad-muted">{pct(rate)}</small>
      </div>
      <button className="ad-btn ad-btn-icon ad-btn-ghost" disabled={busy} onClick={() => setAsk(true)} title="Qaytarib olish" aria-label="Qaytarib olish"><Trash size={16} /></button>
      {ask && (
        <Modal title="Qaytarib olinsinmi?" onClose={() => setAsk(false)} footer={
          <>
            <button className="ad-btn" onClick={() => setAsk(false)}>Yoʻq</button>
            <button className="ad-btn ad-btn-danger-solid" onClick={() => void remove()}><Trash size={16} /> Qaytarib olish</button>
          </>
        }>
          <p>“{n.title}” hech kimga koʻrinmay qoladi. Oʻqiganlar sonini ham koʻra olmaysiz.</p>
        </Modal>
      )}
    </li>
  );
}
