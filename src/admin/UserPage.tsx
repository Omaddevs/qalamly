// One account: profile, plan, AI limit and usage, sign-in methods, devices, and every admin action
// (Pro, limit, block, sign out, password, edit, delete) with the log of what was done.

import { useMemo, useState, type ReactNode } from "react";
import {
  ArrowCounterClockwise, ArrowLeft, Copy, Crown, DeviceMobile, Gauge, GoogleLogo, Key, LinkBreak, NotePencil, PencilSimple, Prohibit,
  ShieldCheck, SignOut, TelegramLogo, Trash, UserCircle,
} from "@phosphor-icons/react";
import { admin, type AdminUser, type AuditEntry, type UserDetail } from "./api";
import { DayBars } from "./charts";
import { ACTION_LABEL, ago, compact, dateOnly, dateTime, daysLeft, deviceOf, displayName, FIELD_LABEL, fmt, PLAN_LABEL } from "./format";
import { Avatar, Card, ErrorBox, Field, Kpi, Modal, PlanBadge, RefreshButton, Skeleton, useAction, useLoad, useToast } from "./ui";

type Dialog = null | "plan" | "limit" | "block" | "edit" | "password" | "delete";
const DAY_MS = 86_400_000;

export function UserPage({ id }: { id: string }) {
  const d = useLoad(() => admin.user(id), [id]);
  const [dialog, setDialog] = useState<Dialog>(null);
  const close = () => setDialog(null);
  const done = () => {
    setDialog(null);
    d.reload();
  };

  return (
    <div className="ad-page">
      <div className="ad-back">
        <button className="ad-btn ad-btn-ghost" onClick={() => (window.location.hash = "users")}><ArrowLeft size={16} /> Foydalanuvchilar</button>
        <RefreshButton onClick={d.reload} busy={d.busy} />
      </div>
      {d.error && !d.data ? <ErrorBox error={d.error} onRetry={d.reload} /> : d.data ? (
        <Body d={d.data} open={setDialog} reload={d.reload} />
      ) : (
        <><Skeleton h={150} /><Skeleton h={300} /></>
      )}
      {d.data && dialog === "plan" && <PlanDialog u={d.data.user} onClose={close} onDone={done} />}
      {d.data && dialog === "limit" && <LimitDialog d={d.data} onClose={close} onDone={done} />}
      {d.data && dialog === "block" && <BlockDialog u={d.data.user} onClose={close} onDone={done} />}
      {d.data && dialog === "edit" && <EditDialog u={d.data.user} onClose={close} onDone={done} />}
      {d.data && dialog === "password" && <PasswordDialog u={d.data.user} onClose={close} onDone={done} />}
      {d.data && dialog === "delete" && <DeleteDialog u={d.data.user} onClose={close} />}
    </div>
  );
}

function Body({ d, open, reload }: { d: UserDetail; open: (x: Dialog) => void; reload: () => void }) {
  const u = d.user;
  const toast = useToast();
  const act = useAction();
  const copy = (text: string) => navigator.clipboard.writeText(text).then(() => toast("Nusxalandi"));

  const usage = useMemo(() => {
    const byDay = new Map(d.usage.map((r) => [r.day, r]));
    const out = [];
    for (let i = 29; i >= 0; i--) {
      const day = new Date(Date.now() - i * DAY_MS).toISOString().slice(0, 10);
      out.push({ day, value: byDay.get(day)?.units ?? 0 });
    }
    return out;
  }, [d.usage]);
  const usedPct = d.quota.limit ? Math.min(1, d.quota.used / d.quota.limit) : 1;

  return (
    <>
      {/* ───── header ───── */}
      <section className={`ad-card ad-profile ${u.blocked ? "is-blocked" : ""}`}>
        <Avatar name={u.name} fallback={u.email ?? u.phone} url={u.avatarUrl} size={64} />
        <div className="ad-profile-main">
          <div className="ad-profile-title">
            <h1>{displayName(u)}</h1>
            <PlanBadge plan={u.plan} />
            {u.blocked && <span className="ad-badge bad"><Prohibit size={12} weight="bold" /> Bloklangan</span>}
          </div>
          <div className="ad-profile-meta">
            {u.email && <span>{u.email}</span>}
            {u.phone && <span>{u.phone}</span>}
            <button className="ad-chip" onClick={() => copy(u.id)} title="ID ni nusxalash"><Copy size={12} /> {u.id}</button>
          </div>
          <div className="ad-profile-meta ad-muted">
            <span>Roʻyxatdan oʻtgan: {dateTime(u.createdAt)}</span>
            <span>Oxirgi faollik: {ago(u.lastSeenAt)}</span>
          </div>
          {u.blocked && (
            <div className="ad-alert bad">
              <Prohibit size={18} />
              <span><b>{dateTime(u.blockedAt)}</b> da bloklangan{u.blockedReason ? <>: “{u.blockedReason}”</> : null}</span>
            </div>
          )}
        </div>
        <div className="ad-profile-actions">
          <button className="ad-btn ad-btn-primary" onClick={() => open("plan")}><Crown size={16} weight="bold" /> Tarif</button>
          <button className="ad-btn" onClick={() => open("edit")}><PencilSimple size={16} /> Tahrirlash</button>
          {u.blocked ? (
            <button className="ad-btn" disabled={act.busy} onClick={() => act.run(() => admin.unblock(u.id), "Blokdan chiqarildi").then((r) => r && reload())}>
              <ShieldCheck size={16} /> Blokdan chiqarish
            </button>
          ) : (
            <button className="ad-btn ad-btn-danger" onClick={() => open("block")}><Prohibit size={16} /> Bloklash</button>
          )}
        </div>
      </section>

      {/* ───── numbers ───── */}
      <div className="ad-kpis">
        <Kpi accent label="Tarif" icon={<Crown size={15} weight="bold" />} value={PLAN_LABEL[u.plan] ?? u.plan}
          foot={u.plan === "free" ? (u.storedPlan !== "free" ? <>Pro muddati tugagan: {dateOnly(u.planExpiresAt)}</> : "Bepul tarif")
            : u.planExpiresAt ? <>{dateOnly(u.planExpiresAt)} gacha · <b>{daysLeft(u.planExpiresAt)} kun</b></> : "Muddatsiz"} />
        <div className="ad-card ad-kpi">
          <div className="ad-kpi-top">
            <span className="ad-kpi-label"><span className="ad-kpi-ic"><Gauge size={15} weight="bold" /></span>Bugungi limit</span>
            {u.dailyUnits != null && <span className="ad-badge pro" title="Admin belgilagan shaxsiy limit">shaxsiy</span>}
          </div>
          <b className="ad-kpi-value">{fmt(d.quota.used)} <small>/ {fmt(d.quota.limit)}</small></b>
          <div className="ad-meter"><div style={{ width: `${usedPct * 100}%` }} className={usedPct >= 1 ? "full" : ""} /></div>
          <p className="ad-kpi-foot">{fmt(d.quota.requests)} ta soʻrov bugun</p>
        </div>
        <Kpi label="Jami AI soʻrovlar" value={fmt(d.allTime.requests)} foot={<>{fmt(d.allTime.units)} birlik · {d.allTime.days} kun faol</>} />
        <Kpi label="Jami tokenlar" value={compact(d.allTime.inputTokens + d.allTime.outputTokens)}
          foot={<>kirish {compact(d.allTime.inputTokens)} · chiqish {compact(d.allTime.outputTokens)}</>} />
      </div>

      <div className="ad-grid-2 ad-grid-wide">
        <Card title="AI sarfi" sub="Oxirgi 30 kun, birliklarda" right={
          <div className="ad-row-gap">
            <button className="ad-btn ad-btn-sm" onClick={() => open("limit")}><Gauge size={14} /> Limit</button>
            <button className="ad-btn ad-btn-sm" disabled={act.busy || !d.quota.used}
              onClick={() => act.run(() => admin.resetUsage(u.id), "Bugungi sarf nolga tushirildi").then((r) => r && reload())}>
              <ArrowCounterClockwise size={14} /> Bugunni tiklash
            </button>
          </div>
        }>
          <DayBars data={usage} unit="birlik" />
          {d.usage.length > 0 && (
            <details className="ad-details">
              <summary>Kunlar jadvali</summary>
              <table className="ad-table compact">
                <thead><tr><th>Kun</th><th className="num">Soʻrov</th><th className="num">Birlik</th><th className="num">Kirish tok.</th><th className="num">Chiqish tok.</th></tr></thead>
                <tbody>
                  {[...d.usage].reverse().map((r) => (
                    <tr key={r.day}><td>{r.day}</td><td className="num">{fmt(r.requests)}</td><td className="num">{fmt(r.units)}</td><td className="num">{fmt(r.inputTokens)}</td><td className="num">{fmt(r.outputTokens)}</td></tr>
                  ))}
                </tbody>
              </table>
            </details>
          )}
        </Card>

        <Card title="Kirish usullari" right={<button className="ad-btn ad-btn-sm" onClick={() => open("password")}><Key size={14} /> Parol</button>}>
          <ul className="ad-logins">
            <LoginRow on={u.linked.google} label="Google" detail={u.linked.google ? u.email ?? "ulangan" : "ulanmagan"} canUnlink={d.methods.length > 1 || !d.methods.includes("google")}
              onUnlink={() => act.run(() => admin.unlink(u.id, "google"), "Google uzildi").then((r) => r && reload())} busy={act.busy} />
            <LoginRow on={u.linked.telegram} label="Telegram" detail={u.linked.telegram ? `ID ${u.telegramId}` : "ulanmagan"} canUnlink={d.methods.length > 1 || !d.methods.includes("telegram")}
              onUnlink={() => act.run(() => admin.unlink(u.id, "telegram"), "Telegram uzildi").then((r) => r && reload())} busy={act.busy} />
            <LoginRow on={u.linked.password} label="Parol" detail={u.linked.password ? "oʻrnatilgan" : "yoʻq"} canUnlink={d.methods.length > 1 || !d.methods.includes("password")}
              onUnlink={() => act.run(() => admin.unlink(u.id, "password"), "Parol olib tashlandi").then((r) => r && reload())} busy={act.busy} />
          </ul>
          <div className="ad-sub-title">Izoh (faqat adminlar koʻradi)</div>
          <NoteEditor u={u} onSaved={reload} />
        </Card>
      </div>

      <div className="ad-grid-2">
        <Card title="Qurilmalar va sessiyalar" sub={`${d.sessions.length} ta faol sessiya`} right={
          d.sessions.length > 0 && (
            <button className="ad-btn ad-btn-sm ad-btn-danger" disabled={act.busy}
              onClick={() => confirm("Bu foydalanuvchi hamma qurilmalardan chiqarilsinmi?") && act.run(() => admin.logoutUser(u.id), "Hamma qurilmalardan chiqarildi").then((r) => r && reload())}>
              <SignOut size={14} /> Hammasidan chiqarish
            </button>
          )
        }>
          {d.sessions.length ? (
            <ul className="ad-sessions">
              {d.sessions.map((s) => (
                <li key={s.family}>
                  <span className="ad-session-ic"><DeviceMobile size={18} /></span>
                  <div>
                    <b>{deviceOf(s.userAgent)}</b>
                    <span className="ad-muted">{s.ip ?? "IP nomaʼlum"} · kirgan {dateOnly(s.startedAt)} · oxirgi {ago(s.lastUsedAt)}</span>
                  </div>
                  <button className="ad-btn ad-btn-sm ad-btn-ghost" disabled={act.busy}
                    onClick={() => act.run(() => admin.endSession(u.id, s.family), "Sessiya tugatildi").then((r) => r && reload())}>Tugatish</button>
                </li>
              ))}
            </ul>
          ) : <p className="ad-muted ad-pad">Faol sessiya yoʻq.</p>}
        </Card>

        <Card title="Admin harakatlari" sub="Bu hisobda nima oʻzgartirilgan">
          {d.audit.length ? <AuditList items={d.audit} /> : <p className="ad-muted ad-pad">Hali hech narsa oʻzgartirilmagan.</p>}
        </Card>
      </div>

      <section className="ad-card ad-danger-zone">
        <div>
          <h2>Hisobni oʻchirish</h2>
          <p className="ad-muted">Hisob, sessiyalar va AI tarixi butunlay oʻchadi. Qaytarib boʻlmaydi.</p>
        </div>
        <button className="ad-btn ad-btn-danger" onClick={() => open("delete")}><Trash size={16} /> Oʻchirish</button>
      </section>
    </>
  );
}

function LoginRow({ on, label, detail, canUnlink, onUnlink, busy }: { on: boolean; label: string; detail: string; canUnlink: boolean; onUnlink: () => void; busy: boolean }) {
  return (
    <li className={on ? "on" : ""}>
      <span className={`ad-login-ic ${label === "Google" ? "m-google" : label === "Telegram" ? "m-telegram" : ""}`}>
        {label === "Google" ? <GoogleLogo size={15} weight="bold" /> : label === "Telegram" ? <TelegramLogo size={15} weight="fill" /> : <Key size={15} weight="bold" />}
      </span>
      <b>{label}</b>
      <span className="ad-muted">{detail}</span>
      {on && (
        <button className="ad-btn ad-btn-sm ad-btn-ghost" disabled={busy || !canUnlink} title={canUnlink ? "Uzish" : "Yagona kirish usulini uzib boʻlmaydi"}
          onClick={() => confirm(`${label} bu hisobdan uzilsinmi?`) && onUnlink()}>
          <LinkBreak size={14} /> Uzish
        </button>
      )}
    </li>
  );
}

function NoteEditor({ u, onSaved }: { u: AdminUser; onSaved: () => void }) {
  const [note, setNote] = useState(u.note ?? "");
  const { busy, run } = useAction();
  const dirty = note !== (u.note ?? "");
  return (
    <div className="ad-note">
      <textarea className="ad-input" rows={3} value={note} onChange={(e) => setNote(e.target.value)} placeholder="Masalan: toʻlov qildi, 3 oy Pro berildi" maxLength={2000} />
      {dirty && (
        <button className="ad-btn ad-btn-sm ad-btn-primary" disabled={busy} onClick={() => run(() => admin.updateUser(u.id, { note: note || null }), "Izoh saqlandi").then((r) => r && onSaved())}>
          <NotePencil size={14} /> Saqlash
        </button>
      )}
    </div>
  );
}

export function AuditList({ items, withUser }: { items: AuditEntry[]; withUser?: boolean }) {
  return (
    <ul className="ad-audit">
      {items.map((a) => (
        <li key={a.id}>
          <span className="ad-audit-dot" />
          <div>
            <b>{ACTION_LABEL[a.action] ?? a.action}</b>
            {withUser && a.userId && (
              <button className="ad-link" onClick={() => (window.location.hash = `users/${encodeURIComponent(a.userId!)}`)}>
                {a.userName || a.userEmail || a.userPhone || (a.detail?.email as string | undefined) || a.userId}
              </button>
            )}
            <AuditDetail a={a} />
            <span className="ad-muted">{dateTime(a.at)}{a.ip ? ` · ${a.ip}` : ""}</span>
          </div>
        </li>
      ))}
    </ul>
  );
}

function AuditDetail({ a }: { a: AuditEntry }) {
  const d = a.detail;
  if (!d) return null;
  const show = (v: unknown) => (v == null || v === "" ? "—" : String(v));
  let text: ReactNode = null;
  if (a.action === "user.plan") {
    const to = d.to as { plan: string; expiresAt: string | null };
    text = <>→ {PLAN_LABEL[to.plan] ?? to.plan}{to.plan !== "free" ? (to.expiresAt ? `, ${dateOnly(to.expiresAt)} gacha` : ", muddatsiz") : ""}</>;
  } else if (a.action === "user.update") {
    text = Object.entries(d).map(([k, v]) => {
      const c = v as { from: unknown; to: unknown };
      return <span key={k} className="ad-audit-change">{FIELD_LABEL[k] ?? k}: {show(c.from)} → {show(c.to)}</span>;
    });
  } else if (a.action === "user.block" && d.reason) text = <>Sabab: {show(d.reason)}</>;
  else if (a.action === "user.unlink") text = <>{show(d.method)}</>;
  else if (a.action === "user.reset_usage") text = <>Avval {show(d.used)} birlik</>;
  else if (a.action === "settings.limits") {
    const to = d.to as { free: number; pro: number };
    text = <>Bepul {to.free}, Pro {to.pro} birlik/kun</>;
  } else if (a.action === "user.create") text = <>{show(d.login)} · {PLAN_LABEL[String(d.plan)] ?? show(d.plan)}</>;
  else if (a.action === "user.delete") text = <>{[d.name, d.email, d.phone].filter(Boolean).map(String).join(" · ")}</>;
  else if (a.action === "users.export") text = <>{show(d.rows)} qator</>;
  return text ? <span className="ad-audit-detail">{text}</span> : null;
}

/* ───────── dialogs ───────── */

interface DialogProps {
  onClose: () => void;
  onDone: () => void;
}

function PlanDialog({ u, onClose, onDone }: DialogProps & { u: AdminUser }) {
  const [mode, setMode] = useState<"add" | "until" | "forever" | "free">(u.plan === "free" ? "add" : "add");
  const [days, setDays] = useState(30);
  const [until, setUntil] = useState(() => (u.planExpiresAt ?? new Date(Date.now() + 30 * DAY_MS).toISOString()).slice(0, 10));
  const { busy, run } = useAction();
  const save = async () => {
    const body = mode === "free" ? { plan: "free" as const }
      : mode === "forever" ? { plan: "pro" as const, expiresAt: null }
      : mode === "until" ? { plan: "pro" as const, expiresAt: new Date(`${until}T23:59:59+05:00`).toISOString() }
      : { plan: "pro" as const, days };
    if (await run(() => admin.setPlan(u.id, body), "Tarif yangilandi")) onDone();
  };
  const base = u.plan !== "free" && u.planExpiresAt ? Math.max(Date.parse(u.planExpiresAt), Date.now()) : Date.now();
  return (
    <Modal title="Tarifni boshqarish" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy} onClick={save}>Saqlash</button>
      </>
    }>
      <p className="ad-muted">Hozir: <b>{PLAN_LABEL[u.plan] ?? u.plan}</b>{u.plan !== "free" && (u.planExpiresAt ? `, ${dateOnly(u.planExpiresAt)} gacha` : ", muddatsiz")}</p>
      <div className="ad-choices">
        <Choice on={mode === "add"} onClick={() => setMode("add")} title="Pro qoʻshish" sub="Qolgan muddatga kun qoʻshiladi" />
        <Choice on={mode === "until"} onClick={() => setMode("until")} title="Sanagacha Pro" sub="Aniq tugash sanasi" />
        <Choice on={mode === "forever"} onClick={() => setMode("forever")} title="Muddatsiz Pro" sub="Oʻzingiz bekor qilguncha" />
        <Choice on={mode === "free"} onClick={() => setMode("free")} title="Bepulga oʻtkazish" sub="Pro darhol tugaydi" />
      </div>
      {mode === "add" && (
        <>
          <div className="ad-presets">
            {[7, 30, 90, 180, 365].map((n) => <button key={n} className={`ad-chip ${days === n ? "on" : ""}`} onClick={() => setDays(n)}>{n === 365 ? "1 yil" : `${n} kun`}</button>)}
          </div>
          <Field label="Kun" hint={<>Tugaydi: <b>{dateOnly(new Date(base + days * DAY_MS).toISOString())}</b></>}>
            <input className="ad-input" type="number" min={1} max={3650} value={days} onChange={(e) => setDays(Math.max(1, Number(e.target.value)))} />
          </Field>
        </>
      )}
      {mode === "until" && (
        <Field label="Tugash sanasi (Toshkent vaqti bilan kun oxirigacha)">
          <input className="ad-input" type="date" value={until} min={new Date().toISOString().slice(0, 10)} onChange={(e) => setUntil(e.target.value)} />
        </Field>
      )}
    </Modal>
  );
}

function Choice({ on, onClick, title, sub }: { on: boolean; onClick: () => void; title: string; sub: string }) {
  return (
    <button className={`ad-choice ${on ? "on" : ""}`} onClick={onClick} type="button">
      <b>{title}</b>
      <span>{sub}</span>
    </button>
  );
}

function LimitDialog({ d, onClose, onDone }: DialogProps & { d: UserDetail }) {
  const [custom, setCustom] = useState(d.user.dailyUnits != null);
  const [value, setValue] = useState(d.user.dailyUnits ?? d.planLimit);
  const { busy, run } = useAction();
  const save = async () => {
    if (await run(() => admin.updateUser(d.user.id, { dailyUnits: custom ? value : null }), "Limit saqlandi")) onDone();
  };
  return (
    <Modal title="Kunlik AI limiti" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy} onClick={save}>Saqlash</button>
      </>
    }>
      <div className="ad-choices two">
        <Choice on={!custom} onClick={() => setCustom(false)} title="Tarif boʻyicha" sub={`${fmt(d.planLimit)} birlik/kun`} />
        <Choice on={custom} onClick={() => setCustom(true)} title="Shaxsiy limit" sub="Faqat shu foydalanuvchi uchun" />
      </div>
      {custom && (
        <Field label="Birlik kuniga" hint="0 — AI butunlay oʻchiq. Har kuni UTC yarim tunda yangilanadi.">
          <input className="ad-input" type="number" min={0} max={1_000_000} value={value} onChange={(e) => setValue(Math.max(0, Number(e.target.value)))} autoFocus />
        </Field>
      )}
    </Modal>
  );
}

function BlockDialog({ u, onClose, onDone }: DialogProps & { u: AdminUser }) {
  const [reason, setReason] = useState("");
  const { busy, run } = useAction();
  const save = async () => {
    if (await run(() => admin.block(u.id, reason), "Foydalanuvchi bloklandi")) onDone();
  };
  return (
    <Modal title={`${displayName(u)} — bloklash`} onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-danger-solid" disabled={busy} onClick={save}><Prohibit size={16} /> Bloklash</button>
      </>
    }>
      <p>Hamma qurilmalardan darhol chiqariladi. Blokdan chiqarmaguningizcha kira olmaydi va AI ishlata olmaydi.</p>
      <Field label="Sabab (ixtiyoriy, faqat adminlar koʻradi)">
        <input className="ad-input" value={reason} onChange={(e) => setReason(e.target.value)} maxLength={300} autoFocus placeholder="Masalan: spam, limitni suisteʼmol qilish" />
      </Field>
    </Modal>
  );
}

function EditDialog({ u, onClose, onDone }: DialogProps & { u: AdminUser }) {
  const [name, setName] = useState(u.name ?? "");
  const [email, setEmail] = useState(u.email ?? "");
  const [phone, setPhone] = useState(u.phone ?? "");
  const { busy, run } = useAction();
  const save = async () => {
    const patch: Parameters<typeof admin.updateUser>[1] = {};
    if (name.trim() !== (u.name ?? "")) patch.name = name.trim() || null;
    if (email.trim() !== (u.email ?? "")) patch.email = email.trim() || null;
    if (phone.trim() !== (u.phone ?? "")) patch.phone = phone.trim() || null;
    if (!Object.keys(patch).length) return onClose();
    if (await run(() => admin.updateUser(u.id, patch), "Profil saqlandi")) onDone();
  };
  return (
    <Modal title="Profilni tahrirlash" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy} onClick={save}>Saqlash</button>
      </>
    }>
      <Field label="Ism"><input className="ad-input" value={name} onChange={(e) => setName(e.target.value)} maxLength={80} autoFocus /></Field>
      <Field label="Email" hint="Login sifatida ishlatiladi — boshqa hisobda boʻlmasligi kerak."><input className="ad-input" type="email" value={email} onChange={(e) => setEmail(e.target.value)} /></Field>
      <Field label="Telefon" hint="+998 XX XXX XX XX"><input className="ad-input" value={phone} onChange={(e) => setPhone(e.target.value)} /></Field>
    </Modal>
  );
}

function PasswordDialog({ u, onClose, onDone }: DialogProps & { u: AdminUser }) {
  const [password, setPassword] = useState(() => suggestPassword());
  const [signOut, setSignOut] = useState(true);
  const toast = useToast();
  const { busy, run } = useAction();
  const save = async () => {
    if (await run(() => admin.setPassword(u.id, password, signOut), "Yangi parol oʻrnatildi")) onDone();
  };
  const noLogin = !u.email && !u.phone;
  return (
    <Modal title={u.linked.password ? "Parolni yangilash" : "Parol oʻrnatish"} onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy || password.length < 8 || noLogin} onClick={save}>Saqlash</button>
      </>
    }>
      {noLogin && <div className="ad-alert bad">Bu hisobda email ham, telefon ham yoʻq — parol bilan kirib boʻlmaydi. Avval profilga email yoki telefon qoʻshing.</div>}
      <p className="ad-muted">Foydalanuvchi {u.email ?? u.phone ?? "—"} va shu parol bilan kira oladi. Parolni unga xavfsiz yoʻl bilan yuboring.</p>
      <Field label="Yangi parol" hint="Kamida 8 belgi">
        <div className="ad-input-group">
          <input className="ad-input mono" value={password} onChange={(e) => setPassword(e.target.value)} autoComplete="off" />
          <button className="ad-btn" type="button" onClick={() => setPassword(suggestPassword())}>Yangi</button>
          <button className="ad-btn" type="button" onClick={() => navigator.clipboard.writeText(password).then(() => toast("Nusxalandi"))}><Copy size={15} /></button>
        </div>
      </Field>
      <label className="ad-check"><input type="checkbox" checked={signOut} onChange={(e) => setSignOut(e.target.checked)} /> Hamma qurilmalardan chiqarish</label>
    </Modal>
  );
}

function suggestPassword(): string {
  const abc = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const bytes = crypto.getRandomValues(new Uint8Array(12));
  return Array.from(bytes, (b) => abc[b % abc.length]).join("");
}

function DeleteDialog({ u, onClose }: { u: AdminUser; onClose: () => void }) {
  const [typed, setTyped] = useState("");
  const { busy, run } = useAction();
  const expected = u.email ?? u.phone ?? u.id;
  const del = async () => {
    if (await run(() => admin.deleteUser(u.id), "Hisob oʻchirildi")) window.location.hash = "users";
  };
  return (
    <Modal title="Hisobni oʻchirish" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-danger-solid" disabled={busy || typed.trim() !== expected} onClick={del}><Trash size={16} /> Butunlay oʻchirish</button>
      </>
    }>
      <div className="ad-alert bad"><UserCircle size={18} /> <span><b>{displayName(u)}</b> hisobi, sessiyalari va AI tarixi oʻchadi. Buni qaytarib boʻlmaydi.</span></div>
      <Field label={`Tasdiqlash uchun yozing: ${expected}`}>
        <input className="ad-input mono" value={typed} onChange={(e) => setTyped(e.target.value)} autoFocus autoComplete="off" />
      </Field>
    </Modal>
  );
}
