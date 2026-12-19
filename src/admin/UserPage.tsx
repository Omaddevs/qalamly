// One account: profile, each app's subscription, AI limit and usage, payments, sign-in methods,
// devices, and every admin action (subscription, limit, block, sign out, password, edit, delete)
// with the log of what was done.

import { useMemo, useState, type ReactNode } from "react";
import {
  ArrowCounterClockwise, ArrowLeft, ChatCircleText, Copy, Crown, DeviceMobile, DownloadSimple, Gauge, GoogleLogo, Key, LinkBreak, NotePencil,
  Megaphone, PencilSimple, Prohibit, ShieldCheck, SignOut, TelegramLogo, Trash, UserCircle,
} from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, PRODUCTS, TIER_LABEL, TIERS, type AdminUser, type AuditEntry, type Product, type ProductPlan, type Tier, type UserDetail } from "./api";
import { notifyUser, openSupport } from "./nav";
import { PaymentStatusBadge } from "./Payments";
import { DayBars } from "./charts";
import { ACTION_LABEL, ago, APP_LABEL, compact, countryName, dateOnly, dateTime, daysLeft, deviceOf, displayName, FIELD_LABEL, flag, fmt, METHOD_LABEL, PLATFORM_LABEL } from "./format";
import { Avatar, Card, ErrorBox, Field, Kpi, Modal, PlanBadge, RefreshButton, Skeleton, useAction, useLoad, useToast } from "./ui";

type Dialog = null | "plan" | "limit" | "devices" | "block" | "edit" | "password" | "delete";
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
      {d.data && dialog === "plan" && <SubDialog d={d.data} onClose={close} onDone={done} />}
      {d.data && dialog === "limit" && <LimitDialog d={d.data} onClose={close} onDone={done} />}
      {d.data && dialog === "devices" && <DeviceLimitDialog d={d.data} onClose={close} onDone={done} />}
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
  const freeUsed = PRODUCTS.reduce((n, p) => n + d.quota.products[p].free.used, 0);
  const freeLimit = PRODUCTS.reduce((n, p) => n + d.quota.products[p].free.limit, 0);
  const usedPct = freeLimit ? Math.min(1, freeUsed / freeLimit) : 1;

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
          <button className="ad-btn ad-btn-primary" onClick={() => open("plan")}><Crown size={16} weight="bold" /> Obuna</button>
          <button className="ad-btn" onClick={() => open("edit")}><PencilSimple size={16} /> Tahrirlash</button>
          <button className="ad-btn" onClick={() => openSupport(u.id)} title="Yordam suhbati: add-in'ga (va xohlasangiz Telegramga) boradi">
            <ChatCircleText size={16} /> Xabar
          </button>
          <button className="ad-btn" onClick={() => notifyUser(u)} title="Shaxsiy bildirishnoma yuborish">
            <Megaphone size={16} /> Bildirishnoma
          </button>
          <button className="ad-btn ad-btn-icon" onClick={() => exportJson(d)} title="Hamma maʼlumotni JSON qilib yuklab olish" aria-label="JSON yuklab olish">
            <DownloadSimple size={16} />
          </button>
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
        <div className="ad-card ad-kpi accent">
          <div className="ad-kpi-top">
            <span className="ad-kpi-label"><span className="ad-kpi-ic"><Crown size={15} weight="bold" /></span>Obunalar</span>
          </div>
          <ul className="ad-subs">
            {PRODUCTS.map((p) => {
              const sub = u.subscriptions[p];
              return (
                <li key={p}>
                  <b>{PRODUCT_LABEL[p]}</b>
                  {sub?.active
                    ? <span>{dateOnly(sub.expiresAt)} gacha · {daysLeft(sub.expiresAt)} kun · <b>{fmt(sub.unitsLeft)}</b> birlik</span>
                    : <span className="ad-muted">{sub ? `Tugagan: ${dateOnly(sub.expiresAt)}` : "Bepul"}</span>}
                </li>
              );
            })}
          </ul>
        </div>
        <div className="ad-card ad-kpi">
          <div className="ad-kpi-top">
            <span className="ad-kpi-label"><span className="ad-kpi-ic"><Gauge size={15} weight="bold" /></span>Bu haftalik bepul</span>
            {u.dailyUnits != null && <span className="ad-badge pro" title="Admin belgilagan shaxsiy limit">shaxsiy</span>}
          </div>
          <b className="ad-kpi-value">{fmt(freeUsed)} <small>/ {fmt(freeLimit)}</small></b>
          <div className="ad-meter"><div style={{ width: `${usedPct * 100}%` }} className={usedPct >= 1 ? "full" : ""} /></div>
          <p className="ad-kpi-foot">
            {PRODUCTS.map((p) => `${PRODUCT_LABEL[p]} ${d.quota.products[p].free.used}/${d.quota.products[p].free.limit}`).join(" · ")} · {fmt(d.quota.requests)} soʻrov
          </p>
        </div>
        <Kpi label="Jami AI soʻrovlar" value={fmt(d.allTime.requests)} foot={<>{fmt(d.allTime.units)} birlik · {d.allTime.days} kun faol</>} />
        <Kpi label="Jami tokenlar" value={compact(d.allTime.inputTokens + d.allTime.outputTokens)}
          foot={<>kirish {compact(d.allTime.inputTokens)} · chiqish {compact(d.allTime.outputTokens)}</>} />
      </div>

      <div className="ad-grid-2 ad-grid-wide">
        <Card title="AI sarfi" sub="Oxirgi 30 kun, birliklarda" right={
          <div className="ad-row-gap">
            <button className="ad-btn ad-btn-sm" onClick={() => open("limit")}><Gauge size={14} /> Limit</button>
            <button className="ad-btn ad-btn-sm" disabled={act.busy || !freeUsed}
              onClick={() => act.run(() => admin.resetUsage(u.id), "Bu haftalik bepul sarf nolga tushirildi").then((r) => r && reload())}>
              <ArrowCounterClockwise size={14} /> Haftani tiklash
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
        <Card title="Qayerdan" sub="Roʻyxatdan oʻtish va oxirgi qurilma">
          <dl className="ad-facts">
            <Fact k="Usul">{METHOD_LABEL[u.signup.method ?? ""]}</Fact>
            <Fact k="Sana">{dateTime(u.createdAt)}</Fact>
            <Fact k="Birinchi ilova">{u.signup.app ? APP_LABEL[u.signup.app] : <span className="ad-muted">hali ishlatmagan</span>}</Fact>
            <Fact k="Platforma">{u.signup.platform ? PLATFORM_LABEL[u.signup.platform] ?? u.signup.platform : "—"}
              {u.env.platform && u.env.platform !== u.signup.platform ? <span className="ad-muted"> → hozir {PLATFORM_LABEL[u.env.platform] ?? u.env.platform}</span> : null}</Fact>
            <Fact k="Oxirgi ilova">{u.env.app ? APP_LABEL[u.env.app] : "—"}{u.env.officeVersion ? <span className="ad-muted"> · Office {u.env.officeVersion}</span> : null}</Fact>
            <Fact k="Tizim">{[u.signup.os, u.signup.browser].filter(Boolean).join(" · ") || "—"}</Fact>
            <Fact k="Davlat">{u.env.country ? <>{flag(u.env.country)} {countryName(u.env.country)}</> : "—"}
              {u.env.timezone ? <span className="ad-muted"> · {u.env.timezone}</span> : null}</Fact>
            <Fact k="Til">{u.env.lang ?? "—"}</Fact>
            <Fact k="IP (roʻyxatda)">{u.signup.ip ? <span className="mono">{u.signup.ip}</span> : "—"}</Fact>
          </dl>
        </Card>

        <Card title="Ilovalar" sub="Har bir ilovada AI, hamma vaqt">
          {d.apps.length ? (
            <table className="ad-table compact">
              <thead><tr><th>Ilova</th><th className="num">Soʻrov</th><th className="num">Birlik</th><th>Birinchi</th><th>Oxirgi</th></tr></thead>
              <tbody>
                {d.apps.map((a) => (
                  <tr key={a.product}>
                    <td><b>{PRODUCT_LABEL[a.product] ?? a.product}</b></td>
                    <td className="num">{fmt(a.requests)}</td>
                    <td className="num">{fmt(a.units)}</td>
                    <td className="ad-nowrap">{a.firstDay}</td>
                    <td className="ad-nowrap">{a.lastDay}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          ) : <p className="ad-muted ad-pad">Hali AI ishlatmagan.</p>}
          <div className="ad-sub-title">Saqlangan tarix {d.historyOn ? "" : "(sinxronlash oʻchirilgan)"}</div>
          {d.history.length ? (
            <p className="ad-pad-sm">
              {d.history.map((h) => `${APP_LABEL[h.app] ?? h.app}: ${fmt(h.n)} ${h.kind === "chat" ? "chat" : "natija"}`).join(" · ")}
            </p>
          ) : <p className="ad-muted ad-pad-sm">Serverda tarix yoʻq.</p>}
        </Card>
      </div>

      {d.payments.length > 0 && (
        <Card title="Toʻlovlar" sub={`${d.payments.length} ta`} right={
          <button className="ad-btn ad-btn-sm" onClick={() => (window.location.hash = "payments")}>Hammasi</button>
        }>
          <table className="ad-table compact">
            <thead><tr><th>Sana</th><th>Ilova</th><th className="num">Summa</th><th>Karta</th><th>Holat</th></tr></thead>
            <tbody>
              {d.payments.map((p) => (
                <tr key={p.id}>
                  <td>{dateTime(p.createdAt)}</td>
                  <td>{PRODUCT_LABEL[p.product]}</td>
                  <td className="num">{fmt(p.payAmount)}</td>
                  <td>{p.method.toUpperCase()}</td>
                  <td><PaymentStatusBadge status={p.status} />{p.reason ? <span className="ad-muted"> {p.reason}</span> : null}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      )}

      <div className="ad-grid-2">
        <Card title="Qurilmalar va sessiyalar" sub={`${d.sessions.length} ta faol qurilma`} right={
          d.sessions.length > 0 && (
            <button className="ad-btn ad-btn-sm ad-btn-danger" disabled={act.busy}
              onClick={() => confirm("Bu foydalanuvchi hamma qurilmalardan chiqarilsinmi?") && act.run(() => admin.logoutUser(u.id), "Hamma qurilmalardan chiqarildi").then((r) => r && reload())}>
              <SignOut size={14} /> Hammasidan chiqarish
            </button>
          )
        }>
          <DeviceRules d={d} onEdit={() => open("devices")} onReset={() => act.run(() => admin.resetSwaps(u.id), "Almashtirishlar nolga tushirildi").then((r) => r && reload())} busy={act.busy} />
          {d.sessions.length ? (
            <ul className="ad-sessions">
              {d.sessions.map((s) => (
                <li key={s.family}>
                  <span className="ad-session-ic"><DeviceMobile size={18} /></span>
                  <div>
                    <b>
                      {s.app ? <span className={`ad-app-dot ${s.app}`}>{APP_LABEL[s.app]}</span> : null}
                      {s.platform ? PLATFORM_LABEL[s.platform] ?? s.platform : null}
                      {s.platform ? " · " : null}{deviceOf(s.userAgent)}
                    </b>
                    <span className="ad-muted">
                      {s.ip ?? "IP nomaʼlum"} · kirgan {dateOnly(s.startedAt)} · oxirgi {ago(s.lastUsedAt)}
                      {s.device ? <> · <span className="mono" title="Qurilma ID (boshi)">#{s.device}</span></> : null}
                    </span>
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

function Fact({ k, children }: { k: string; children: ReactNode }) {
  return (
    <>
      <dt>{k}</dt>
      <dd>{children}</dd>
    </>
  );
}

/** Everything the panel knows about this account, as a JSON file. */
function exportJson(d: UserDetail) {
  const blob = new Blob([JSON.stringify({ exportedAt: new Date().toISOString(), ...d }, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = Object.assign(document.createElement("a"), { href: url, download: `qalamly-user-${d.user.id}.json` });
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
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
    const to = d.to as { expiresAt: string; units: number } | null;
    const app = PRODUCT_LABEL[d.product as Product] ?? show(d.product);
    const tier = d.tier ? ` ${TIER_LABEL[d.tier as Tier] ?? show(d.tier)}` : "";
    text = d.action === "end" ? <>{app}: obuna tugatildi</>
      : <>{app}{d.action === "add" ? `${tier} +${show(d.months)} oy` : ""} → {to ? `${dateOnly(to.expiresAt)} gacha, ${fmt(to.units)} birlik` : "—"}</>;
  } else if (a.action === "payment.approve") {
    const tier = d.tier ? ` ${TIER_LABEL[d.tier as Tier] ?? show(d.tier)}` : "";
    text = <>{PRODUCT_LABEL[d.product as Product] ?? show(d.product)}{tier} · {fmt(Number(d.amount))} soʻm · +{show(d.units)} birlik</>;
  } else if (a.action === "payment.reject") {
    text = <>{PRODUCT_LABEL[d.product as Product] ?? show(d.product)} · {show(d.reason)}</>;
  } else if (a.action === "user.update") {
    text = Object.entries(d).map(([k, v]) => {
      const c = v as { from: unknown; to: unknown };
      return <span key={k} className="ad-audit-change">{FIELD_LABEL[k] ?? k}: {show(c.from)} → {show(c.to)}</span>;
    });
  } else if (a.action === "user.block" && d.reason) text = <>Sabab: {show(d.reason)}</>;
  else if (a.action === "user.unlink") text = <>{show(d.method)}</>;
  else if (a.action === "user.reset_usage") text = <>Avval {show(d.used)} birlik</>;
  else if (a.action === "settings.plans") {
    // Saved before the three plans: one price per app.
    const to = d.to as Record<Product, Partial<ProductPlan> & { price?: number; monthlyUnits?: number }>;
    const line = (p: Product) => {
      const x = to[p];
      const tiers = x.tiers ? TIERS.map((t) => `${TIER_LABEL[t]} ${fmt(x.tiers![t].price)}/${x.tiers![t].monthlyUnits}`).join(", ")
        : `${fmt(x.price ?? 0)} soʻm, ${x.monthlyUnits ?? 0} birlik/oy`;
      return `${PRODUCT_LABEL[p]}: ${tiers}, bepul ${x.freeWeekly ?? 0}/hafta`;
    };
    text = <>{PRODUCTS.map(line).join(" · ")}</>;
  } else if (a.action === "user.create") {
    const apps = (d.products as Product[] | undefined) ?? [];
    text = <>{show(d.login)}{apps.length ? ` · ${apps.map((p) => PRODUCT_LABEL[p]).join(", ")} ${show(d.months)} oy` : ""}</>;
  }
  else if (a.action === "user.delete") text = <>{[d.name, d.email, d.phone].filter(Boolean).map(String).join(" · ")}</>;
  else if (a.action === "users.export") text = <>{show(d.rows)} qator</>;
  return text ? <span className="ad-audit-detail">{text}</span> : null;
}

/* ───────── dialogs ───────── */

interface DialogProps {
  onClose: () => void;
  onDone: () => void;
}

function SubDialog({ d, onClose, onDone }: DialogProps & { d: UserDetail }) {
  const u = d.user;
  const [product, setProduct] = useState<Product>(PRODUCTS.find((p) => u.subscriptions[p]?.active) ?? "word");
  const sub = u.subscriptions[product];
  const active = !!sub?.active;
  const [tier, setTier] = useState<Tier>("basic");
  const plan = d.plans[product].tiers[tier];
  const [mode, setMode] = useState<"add" | "set" | "end">("add");
  const [months, setMonths] = useState(1);
  const [until, setUntil] = useState(() => (active && sub ? sub.expiresAt : new Date(Date.now() + 30 * DAY_MS).toISOString()).slice(0, 10));
  const [units, setUnits] = useState(active && sub ? sub.unitsLeft : plan.monthlyUnits);
  const { busy, run } = useAction();
  const pick = (p: Product) => {
    setProduct(p);
    const s2 = u.subscriptions[p];
    setUntil((s2?.active ? s2.expiresAt : new Date(Date.now() + 30 * DAY_MS).toISOString()).slice(0, 10));
    setUnits(s2?.active ? s2.unitsLeft : d.plans[p].tiers[tier].monthlyUnits);
    if (mode === "end" && !s2?.active) setMode("add");
  };
  const save = async () => {
    const body = mode === "end" ? { action: "end" as const, product }
      : mode === "set" ? { action: "set" as const, product, expiresAt: new Date(`${until}T23:59:59+05:00`).toISOString(), units }
      : { action: "add" as const, product, tier, months };
    if (await run(() => admin.setSubscription(u.id, body), "Obuna yangilandi")) onDone();
  };
  const base = active && sub ? Math.max(Date.parse(sub.expiresAt), Date.now()) : Date.now();
  return (
    <Modal title="Obunani boshqarish" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy} onClick={save}>Saqlash</button>
      </>
    }>
      <div className="ad-presets">
        {PRODUCTS.map((p) => <button key={p} className={`ad-chip ${product === p ? "on" : ""}`} onClick={() => pick(p)}>{PRODUCT_LABEL[p]}</button>)}
      </div>
      <p className="ad-muted">
        Hozir: {active && sub ? <><b>{dateOnly(sub.expiresAt)} gacha</b>, {fmt(sub.unitsLeft)} birlik qolgan</> : <b>bepul</b>}
      </p>
      <div className="ad-choices">
        <Choice on={mode === "add"} onClick={() => setMode("add")} title="Oy qoʻshish" sub={`Har oy: ${fmt(plan.monthlyUnits)} birlik (${TIER_LABEL[tier]}), 30 kun`} />
        <Choice on={mode === "set"} onClick={() => setMode("set")} title="Aniq belgilash" sub="Tugash sanasi va birliklar" />
        {active && <Choice on={mode === "end"} onClick={() => setMode("end")} title="Obunani tugatish" sub="Darhol bepulga oʻtadi" />}
      </div>
      {mode === "add" && (
        <>
          <div className="ad-presets">
            {TIERS.map((x) => (
              <button key={x} className={`ad-chip ${tier === x ? "on" : ""}`} onClick={() => setTier(x)}>
                {TIER_LABEL[x]} · {fmt(d.plans[product].tiers[x].monthlyUnits)}
              </button>
            ))}
          </div>
          <div className="ad-presets">
            {[1, 3, 6, 12].map((n) => <button key={n} className={`ad-chip ${months === n ? "on" : ""}`} onClick={() => setMonths(n)}>{n === 12 ? "1 yil" : `${n} oy`}</button>)}
          </div>
          <p className="ad-muted ad-small">
            Tugaydi: <b>{dateOnly(new Date(base + months * 30 * DAY_MS).toISOString())}</b> · +{fmt(plan.monthlyUnits * months)} birlik
            {active ? " (hozirgisining ustiga)" : ""}
          </p>
        </>
      )}
      {mode === "set" && (
        <div className="ad-form-row">
          <Field label="Tugash sanasi (Toshkent vaqti)">
            <input className="ad-input" type="date" value={until} min={new Date().toISOString().slice(0, 10)} onChange={(e) => setUntil(e.target.value)} />
          </Field>
          <Field label="AI birliklar">
            <input className="ad-input" type="number" min={0} value={units} onChange={(e) => setUnits(Math.max(0, Number(e.target.value)))} />
          </Field>
        </div>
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

/** The device limit that applies to this account, and its device swaps of the last 30 days. */
function DeviceRules({ d, onEdit, onReset, busy }: { d: UserDetail; onEdit: () => void; onReset: () => void; busy: boolean }) {
  const { devices } = d;
  const limits = PRODUCTS.map((p) => `${PRODUCT_LABEL[p]}: ${devices.limits[p] ?? "—"}`).join(" · ");
  const hot = devices.swaps.max > 0 && devices.swaps.used >= devices.swaps.max;
  return (
    <div className={`ad-devrules${hot ? " hot" : ""}`}>
      <div className="ad-devrules-row">
        <span>
          <b>Qurilma limiti</b>
          <span className="ad-muted">{limits}{devices.override != null ? (devices.override === 0 ? " · shaxsiy: cheklanmagan" : ` · shaxsiy: ${devices.override}`) : ` · umumiy: ${devices.default || "cheklanmagan"}`}</span>
        </span>
        <button className="ad-btn ad-btn-sm" onClick={onEdit}><PencilSimple size={13} /> Oʻzgartirish</button>
      </div>
      <div className="ad-devrules-row">
        <span>
          <b>Almashtirishlar (30 kun)</b>
          <span className="ad-muted">
            {devices.swaps.used}{devices.swaps.max ? ` / ${devices.swaps.max}` : ""}
            {hot ? " · limit tugagan — akkaunt ulashilayotgan boʻlishi mumkin" : ""}
            {devices.swaps.resetAt && devices.swaps.used ? ` · ${dateOnly(devices.swaps.resetAt)} dan kamayadi` : ""}
          </span>
        </span>
        {devices.swaps.used > 0 && <button className="ad-btn ad-btn-sm ad-btn-ghost" disabled={busy} onClick={onReset}><ArrowCounterClockwise size={13} /> Nolga</button>}
      </div>
      {devices.log.length > 0 && (
        <ul className="ad-swaplog">
          {devices.log.map((l, i) => (
            <li key={i}>
              <span className="ad-muted">{dateTime(l.at)}</span>
              <span><s>{l.removed ?? "?"}</s> → <b>{l.added ?? "?"}</b></span>
              <span className="ad-muted mono">{l.ip ?? ""}</span>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

function DeviceLimitDialog({ d, onClose, onDone }: DialogProps & { d: UserDetail }) {
  const own = d.devices.override;
  const [mode, setMode] = useState<"default" | "custom" | "none">(own == null ? "default" : own === 0 ? "none" : "custom");
  const [value, setValue] = useState(own && own > 0 ? own : Math.max(2, d.devices.default));
  const { busy, run } = useAction();
  const save = async () => {
    const deviceLimit = mode === "default" ? null : mode === "none" ? 0 : value;
    if (await run(() => admin.updateUser(d.user.id, { deviceLimit }), "Qurilma limiti saqlandi")) onDone();
  };
  return (
    <Modal title="Qurilma limiti" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy} onClick={save}>Saqlash</button>
      </>
    }>
      <p className="ad-muted">Obunasi bor ilovada bir vaqtda nechta qurilmada ochiq boʻlishi mumkin. Bepul hisoblarga taʼsir qilmaydi.</p>
      <div className="ad-choices">
        <Choice on={mode === "default"} onClick={() => setMode("default")} title="Umumiy" sub={`Sozlamalardagi: ${d.devices.default || "cheklanmagan"}`} />
        <Choice on={mode === "custom"} onClick={() => setMode("custom")} title="Shaxsiy" sub="Masalan, bir nechta kompyuterli tashkilot" />
        <Choice on={mode === "none"} onClick={() => setMode("none")} title="Cheklanmagan" sub="Bu hisob uchun limit yoʻq" />
      </div>
      {mode === "custom" && (
        <Field label="Qurilmalar soni (har bir obunali ilovada)">
          <input className="ad-input" type="number" min={1} max={10} value={value} onChange={(e) => setValue(Math.min(10, Math.max(1, Number(e.target.value) || 1)))} autoFocus />
        </Field>
      )}
    </Modal>
  );
}

function LimitDialog({ d, onClose, onDone }: DialogProps & { d: UserDetail }) {
  const [custom, setCustom] = useState(d.user.dailyUnits != null);
  const [value, setValue] = useState(d.user.dailyUnits ?? d.plans.word.freeWeekly);
  const { busy, run } = useAction();
  const save = async () => {
    if (await run(() => admin.updateUser(d.user.id, { dailyUnits: custom ? value : null }), "Limit saqlandi")) onDone();
  };
  return (
    <Modal title="Haftalik bepul AI limiti" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy} onClick={save}>Saqlash</button>
      </>
    }>
      <div className="ad-choices two">
        <Choice on={!custom} onClick={() => setCustom(false)} title="Ilova boʻyicha"
          sub={PRODUCTS.map((p) => `${PRODUCT_LABEL[p]} ${fmt(d.plans[p].freeWeekly)}`).join(", ") + " birlik/hafta"} />
        <Choice on={custom} onClick={() => setCustom(true)} title="Shaxsiy limit" sub="Faqat shu foydalanuvchi uchun" />
      </div>
      {custom && (
        <Field label="Birlik haftasiga (har bir ilovada)" hint="Obuna birliklari bundan tashqari. 0 — bepul AI oʻchiq. Har dushanba 00:00 UTC (Toshkent 05:00) da yangilanadi.">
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
