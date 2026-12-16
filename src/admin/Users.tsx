// Foydalanuvchilar: who signs up, when, how and from where (Office app, platform, country), then
// the list itself: search, filters, sort, paging, CSV export and "new account".

import { useEffect, useMemo, useState } from "react";
import { Crown, DownloadSimple, Lightning, MagnifyingGlass, Plus, UserPlus, Users as UsersIcon, X } from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, PRODUCTS, TIER_LABEL, TIERS, type AdminUser, type Method, type Platform, type Product, type Tier, type UserFilter, type UserQuery, type UserSort, type UserStats } from "./api";
import { openUser } from "./nav";
import { AreaChart, BarList, HourBars } from "./charts";
import { ago, APP_LABEL, countryName, dateOnly, daysLeft, displayName, flag, fmt, METHOD_LABEL, pct, PLATFORM_LABEL } from "./format";
import { Avatar, Card, Delta, Empty, ErrorBox, Field, Kpi, Methods, Modal, PageHead, Pager, PlanBadge, RANGES, RefreshButton, Segmented, Skeleton, useAction, useLoad } from "./ui";

const FILTER_KEY = "qalamly.admin.filter";
const LIMIT = 30;

const SORTS: { value: UserSort; label: string }[] = [
  { value: "created", label: "Eng yangilari" },
  { value: "seen", label: "Oxirgi faollik" },
  { value: "usage", label: "AI sarfi (30 kun)" },
  { value: "name", label: "Ism (A–Z)" },
  { value: "expires", label: "Pro tugashi" },
];

export function UsersPage() {
  const [q, setQ] = useState("");
  const [query, setQuery] = useState("");
  const [filter, setFilter] = useState<UserFilter>(() => {
    const saved = sessionStorage.getItem(FILTER_KEY) as UserFilter | null;
    sessionStorage.removeItem(FILTER_KEY);
    return saved ?? "all";
  });
  const [method, setMethod] = useState<Method>("");
  const [app, setApp] = useState<"" | Product>("");
  const [platform, setPlatform] = useState<"" | Platform>("");
  const [days, setDays] = useState(30);
  const stats = useLoad(() => admin.userStats(days), [days]);
  const [sort, setSort] = useState<UserSort>("created");
  const [page, setPage] = useState(1);
  const [creating, setCreating] = useState(false);
  const exporter = useAction();

  // Search as you type, without a request per key.
  useEffect(() => {
    const id = setTimeout(() => {
      setQuery(q.trim());
      setPage(1);
    }, 300);
    return () => clearTimeout(id);
  }, [q]);

  const params: UserQuery = useMemo(() => ({ q: query, filter, method, app, platform, sort, page, limit: LIMIT }), [query, filter, method, app, platform, sort, page]);
  const list = useLoad(() => admin.users(params), [params]);
  const c = list.data?.counts;
  const pages = list.data ? Math.max(1, Math.ceil(list.data.total / LIMIT)) : 1;

  const filters: { value: UserFilter; label: string; count?: number }[] = [
    { value: "all", label: "Hammasi", count: c?.all },
    { value: "paid", label: "Pro", count: c?.paid },
    { value: "free", label: "Bepul", count: c?.free },
    { value: "active", label: "Faol 24s", count: c?.active },
    { value: "new", label: "Yangi 7k", count: c?.new },
    { value: "custom", label: "Shaxsiy limit", count: c?.custom },
    { value: "idle", label: "30 kun kirmagan" },
    { value: "blocked", label: "Bloklangan", count: c?.blocked },
  ];

  const exportCsv = () =>
    exporter.run(async () => {
      const blob = await admin.exportUsers({ q: query, filter, method, app, platform, sort });
      const url = URL.createObjectURL(blob);
      const a = Object.assign(document.createElement("a"), { href: url, download: `qalamly-users-${new Date().toISOString().slice(0, 10)}.csv` });
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }, "CSV yuklab olindi");

  return (
    <div className="ad-page">
      <PageHead title="Foydalanuvchilar" sub="Kim, qachon, qanday va qayerdan roʻyxatdan oʻtgani; har bir hisobni toping va boshqaring">
        <Segmented value={days} onChange={setDays} options={RANGES} />
        <button className="ad-btn" onClick={exportCsv} disabled={exporter.busy}><DownloadSimple size={16} /> CSV</button>
        <button className="ad-btn ad-btn-primary" onClick={() => setCreating(true)}><Plus size={16} weight="bold" /> Yangi hisob</button>
      </PageHead>

      {stats.error && !stats.data ? <ErrorBox error={stats.error} onRetry={stats.reload} />
        : stats.data ? <SignupOverview u={stats.data} onApp={(a) => { setApp(a); setPage(1); }} onPlatform={(p) => { setPlatform(p); setPage(1); }} />
        : <Skeleton h={320} />}

      <Card className="ad-table-card">
        <div className="ad-toolbar">
          <div className="ad-search">
            <MagnifyingGlass size={17} />
            <input placeholder="Ism, email, telefon, ID yoki izoh boʻyicha qidirish" value={q} onChange={(e) => setQ(e.target.value)} />
            {q && <button className="ad-btn ad-btn-icon ad-btn-ghost" onClick={() => setQ("")} aria-label="Tozalash"><X size={14} /></button>}
          </div>
          <select className="ad-select" value={method} onChange={(e) => { setMethod(e.target.value as Method); setPage(1); }} aria-label="Kirish usuli">
            <option value="">Har qanday usul</option>
            <option value="google">Google</option>
            <option value="telegram">Telegram</option>
            <option value="password">Parol</option>
          </select>
          <select className="ad-select" value={app} onChange={(e) => { setApp(e.target.value as "" | Product); setPage(1); }} aria-label="Ilova">
            <option value="">Har qanday ilova</option>
            {PRODUCTS.map((p) => <option key={p} value={p}>{PRODUCT_LABEL[p]}</option>)}
          </select>
          <select className="ad-select" value={platform} onChange={(e) => { setPlatform(e.target.value as "" | Platform); setPage(1); }} aria-label="Platforma">
            <option value="">Har qanday platforma</option>
            {(["PC", "Mac", "OfficeOnline", "iOS", "Android"] as const).map((p) => <option key={p} value={p}>{PLATFORM_LABEL[p]}</option>)}
          </select>
          <select className="ad-select" value={sort} onChange={(e) => { setSort(e.target.value as UserSort); setPage(1); }} aria-label="Saralash">
            {SORTS.map((s) => <option key={s.value} value={s.value}>{s.label}</option>)}
          </select>
          <RefreshButton onClick={() => { list.reload(); stats.reload(); }} busy={list.busy} />
        </div>
        <div className="ad-filter-row">
          <Segmented value={filter} onChange={(v) => { setFilter(v); setPage(1); }} options={filters} />
        </div>

        {list.error && !list.data ? <ErrorBox error={list.error} onRetry={list.reload} /> : (
          <div className={`ad-table-wrap ${list.busy ? "loading" : ""}`}>
            <table className="ad-table">
              <thead>
                <tr>
                  <th>Foydalanuvchi</th>
                  <th>Tarif</th>
                  <th>Kirish</th>
                  <th>Qayerdan</th>
                  <th className="num">Bugun</th>
                  <th className="num">30 kun</th>
                  <th>Oxirgi faollik</th>
                  <th>Roʻyxatdan oʻtgan</th>
                </tr>
              </thead>
              <tbody>
                {list.data?.items.map((u) => (
                  <tr key={u.id} className={`clickable ${u.blocked ? "is-blocked" : ""}`} onClick={() => openUser(u.id)}>
                    <td>
                      <div className="ad-person">
                        <Avatar name={u.name} fallback={u.email ?? u.phone} url={u.avatarUrl} />
                        <div className="ad-person-main">
                          <b>{displayName(u)}</b>
                          <span className="ad-muted">{[u.email, u.phone].filter(Boolean).join(" · ") || u.id}</span>
                        </div>
                      </div>
                    </td>
                    <td>
                      <PlanBadge plan={u.plan} blocked={u.blocked} />
                      {!u.blocked && PRODUCTS.some((p) => u.subscriptions[p]?.active) && (
                        <span className="ad-sub-line">
                          {PRODUCTS.flatMap((p) => { const s = u.subscriptions[p]; return s?.active ? [`${PRODUCT_LABEL[p]} ${daysLeft(s.expiresAt)} kun`] : []; }).join(" · ")}
                        </span>
                      )}
                    </td>
                    <td><Methods linked={u.linked} /></td>
                    <td><Origin u={u} /></td>
                    <td className="num">
                      {fmt(u.unitsToday)}
                      {u.dailyUnits != null && <span className="ad-sub-line" title="Shaxsiy limit">/ {fmt(u.dailyUnits)}</span>}
                    </td>
                    <td className="num"><b>{fmt(u.units30)}</b><span className="ad-sub-line">{fmt(u.requests30)} soʻrov</span></td>
                    <td className="ad-nowrap">{ago(u.lastSeenAt)}</td>
                    <td className="ad-nowrap ad-muted">{dateOnly(u.createdAt)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            {list.data && !list.data.items.length && <Empty>Hech kim topilmadi. Qidiruv yoki filtrni oʻzgartiring.</Empty>}
            {!list.data && <div className="ad-sk" style={{ height: 320 }} />}
          </div>
        )}
        {list.data && <Pager page={page} pages={pages} total={list.data.total} onPage={setPage} />}
      </Card>
      {creating && <CreateUser onClose={() => setCreating(false)} />}
    </div>
  );
}

/** Flag, Office platform and app of an account, in one cell. */
function Origin({ u }: { u: AdminUser }) {
  const app = u.env.app ?? u.signup.app;
  const platform = u.env.platform ?? u.signup.platform;
  const os = u.signup.os;
  if (!app && !platform && !u.env.country && !os) return <span className="ad-muted">—</span>;
  return (
    <div className="ad-origin">
      <span title={countryName(u.env.country)}>{flag(u.env.country)}</span>
      <div className="ad-person-main">
        <span>{platform ? PLATFORM_LABEL[platform] ?? platform : os ?? "—"}</span>
        <span className="ad-muted">{[app && APP_LABEL[app], METHOD_LABEL[u.signup.method ?? ""]].filter(Boolean).join(" · ")}</span>
      </div>
    </div>
  );
}

function SignupOverview({ u, onApp, onPlatform }: { u: UserStats; onApp: (a: "" | Product) => void; onPlatform: (p: "" | Platform) => void }) {
  const t = u.totals;
  const chart = u.series.map((d) => ({ day: d.day, value: d.signups }));
  const list = (rows: UserStats["methods"], label: Record<string, string>, click?: (key: string) => void) =>
    rows.map((r) => ({ key: r.key || "none", label: label[r.key] ?? r.key, n: r.n, onClick: click && r.key ? () => click(r.key) : undefined }));
  return (
    <>
      <div className="ad-kpis">
        <Kpi accent icon={<UsersIcon size={15} weight="bold" />} label="Jami foydalanuvchilar" value={fmt(t.users)}
          foot={<>Bloklangan <b>{fmt(t.blocked)}</b> · 30 kun kirmagan <b>{fmt(t.idle)}</b></>} />
        <Kpi icon={<UserPlus size={15} weight="bold" />} label={`Yangi (${u.days} kun)`} value={`+${fmt(t.period)}`}
          delta={<Delta now={t.period} prev={t.prevPeriod} />} foot={<>Bugun <b>+{fmt(t.today)}</b></>} />
        <Kpi icon={<Lightning size={15} weight="bold" />} label="Faol (24 soat)" value={fmt(t.active24)}
          foot={t.users ? <>hammaning <b>{pct(t.active24 / t.users, 1)}</b></> : "—"} />
        <Kpi icon={<Crown size={15} weight="bold" />} label="Obunachilar" value={fmt(t.paid)}
          foot={t.users ? <>hammaning <b>{pct(t.paid / t.users, 1)}</b></> : "—"} />
      </div>
      <div className="ad-grid-2 ad-grid-wide">
        <Card title="Roʻyxatdan oʻtishlar" sub={`Oxirgi ${u.days} kun, kunlar kesimida`}>
          <AreaChart data={chart} unit="ta yangi foydalanuvchi" height={230} />
        </Card>
        <Card title="Roʻyxatdan oʻtish usuli" sub={`${u.days} kunda`}>
          <BarList items={list(u.methods, METHOD_LABEL)} empty="Bu davrda roʻyxatdan oʻtganlar yoʻq" />
        </Card>
      </div>
      <div className="ad-grid-3">
        <Card title="Birinchi ilova" sub="Qaysi ilovadan boshlagan · bosing: filtr">
          <BarList items={list(u.apps, APP_LABEL, (k) => onApp(k as Product))} empty="—" />
        </Card>
        <Card title="Platforma" sub="Office qayerda ishlaydi · bosing: filtr">
          <BarList items={list(u.platforms, PLATFORM_LABEL, (k) => onPlatform(k as Platform))} empty="—" />
          <div className="ad-sub-title">Operatsion tizim</div>
          <BarList items={list(u.os, { "": "Nomaʼlum" })} empty="—" />
        </Card>
        <Card title="Davlatlar" sub="Qurilma vaqt zonasidan">
          <BarList items={u.countries.map((c) => ({ key: c.key || "none", label: countryName(c.key), n: c.n, lead: <span className="ad-flag">{flag(c.key)}</span> }))} empty="—" />
        </Card>
      </div>
      <Card title="Qaysi soatda roʻyxatdan oʻtishadi" sub={`Toshkent vaqti, ${u.days} kun`}>
        <HourBars values={u.byHour} unit="ta roʻyxatdan oʻtish" />
      </Card>
    </>
  );
}

function CreateUser({ onClose }: { onClose: () => void }) {
  const [login, setLogin] = useState("");
  const [name, setName] = useState("");
  const [password, setPassword] = useState("");
  const [products, setProducts] = useState<Product[]>([]);
  const [months, setMonths] = useState(1);
  const [tier, setTier] = useState<Tier>("basic");
  const { busy, run } = useAction();
  const toggle = (p: Product) => setProducts((cur) => (cur.includes(p) ? cur.filter((x) => x !== p) : [...cur, p]));
  const save = async () => {
    const out = await run(() => admin.createUser({
      login, name: name || undefined, password: password || undefined, products, tier, months,
    }), "Hisob yaratildi");
    if (out) openUser(out.user.id);
  };
  return (
    <Modal title="Yangi hisob" onClose={onClose} footer={
      <>
        <button className="ad-btn" onClick={onClose}>Bekor qilish</button>
        <button className="ad-btn ad-btn-primary" disabled={busy || !login.trim() || (!!password && password.length < 8)} onClick={save}>Yaratish</button>
      </>
    }>
      <Field label="Email yoki telefon (+998)"><input className="ad-input" value={login} onChange={(e) => setLogin(e.target.value)} placeholder="ali@example.com yoki 90 123 45 67" autoFocus /></Field>
      <Field label="Ism"><input className="ad-input" value={name} onChange={(e) => setName(e.target.value)} /></Field>
      <Field label="Parol" hint="Kamida 8 belgi. Boʻsh qolsa — foydalanuvchi Google yoki Telegram orqali kiradi."><input className="ad-input" type="text" value={password} onChange={(e) => setPassword(e.target.value)} autoComplete="off" /></Field>
      <div className="ad-form-row">
        <Field label="Obuna (ixtiyoriy)">
          <div className="ad-presets">
            {PRODUCTS.map((p) => (
              <button key={p} type="button" className={`ad-chip ${products.includes(p) ? "on" : ""}`} onClick={() => toggle(p)}>{PRODUCT_LABEL[p]}</button>
            ))}
          </div>
        </Field>
        {products.length > 0 && (
          <Field label="Tarif">
            <div className="ad-presets">
              {TIERS.map((x) => <button key={x} type="button" className={`ad-chip ${tier === x ? "on" : ""}`} onClick={() => setTier(x)}>{TIER_LABEL[x]}</button>)}
            </div>
          </Field>
        )}
        {products.length > 0 && (
          <Field label="Necha oyga"><input className="ad-input" type="number" min={1} max={36} value={months} onChange={(e) => setMonths(Math.max(1, Number(e.target.value)))} /></Field>
        )}
      </div>
    </Modal>
  );
}
