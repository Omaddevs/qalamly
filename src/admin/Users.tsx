// Foydalanuvchilar: search, filters, sort, paging, CSV export and "new account".

import { useEffect, useMemo, useState } from "react";
import { DownloadSimple, MagnifyingGlass, Plus, X } from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, PRODUCTS, TIER_LABEL, TIERS, type Method, type Product, type Tier, type UserFilter, type UserQuery, type UserSort } from "./api";
import { openUser } from "./nav";
import { ago, dateOnly, daysLeft, displayName, fmt } from "./format";
import { Avatar, Card, Empty, ErrorBox, Field, Methods, Modal, PageHead, Pager, PlanBadge, RefreshButton, Segmented, useAction, useLoad } from "./ui";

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

  const params: UserQuery = useMemo(() => ({ q: query, filter, method, sort, page, limit: LIMIT }), [query, filter, method, sort, page]);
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
      const blob = await admin.exportUsers({ q: query, filter, method, sort });
      const url = URL.createObjectURL(blob);
      const a = Object.assign(document.createElement("a"), { href: url, download: `qalamly-users-${new Date().toISOString().slice(0, 10)}.csv` });
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }, "CSV yuklab olindi");

  return (
    <div className="ad-page">
      <PageHead title="Foydalanuvchilar" sub="Har bir hisobni toping, oching va boshqaring">
        <button className="ad-btn" onClick={exportCsv} disabled={exporter.busy}><DownloadSimple size={16} /> CSV</button>
        <button className="ad-btn ad-btn-primary" onClick={() => setCreating(true)}><Plus size={16} weight="bold" /> Yangi hisob</button>
      </PageHead>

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
          <select className="ad-select" value={sort} onChange={(e) => { setSort(e.target.value as UserSort); setPage(1); }} aria-label="Saralash">
            {SORTS.map((s) => <option key={s.value} value={s.value}>{s.label}</option>)}
          </select>
          <RefreshButton onClick={list.reload} busy={list.busy} />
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
