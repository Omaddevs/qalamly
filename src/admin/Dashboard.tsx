// Statistika: accounts, activity and AI use over a period, top users and newest accounts.

import { useState } from "react";
import { Crown, Hourglass, Lightning, Money, Prohibit, Robot, Users as UsersIcon } from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, PRODUCTS, type Overview } from "./api";
import { openUser, openUsers as goUsers } from "./nav";
import { AreaChart, BarList } from "./charts";
import { ago, compact, displayName, fmt, pct } from "./format";
import { Avatar, Card, Delta, ErrorBox, Kpi, Methods, PageHead, PlanBadge, RANGES, RefreshButton, Segmented, Skeleton, useLoad } from "./ui";

export function Dashboard() {
  const [days, setDays] = useState(30);
  const o = useLoad(() => admin.overview(days), [days]);
  return (
    <div className="ad-page">
      <PageHead title="Statistika" sub="Foydalanuvchilar, faollik va AI sarfi">
        <Segmented value={days} onChange={setDays} options={RANGES} />
        <RefreshButton onClick={o.reload} busy={o.busy} />
      </PageHead>
      {o.error && !o.data ? <ErrorBox error={o.error} onRetry={o.reload} /> : o.data ? <Body o={o.data} /> : <Loading />}
    </div>
  );
}

function Loading() {
  return (
    <>
      <div className="ad-kpis">{[0, 1, 2, 3].map((i) => <Skeleton key={i} h={112} />)}</div>
      <Skeleton h={300} />
    </>
  );
}

function Body({ o }: { o: Overview }) {
  const t = o.totals;
  const tokens = o.ai.inputTokens + o.ai.outputTokens;
  return (
    <>
      <div className="ad-kpis">
        <Kpi accent icon={<UsersIcon size={15} weight="bold" />} label="Jami foydalanuvchilar" value={fmt(t.users)}
          foot={<>Bugun <b>+{fmt(t.today)}</b> · {o.days} kunda <b>+{fmt(t.period)}</b></>} delta={<Delta now={t.period} prev={t.prevPeriod} />} />
        <Kpi icon={<Lightning size={15} weight="bold" />} label="Faol (24 soat)" value={fmt(t.active24h)}
          foot={<>7 kun: <b>{fmt(t.active7d)}</b> · 30 kun: <b>{fmt(t.active30d)}</b></>} />
        <Kpi icon={<Crown size={15} weight="bold" />} label="Obunachilar" value={fmt(t.paid)}
          foot={<>{PRODUCTS.map((p) => <span key={p}>{PRODUCT_LABEL[p]} <b>{fmt(o.money.subscribers[p] ?? 0)}</b> · </span>)}
            {t.users ? <>hammaning <b>{pct(t.paid / t.users, 1)}</b></> : "—"}</>} />
        <Kpi icon={<Robot size={15} weight="bold" />} label={`AI soʻrovlar (${o.days} kun)`} value={compact(o.ai.requests)}
          delta={<Delta now={o.ai.requests} prev={o.ai.prevRequests} />}
          foot={<>Bugun <b>{fmt(o.ai.today.requests)}</b> soʻrov, <b>{fmt(o.ai.today.users)}</b> kishi</>} />
      </div>

      <div className="ad-kpis two">
        <Kpi accent icon={<Money size={15} weight="bold" />} label={`Daromad (${o.days} kun)`} value={<>{fmt(o.money.revenue)} <small>soʻm</small></>}
          delta={<Delta now={o.money.revenue} prev={o.money.prevRevenue} />} foot={<><b>{fmt(o.money.payments)}</b> ta tasdiqlangan toʻlov</>} />
        <button type="button" className="ad-card ad-kpi ad-kpi-link" onClick={() => (window.location.hash = "payments")}>
          <span className="ad-kpi-top"><span className="ad-kpi-label"><span className="ad-kpi-ic"><Hourglass size={15} weight="bold" /></span>Tekshirilishi kerak</span></span>
          <b className="ad-kpi-value">{fmt(o.money.pending)}</b>
          <span className="ad-kpi-foot">{o.money.pending ? "Toʻlov cheklarini koʻrib chiqing →" : "Hamma toʻlovlar koʻrib chiqilgan"}</span>
        </button>
      </div>

      <div className="ad-grid-2">
        <Card title="Yangi foydalanuvchilar" sub={`Oxirgi ${o.days} kun, kunlar boʻyicha (UTC)`}>
          <AreaChart data={o.series.map((d) => ({ day: d.day, value: d.signups }))} unit="ta yangi hisob" color="c1" />
        </Card>
        <Card title="AI soʻrovlar" sub={`Har kuni AI dan foydalanganlar: oʻrtacha ${fmt(Math.round(o.series.reduce((n, d) => n + d.active, 0) / Math.max(1, o.series.length)))} kishi`}>
          <AreaChart data={o.series.map((d) => ({ day: d.day, value: d.requests }))} unit="ta soʻrov" color="c2" />
        </Card>
      </div>

      <div className="ad-grid-3">
        <Card title="AI sarfi" sub={`Oxirgi ${o.days} kun`}>
          <dl className="ad-dl">
            <div><dt>Sarflangan birliklar</dt><dd>{fmt(o.ai.units)} <Delta now={o.ai.units} prev={o.ai.prevUnits} /></dd></div>
            <div><dt>Kirish tokenlari</dt><dd>{compact(o.ai.inputTokens)}</dd></div>
            <div><dt>Chiqish tokenlari</dt><dd>{compact(o.ai.outputTokens)}</dd></div>
            <div><dt>Jami tokenlar</dt><dd>{compact(tokens)}</dd></div>
            <div><dt>AI ishlatgan kishilar</dt><dd>{fmt(o.ai.users)}</dd></div>
            <div><dt>Bugun birliklar</dt><dd>{fmt(o.ai.today.units)}</dd></div>
          </dl>
        </Card>
        <Card title="Kirish usullari" sub="Bir hisobda bir nechtasi boʻlishi mumkin">
          <BarList items={[
            { key: "google", label: "Google", n: o.methods.google },
            { key: "telegram", label: "Telegram", n: o.methods.telegram },
            { key: "password", label: "Login + parol", n: o.methods.password },
            { key: "email", label: "Emaili bor", n: o.methods.email },
            { key: "phone", label: "Telefoni bor", n: o.methods.phone },
          ]} />
        </Card>
        <Card title="Holat">
          <BarList items={[
            { key: "paid", label: "Pro", n: t.paid, onClick: () => goUsers("paid") },
            { key: "free", label: "Bepul", n: t.users - t.paid, onClick: () => goUsers("free") },
            { key: "active", label: "24 soatda faol", n: t.active24h, onClick: () => goUsers("active") },
            { key: "blocked", label: "Bloklangan", n: t.blocked, lead: <Prohibit size={14} className="ad-bad-ink" />, onClick: () => goUsers("blocked") },
          ]} />
        </Card>
      </div>

      <div className="ad-grid-2">
        <Card title="Eng faol foydalanuvchilar" sub={`AI birliklari boʻyicha, ${o.days} kun`}>
          {o.top.length ? (
            <table className="ad-table compact">
              <thead><tr><th>Foydalanuvchi</th><th className="num">Soʻrov</th><th className="num">Birlik</th><th className="num">Token</th></tr></thead>
              <tbody>
                {o.top.map((u, i) => (
                  <tr key={u.id} className="clickable" onClick={() => openUser(u.id)}>
                    <td>
                      <div className="ad-person">
                        <span className="ad-rank">{i + 1}</span>
                        <Avatar name={u.name} fallback={u.email ?? u.phone} url={u.avatarUrl} size={28} />
                        <span className="ad-person-name">{displayName(u)}</span>
                        <PlanBadge plan={u.plan} />
                      </div>
                    </td>
                    <td className="num">{fmt(u.requests)}</td>
                    <td className="num"><b>{fmt(u.units)}</b></td>
                    <td className="num ad-muted">{compact(u.tokens)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          ) : <p className="ad-muted ad-pad">Bu davrda AI ishlatilmagan.</p>}
        </Card>
        <Card title="Yangi hisoblar" right={<button className="ad-btn ad-btn-sm" onClick={() => goUsers("all")}>Hammasi →</button>}>
          {o.recent.length ? (
            <ul className="ad-people">
              {o.recent.map((u) => (
                <li key={u.id} onClick={() => openUser(u.id)}>
                  <Avatar name={u.name} fallback={u.email ?? u.phone} url={u.avatarUrl} size={32} />
                  <div className="ad-people-main">
                    <b>{displayName(u)}</b>
                    <span className="ad-muted">{u.email ?? u.phone ?? "—"}</span>
                  </div>
                  <Methods linked={u.linked} />
                  <span className="ad-muted ad-nowrap">{ago(u.createdAt)}</span>
                </li>
              ))}
            </ul>
          ) : <p className="ad-muted ad-pad">Hali hisob yoʻq.</p>}
        </Card>
      </div>
    </>
  );
}
