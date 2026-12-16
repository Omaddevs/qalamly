// Sozlamalar: each app's price and AI allowances, the cards buyers pay to, the server's features,
// and the admin password.

import { useEffect, useState, type FormEvent } from "react";
import { CheckCircle, XCircle } from "@phosphor-icons/react";
import { admin, AdminError, PAY_METHODS, PRODUCT_LABEL, PRODUCTS, type PayCard, type PayMethod, type Product, type ProductPlan } from "./api";
import { dateTime, fmt } from "./format";
import { Card, ErrorBox, Field, PageHead, Skeleton, useAction, useLoad, useToast } from "./ui";

export function SettingsPage({ onOut }: { onOut: () => void }) {
  const s = useLoad(() => admin.settings(), []);
  return (
    <div className="ad-page">
      <PageHead title="Sozlamalar" sub="Narxlar, toʻlov kartalari, server holati va admin paroli" />
      {s.error && !s.data ? <ErrorBox error={s.error} onRetry={s.reload} /> : !s.data ? <Skeleton h={260} /> : (
        <div className="ad-grid-2">
          <Plans initial={s.data.plans} defaults={s.data.defaultPlans} days={s.data.periodDays} />
          <Cards initial={s.data.cards} />
          <Card title="Server holati">
            <ul className="ad-status">
              <Status ok={s.data.features.ai} label="AI (Claude)" detail={s.data.features.ai ? s.data.features.model : "ANTHROPIC_API_KEY yoʻq"} />
              <Status ok={s.data.features.google} label="Google orqali kirish" />
              <Status ok={s.data.features.telegram} label="Telegram orqali kirish" />
              <Status ok={s.data.features.paymentsChat} label="Toʻlovlar haqida Telegram xabari"
                detail={s.data.features.paymentsChat ? "yoqilgan" : "PAYMENTS_CHAT_ID yoʻq"} />
              <li><span /> <b>Manzil</b> <span className="ad-muted">{s.data.server.publicUrl} · {s.data.server.env}</span></li>
            </ul>
          </Card>
          <Password changedAt={s.data.adminPasswordChangedAt} onOut={onOut} />
        </div>
      )}
    </div>
  );
}

function Status({ ok, label, detail }: { ok: boolean; label: string; detail?: string }) {
  return (
    <li>
      {ok ? <CheckCircle size={18} weight="fill" className="ad-good-ink" /> : <XCircle size={18} weight="fill" className="ad-bad-ink" />}
      <b>{label}</b>
      <span className="ad-muted">{detail ?? (ok ? "yoqilgan" : "oʻchiq")}</span>
    </li>
  );
}

const MONTHLY_COST_PER_UNIT = 360; // söm: Claude Opus 5.5, measured (backend/src/billing/products.ts)

function Plans({ initial, defaults, days }: { initial: Record<Product, ProductPlan>; defaults: Record<Product, ProductPlan>; days: number }) {
  const [plans, setPlans] = useState(initial);
  const [saved, setSaved] = useState(initial);
  useEffect(() => { setSaved(initial); setPlans(initial); }, [initial]);
  const { busy, run } = useAction();
  const dirty = JSON.stringify(plans) !== JSON.stringify(saved);
  const set = (p: Product, k: keyof ProductPlan, v: string) =>
    setPlans((cur) => ({ ...cur, [p]: { ...cur[p], [k]: Math.max(0, Math.round(Number(v) || 0)) } }));
  const save = async () => {
    const out = await run(() => admin.savePlans(plans), "Narxlar saqlandi");
    if (out) setSaved(out.plans);
  };
  return (
    <Card title="Obuna narxlari" sub={`Har bir ilova alohida. Bir toʻlov ${days} kun va oylik birliklarni qoʻshadi; yangi toʻlovlarga taʼsir qiladi.`}>
      {PRODUCTS.map((p) => {
        const worst = plans[p].monthlyUnits * MONTHLY_COST_PER_UNIT;
        return (
          <div key={p} className="ad-plan-row">
            <b>{PRODUCT_LABEL[p]}</b>
            <div className="ad-form-row">
              <Field label="Narx (soʻm / oy)" hint={`Standart: ${fmt(defaults[p].price)}`}>
                <input className="ad-input" type="number" min={0} step={1000} value={plans[p].price} onChange={(e) => set(p, "price", e.target.value)} />
              </Field>
              <Field label="Oylik AI birlik" hint={`Standart: ${fmt(defaults[p].monthlyUnits)}`}>
                <input className="ad-input" type="number" min={0} value={plans[p].monthlyUnits} onChange={(e) => set(p, "monthlyUnits", e.target.value)} />
              </Field>
              <Field label="Bepul (kuniga)" hint={`Standart: ${fmt(defaults[p].freeDaily)}`}>
                <input className="ad-input" type="number" min={0} value={plans[p].freeDaily} onChange={(e) => set(p, "freeDaily", e.target.value)} />
              </Field>
            </div>
            <p className="ad-muted ad-small">
              Toʻliq ishlatgan obunachining AI xarajati ≈ {fmt(worst)} soʻm ({plans[p].price ? Math.round((worst / plans[p].price) * 100) : 0}% narxdan).
            </p>
          </div>
        );
      })}
      <p className="ad-muted ad-small">1 birlik ≈ {MONTHLY_COST_PER_UNIT} soʻm AI xarajati (Opus 5.5). Taxminan: tarjima 1, yozish 1, chat 2+, shablon boʻlimi 3, skan 2+ birlik.</p>
      <div className="ad-row-gap">
        <button className="ad-btn ad-btn-primary" disabled={!dirty || busy} onClick={save}>Saqlash</button>
        {dirty && <button className="ad-btn ad-btn-ghost" onClick={() => setPlans(saved)}>Bekor qilish</button>}
      </div>
    </Card>
  );
}

const METHOD_LABEL: Record<PayMethod, string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };

function Cards({ initial }: { initial: Partial<Record<PayMethod, PayCard>> }) {
  const blank = (): PayCard => ({ number: "", holder: "", enabled: false });
  const fill = (c: Partial<Record<PayMethod, PayCard>>) =>
    Object.fromEntries(PAY_METHODS.map((m) => [m, { ...blank(), ...c[m] }])) as Record<PayMethod, PayCard>;
  const [cards, setCards] = useState(() => fill(initial));
  const [saved, setSaved] = useState(() => fill(initial));
  const { busy, run } = useAction();
  const dirty = JSON.stringify(cards) !== JSON.stringify(saved);
  const digits = (v: string) => v.replace(/\D/g, "");
  const bad = PAY_METHODS.filter((m) => digits(cards[m].number) && digits(cards[m].number).length !== 16);
  const set = (m: PayMethod, patch: Partial<PayCard>) => setCards((cur) => ({ ...cur, [m]: { ...cur[m], ...patch } }));
  const save = async () => {
    const out = await run(() => admin.saveCards(cards), "Kartalar saqlandi");
    if (out) { setSaved(fill(out.cards)); setCards(fill(out.cards)); }
  };
  return (
    <Card title="Toʻlov kartalari" sub="Foydalanuvchi shu kartalarga pul oʻtkazib, chekni yuboradi. Faqat yoqilgan va 16 raqamli kartalar koʻrinadi.">
      {PAY_METHODS.map((m) => (
        <div key={m} className="ad-plan-row">
          <label className="ad-check">
            <input type="checkbox" checked={cards[m].enabled} onChange={(e) => set(m, { enabled: e.target.checked })} />
            <b>{METHOD_LABEL[m]}</b>
          </label>
          <div className="ad-form-row">
            <Field label="Karta raqami"><input className="ad-input" inputMode="numeric" value={cards[m].number} placeholder="0000 0000 0000 0000"
              onChange={(e) => set(m, { number: e.target.value })} /></Field>
            <Field label="Egasi"><input className="ad-input" value={cards[m].holder} onChange={(e) => set(m, { holder: e.target.value })} /></Field>
          </div>
        </div>
      ))}
      {bad.length ? <div className="ad-form-error">Karta raqami 16 ta raqam boʻlsin: {bad.map((m) => METHOD_LABEL[m]).join(", ")}</div> : null}
      <div className="ad-row-gap">
        <button className="ad-btn ad-btn-primary" disabled={!dirty || busy || bad.length > 0} onClick={save}>Saqlash</button>
        {dirty && <button className="ad-btn ad-btn-ghost" onClick={() => setCards(saved)}>Bekor qilish</button>}
      </div>
    </Card>
  );
}

function Password({ changedAt, onOut }: { changedAt: string | null; onOut: () => void }) {
  const [current, setCurrent] = useState("");
  const [next, setNext] = useState("");
  const [again, setAgain] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const toast = useToast();
  const strong = next.length >= 10 && /[A-Za-z]/.test(next) && /\d/.test(next);
  const submit = async (e: FormEvent) => {
    e.preventDefault();
    setError("");
    if (next !== again) return setError("Yangi parollar mos emas.");
    setBusy(true);
    try {
      await admin.changePassword(current, next);
      setCurrent(""); setNext(""); setAgain("");
      toast("Parol oʻzgardi. Boshqa qurilmalardagi admin sessiyalar tugadi.");
    } catch (err) {
      if (err instanceof AdminError && err.status === 401) onOut();
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };
  return (
    <Card title="Admin paroli" sub={changedAt ? `Oxirgi marta ${dateTime(changedAt)} da oʻzgartirilgan` : "Hali serverdagi ADMIN_PASSWORD ishlatilmoqda — almashtiring."}>
      <form onSubmit={submit} className="ad-form">
        <Field label="Joriy parol"><input className="ad-input" type="password" value={current} onChange={(e) => setCurrent(e.target.value)} autoComplete="current-password" /></Field>
        <Field label="Yangi parol" hint="Kamida 10 belgi, harf va raqam"><input className="ad-input" type="password" value={next} onChange={(e) => setNext(e.target.value)} autoComplete="new-password" /></Field>
        <Field label="Yangi parol (yana)"><input className="ad-input" type="password" value={again} onChange={(e) => setAgain(e.target.value)} autoComplete="new-password" /></Field>
        {error && <div className="ad-form-error">{error}</div>}
        <button className="ad-btn ad-btn-primary" disabled={busy || !current || !strong || !again}>Parolni almashtirish</button>
      </form>
    </Card>
  );
}
