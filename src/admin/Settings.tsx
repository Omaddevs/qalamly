// Sozlamalar: daily AI limits by plan, the server's features, and the admin password.

import { useEffect, useState, type FormEvent } from "react";
import { CheckCircle, XCircle } from "@phosphor-icons/react";
import { admin, AdminError } from "./api";
import { dateTime, fmt } from "./format";
import { Card, ErrorBox, Field, PageHead, Skeleton, useAction, useLoad, useToast } from "./ui";

export function SettingsPage({ onOut }: { onOut: () => void }) {
  const s = useLoad(() => admin.settings(), []);
  return (
    <div className="ad-page">
      <PageHead title="Sozlamalar" sub="Limitlar, server holati va admin paroli" />
      {s.error && !s.data ? <ErrorBox error={s.error} onRetry={s.reload} /> : !s.data ? <Skeleton h={260} /> : (
        <div className="ad-grid-2">
          <Limits initial={s.data.limits} env={s.data.envLimits} />
          <Card title="Server holati">
            <ul className="ad-status">
              <Status ok={s.data.features.ai} label="AI (Claude)" detail={s.data.features.ai ? s.data.features.model : "ANTHROPIC_API_KEY yoʻq"} />
              <Status ok={s.data.features.google} label="Google orqali kirish" />
              <Status ok={s.data.features.telegram} label="Telegram orqali kirish" />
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

function Limits({ initial, env }: { initial: { free: number; pro: number }; env: { free: number; pro: number } }) {
  const [free, setFree] = useState(initial.free);
  const [pro, setPro] = useState(initial.pro);
  const [saved, setSaved] = useState(initial);
  useEffect(() => setSaved(initial), [initial]);
  const { busy, run } = useAction();
  const dirty = free !== saved.free || pro !== saved.pro;
  const save = async () => {
    const out = await run(() => admin.saveLimits({ free, pro }), "Limitlar saqlandi");
    if (out) setSaved(out.limits);
  };
  return (
    <Card title="Kunlik AI limitlari" sub="Birlikda. Darhol hamma foydalanuvchiga taʼsir qiladi (shaxsiy limiti borlardan tashqari).">
      <div className="ad-form-row">
        <Field label="Bepul tarif" hint={`Serverdagi standart: ${fmt(env.free)}`}>
          <input className="ad-input" type="number" min={0} value={free} onChange={(e) => setFree(Math.max(0, Number(e.target.value)))} />
        </Field>
        <Field label="Pro tarif" hint={`Serverdagi standart: ${fmt(env.pro)}`}>
          <input className="ad-input" type="number" min={0} value={pro} onChange={(e) => setPro(Math.max(0, Number(e.target.value)))} />
        </Field>
      </div>
      <p className="ad-muted ad-small">Taxminan: tarjima 1, yozish 1, chat 2+, shablon boʻlimi 3, skan 2+ birlik.</p>
      <div className="ad-row-gap">
        <button className="ad-btn ad-btn-primary" disabled={!dirty || busy} onClick={save}>Saqlash</button>
        {dirty && <button className="ad-btn ad-btn-ghost" onClick={() => { setFree(saved.free); setPro(saved.pro); }}>Bekor qilish</button>}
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
