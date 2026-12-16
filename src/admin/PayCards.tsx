// Toʻlov kartalari: the HUMO / UZCARD / VISA cards buyers transfer the money to, drawn as cards at
// the top of Toʻlovlar (as in QalamAI). Each one is added, edited or switched off on its own; the
// add-in shows only the switched-on ones with a full 16-digit number.

import { useState, type FormEvent } from "react";
import { CreditCard, PencilSimple } from "@phosphor-icons/react";
import { admin, PAY_METHODS, type PayCard, type PayMethod } from "./api";
import { ErrorBox, Skeleton, useLoad, useToast } from "./ui";

type Cards = Record<PayMethod, PayCard>;

const LABEL: Record<PayMethod, string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };
const digits = (v: string) => v.replace(/\D/g, "");
const groups = (v: string) => digits(v).replace(/(\d{4})(?=\d)/g, "$1 ");
const fill = (c: Partial<Cards>): Cards =>
  Object.fromEntries(PAY_METHODS.map((m) => [m, { number: "", holder: "", enabled: false, ...c[m] }])) as Cards;

export function PayCards() {
  const s = useLoad(() => admin.settings(), []);
  const [cards, setCards] = useState<Cards | null>(null);
  const [edit, setEdit] = useState<PayMethod | null>(null);
  const [form, setForm] = useState<PayCard>({ number: "", holder: "", enabled: true });
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState("");
  const toast = useToast();

  const current = cards ?? (s.data ? fill(s.data.cards) : null);
  const live = current ? PAY_METHODS.filter((m) => current[m].enabled && current[m].number).length : 0;

  const open = (m: PayMethod) => {
    if (!current) return;
    setErr("");
    setEdit(m);
    setForm({ number: groups(current[m].number), holder: current[m].holder, enabled: current[m].number ? current[m].enabled : true });
  };

  // The server keeps the whole set, so one card's change goes out together with the other two.
  const save = async (m: PayMethod, patch: Partial<PayCard>, done: string) => {
    if (!current) return;
    setBusy(true);
    setErr("");
    try {
      const next = { ...current, [m]: { ...current[m], ...patch } };
      const out = await admin.saveCards(next);
      setCards(fill(out.cards));
      setEdit(null);
      toast(done);
    } catch (e) {
      setErr(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
    }
  };

  const submit = (e: FormEvent) => {
    e.preventDefault();
    if (!edit) return;
    const number = digits(form.number);
    save(edit, { number, holder: form.holder.trim(), enabled: !!number && form.enabled }, `${LABEL[edit]} kartasi saqlandi`);
  };

  const n = digits(form.number).length;
  return (
    <section className="ad-card ad-paycards">
      <div className="ad-card-head">
        <div>
          <h2><CreditCard size={18} /> Toʻlov kartalari</h2>
          <p>{!current ? "Yuklanmoqda…" : live ? `${live} ta karta xaridorlarga koʻrsatilmoqda` : "Hali faol karta yoʻq — xaridorlar toʻlov qila olmaydi"}</p>
        </div>
      </div>
      {s.error && !s.data ? <ErrorBox error={s.error} onRetry={s.reload} /> : !current ? <Skeleton h={168} /> : (
        <div className="ad-paycards-grid">
          {PAY_METHODS.map((m) => {
            const c = current[m];
            const on = c.enabled && !!c.number;
            return edit === m ? (
              <form key={m} className={`ad-paycard editing m-${m}`} onSubmit={submit}>
                <span className="ad-paycard-brand">{LABEL[m]}</span>
                <input className="ad-input mono" inputMode="numeric" autoFocus placeholder="0000 0000 0000 0000" aria-label="Karta raqami"
                  value={form.number} onChange={(e) => setForm((f) => ({ ...f, number: groups(e.target.value.slice(0, 24)).slice(0, 19) }))} />
                <input className="ad-input" placeholder="Karta egasi (masalan: ALIYEV ALI)" maxLength={80} aria-label="Karta egasi"
                  value={form.holder} onChange={(e) => setForm((f) => ({ ...f, holder: e.target.value }))} />
                <label className="ad-paycard-toggle">
                  <input type="checkbox" checked={form.enabled} onChange={(e) => setForm((f) => ({ ...f, enabled: e.target.checked }))} /> Xaridorlarga koʻrsatish
                </label>
                {err && <p className="ad-paycard-err">{err}</p>}
                <div className="ad-paycard-btns">
                  <button type="button" className="ad-paycard-btn" onClick={() => setEdit(null)} disabled={busy}>Bekor qilish</button>
                  <button className="ad-paycard-btn solid" disabled={busy || (n !== 0 && n !== 16)}>{busy ? "Saqlanmoqda…" : "Saqlash"}</button>
                </div>
              </form>
            ) : (
              <div key={m} className={`ad-paycard m-${m} ${on ? "on" : "off"}`}>
                <div className="ad-paycard-top">
                  <span className="ad-paycard-brand">{LABEL[m]}</span>
                  <span className={`ad-paycard-state ${on ? "on" : ""}`}>{on ? "Faol" : c.number ? "Oʻchirilgan" : "Kiritilmagan"}</span>
                </div>
                <b className="ad-paycard-number">{c.number ? groups(c.number) : "•••• •••• •••• ••••"}</b>
                <span className="ad-paycard-holder">{c.holder || "Karta egasi kiritilmagan"}</span>
                <div className="ad-paycard-btns">
                  {c.number && (
                    <button type="button" className="ad-paycard-btn" disabled={busy || !!edit}
                      onClick={() => save(m, { enabled: !c.enabled }, `${LABEL[m]} ${c.enabled ? "oʻchirildi" : "yoqildi"}`)}>
                      {c.enabled ? "Oʻchirish" : "Yoqish"}
                    </button>
                  )}
                  <button type="button" className="ad-paycard-btn" disabled={busy} onClick={() => open(m)}>
                    <PencilSimple size={13} /> {c.number ? "Tahrirlash" : "Karta qoʻshish"}
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}
      {err && !edit && <div className="ad-form-error" style={{ marginTop: 12, marginBottom: 0 }}>{err}</div>}
    </section>
  );
}
