// AI tekshiruvi: each new receipt is read by Claude and compared with the order; a fully green
// one for the exact sum may be approved without an admin, within the limits set here.

import { useEffect, useState } from "react";
import { Robot } from "@phosphor-icons/react";
import { admin, type CheckSettings as Check } from "./api";
import { fmt } from "./format";
import { ErrorBox, Field, Skeleton, useAction, useLoad } from "./ui";

export function CheckSettings() {
  const s = useLoad(() => admin.settings(), []);
  const [form, setForm] = useState<Check | null>(null);
  const { busy, run } = useAction();
  useEffect(() => {
    if (s.data && !form) setForm(s.data.check);
  }, [s.data, form]);

  const save = async (patch: Partial<Check>) => {
    const out = await run(() => admin.saveCheck(patch), "AI tekshiruvi saqlandi");
    if (out) setForm(out.check);
  };
  const num = (k: "autoMax" | "perUserDay" | "dayMax") => (
    <input className="ad-input" inputMode="numeric" value={form ? String(form[k]) : ""}
      onChange={(e) => setForm((f) => (f ? { ...f, [k]: Number(e.target.value.replace(/\D/g, "")) || 0 } : f))} />
  );

  return (
    <section className="ad-card ad-aicheck">
      <div className="ad-card-head">
        <div>
          <h2><Robot size={18} /> AI chek tekshiruvi</h2>
          <p>
            {!form ? "Yuklanmoqda…" : !form.available ? "Serverda AI kaliti yoʻq — cheklarni admin tekshiradi"
              : !form.ai ? "Oʻchirilgan — har bir chekni admin tekshiradi"
              : form.auto ? `Toza cheklar ${fmt(form.autoMax)} soʻmgacha avtomatik tasdiqlanadi`
              : "AI chekni oʻqiydi, tasdiqni admin beradi"}
          </p>
        </div>
      </div>
      {s.error && !s.data ? <ErrorBox error={s.error} onRetry={s.reload} /> : !form ? <Skeleton h={120} /> : (
        <>
          <div className="ad-check-toggles">
            <label className="ad-paycard-toggle">
              <input type="checkbox" checked={form.ai} disabled={busy || !form.available} onChange={(e) => save({ ai: e.target.checked })} />
              Har bir chekni AI oʻqisin ({form.model})
            </label>
            <label className="ad-paycard-toggle">
              <input type="checkbox" checked={form.auto} disabled={busy || !form.ai || !form.available} onChange={(e) => save({ auto: e.target.checked })} />
              Hammasi yashil boʻlsa, avtomatik tasdiqlash
            </label>
          </div>
          {form.ai ? (<>
          <div className="ad-check-limits">
            <Field label="Bir toʻlov, koʻpi bilan (soʻm)" hint="Undan katta summani admin tasdiqlaydi">{num("autoMax")}</Field>
            <Field label="Bir foydalanuvchiga kuniga" hint="Avto-tasdiqlar soni">{num("perUserDay")}</Field>
            <Field label="Kunlik jami (soʻm)" hint="Barcha avto-tasdiqlar summasi">{num("dayMax")}</Field>
          </div>
          <div className="ad-check-foot">
            <p className="ad-muted ad-small">
              AI faqat rasmni koʻradi: pul haqiqatan tushganini bilmaydi. Shuning uchun faqat aniq summa (narx + foydalanuvchining dumi), bizning karta,
              yangi sana va muvaffaqiyatli holat boʻlsa tasdiqlanadi. Har bir avto-tasdiq Telegram'ga keladi va uni “Tasdiqlangan”da bekor qilish mumkin.
            </p>
            <button className="ad-btn ad-btn-primary" disabled={busy}
              onClick={() => save({ autoMax: form.autoMax, perUserDay: form.perUserDay, dayMax: form.dayMax })}>Limitlarni saqlash</button>
          </div>
          </>) : null}
        </>
      )}
    </section>
  );
}
