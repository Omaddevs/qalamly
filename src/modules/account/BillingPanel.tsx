// Subscriptions in the account page: each app (Word, Excel) has its own subscription, sold at
// three plans (more units, each a little cheaper) for a month, three months or a year. Paying is
// a card transfer: the buyer picks a plan, sends exactly the sum shown (price + their own last söm) to one of the team's
// cards, uploads the receipt, and the team turns the subscription on.

import { useCallback, useEffect, useRef, useState } from "react";
import {
  ArrowLeft, Check, CheckCircle, CircleNotch, Copy, CreditCard, Crown, Hourglass, MicrosoftExcelLogo, MicrosoftPowerpointLogo,
  MicrosoftWordLogo, Paperclip, Sparkle, XCircle,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { clientApp } from "../../services/api/app";
import { ApiError } from "../../services/api/client";
import {
  fileToBase64, formatCard, formatSom, getBilling, sendPayment,
  type Billing, type PayCard, type Payment, type Product, type ProductPlan, type Tier,
} from "../../services/billing/billingApi";
import { onCheckout, takeCheckout } from "../../services/billing/checkoutIntent";
import { periodOf, periodsOf } from "../../services/billing/periods";
import { onPaymentDecided } from "../../services/billing/paymentWatch";

const METHOD_LABEL: Record<PayCard["id"], string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };

function AppIcon({ product, size = 18 }: { product: Product; size?: number }) {
  if (product === "powerpoint") return <MicrosoftPowerpointLogo size={size} weight="fill" color="#C43E1C" />;
  return product === "excel"
    ? <MicrosoftExcelLogo size={size} weight="fill" color="#107C41" />
    : <MicrosoftWordLogo size={size} weight="fill" color="#185ABD" />;
}

function useCopy() {
  const [copied, setCopied] = useState<string | null>(null);
  const copy = async (key: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopied(key);
      window.setTimeout(() => setCopied((c) => (c === key ? null : c)), 1600);
    } catch { /* clipboard unavailable in this host */ }
  };
  return { copied, copy };
}

function PayFlow({ billing, plan, initialTier, onClose, onSent }: {
  billing: Billing; plan: ProductPlan; initialTier?: Tier; onClose: () => void; onSent: () => void;
}) {
  const { t, locale } = useI18n();
  const { copied, copy } = useCopy();
  const [tierId, setTierId] = useState<Tier>(
    plan.tiers.some((x) => x.id === initialTier) ? initialTier! : plan.tiers[0]?.id ?? "basic",
  );
  const tier = plan.tiers.find((x) => x.id === tierId) ?? plan.tiers[0];
  const [months, setMonths] = useState(1);
  const period = tier ? periodOf(tier, months) : null;
  const [method, setMethod] = useState<PayCard["id"] | null>(billing.cards[0]?.id ?? null);
  const [file, setFile] = useState<File | null>(null);
  const [note, setNote] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  /** After sending: the AI is reading the receipt (checking), it approved it, or the team will look. */
  const [sent, setSent] = useState<null | "checking" | "approved" | "waiting">(null);
  const input = useRef<HTMLInputElement>(null);
  const card = billing.cards.find((c) => c.id === method) ?? null;
  const sum = (period?.price ?? 0) + billing.tail;
  const sub = billing.usage.products[plan.id]?.subscription;
  const renewing = !!sub?.active;

  const pick = (f: File | undefined) => {
    setError(null);
    if (!f) return;
    if (f.size > billing.receiptMaxMb * 1024 * 1024) {
      setError(t("bl.err.big", { mb: billing.receiptMaxMb }));
      return;
    }
    setFile(f);
  };

  // The AI check usually answers within a minute: ask a few times whether it approved the receipt.
  const watch = async (id: string) => {
    for (let i = 0; i < 15; i++) {
      await new Promise((r) => setTimeout(r, 4000));
      try {
        const b = await getBilling(locale);
        const p = b.payments.find((x) => x.id === id);
        if (p && p.status !== "pending") {
          setSent(p.status === "approved" ? "approved" : "waiting");
          onSent();
          return;
        }
      } catch {
        // offline for a moment: try again
      }
    }
    setSent("waiting");
  };

  const submit = async () => {
    if (!card || !file || !tier || !period) return;
    setBusy(true);
    setError(null);
    try {
      const out = await sendPayment({ product: plan.id, tier: tier.id, months: period.months, method: card.id, receipt: await fileToBase64(file), note: note.trim() || undefined }, locale);
      setSent(out.checking ? "checking" : "waiting");
      onSent();
      if (out.checking) void watch(out.payment.id);
    } catch (err) {
      setError(err instanceof ApiError && err.serverMessage ? err.serverMessage : t("bl.err.send"));
    } finally {
      setBusy(false);
    }
  };

  if (sent) {
    return (
      <div className="bl-pay">
        <div className="bl-done">
          <span className="bl-done-ic">
            {sent === "checking" ? <CircleNotch size={24} className="au-spin" /> : sent === "approved" ? <CheckCircle size={24} weight="fill" /> : <Hourglass size={24} weight="duotone" />}
          </span>
          <h4>{t(sent === "checking" ? "bl.checkingTitle" : sent === "approved" ? "bl.okTitle" : "bl.sentTitle")}</h4>
          <p>{sent === "checking" ? t("bl.checkingText") : sent === "approved" ? t("bl.okText", { app: plan.label, units: formatSom(period?.units ?? 0) }) : t("bl.sentText", { app: plan.label })}</p>
          <button type="button" className="bl-btn" onClick={onClose}>{t("bl.back")}</button>
        </div>
      </div>
    );
  }

  return (
    <div className="bl-pay">
      <div className="bl-pay-head">
        <button type="button" className="bl-icon-btn" onClick={onClose} aria-label={t("bl.back")}><ArrowLeft size={16} weight="bold" /></button>
        <AppIcon product={plan.id} size={20} />
        <span className="bl-pay-title">
          <b>{renewing ? t("bl.renewTitle", { app: plan.label }) : t("bl.buyTitle", { app: plan.label })}</b>
          <small>{t("bl.planLine", { tier: t(`bl.tier.${tierId}` as MessageKey), units: formatSom(period?.units ?? 0), days: period?.days ?? plan.periodDays })}</small>
        </span>
      </div>
      {/* Only on the dev server (dropped from the build): its receipts stay in the local database. */}
      {import.meta.env.DEV ? (
        <div className="tl-notice error" role="alert"><XCircle size={16} weight="fill" /><span>SINOV NUSXASI (localhost): çek qalamly.uz admin paneliga bormaydi.</span></div>
      ) : null}
      {renewing ? <p className="bl-hint">{t("bl.renewHint")}</p> : null}

      {!billing.cards.length ? (
        <div className="tl-notice info" role="status"><CreditCard size={16} weight="bold" /><span>{t("bl.noCards")}</span></div>
      ) : (
        <>
          <div className="bl-step">
            <span className="bl-step-n">1</span>
            <div className="bl-step-body">
              <b>{t("bl.step0")}</b>
              {tier && periodsOf(tier).length > 1 ? (
                <div className="bl-methods" role="radiogroup" aria-label={t("bl.period")}>
                  {periodsOf(tier).map((x) => (
                    <button key={x.months} type="button" role="radio" aria-checked={x.months === months}
                      className={`bl-method${x.months === months ? " on" : ""}`} onClick={() => setMonths(x.months)}>
                      {t(`bl.p${x.months}` as MessageKey)}{x.save > 0 ? ` −${x.save}%` : ""}
                    </button>
                  ))}
                </div>
              ) : null}
              <div className="bl-tiers" role="radiogroup" aria-label={t("bl.step0")}>
                {plan.tiers.map((x) => {
                  const at = periodOf(x, months);
                  return (
                  <button key={x.id} type="button" role="radio" aria-checked={x.id === tierId}
                    className={`bl-tier${x.id === tierId ? " on" : ""}`} onClick={() => setTierId(x.id)}>
                    <span className="bl-tier-txt">
                      <b>{t(`bl.tier.${x.id}` as MessageKey)}</b>
                      <small>{t("bl.units", { n: formatSom(at.units) })} · {t("bl.perUnit", { n: formatSom(at.price / Math.max(1, at.units)) })}</small>
                    </span>
                    <span className="bl-tier-price"><b>{formatSom(at.price)}</b> {t(`bl.per${at.months}` as MessageKey)}</span>
                  </button>
                  );
                })}
              </div>
              {period && period.months > 1 ? <p className="bl-hint">{t("bl.atOnce", { units: formatSom(period.units), days: period.days })}</p> : null}
            </div>
          </div>

          <div className="bl-step">
            <span className="bl-step-n">2</span>
            <div className="bl-step-body">
              <b>{t("bl.step1")}</b>
              {billing.cards.length > 1 ? (
                <div className="bl-methods" role="radiogroup" aria-label={t("bl.card")}>
                  {billing.cards.map((c) => (
                    <button key={c.id} type="button" role="radio" aria-checked={c.id === method}
                      className={`bl-method${c.id === method ? " on" : ""}`} onClick={() => setMethod(c.id)}>
                      {METHOD_LABEL[c.id]}
                    </button>
                  ))}
                </div>
              ) : null}
              {card ? (
                <div className="bl-card">
                  <span className="bl-card-brand">{METHOD_LABEL[card.id]}</span>
                  <button type="button" className="bl-card-num" onClick={() => copy("card", card.number)} title={t("acc.copy")}>
                    {formatCard(card.number)}
                    {copied === "card" ? <Check size={14} weight="bold" /> : <Copy size={14} weight="bold" />}
                  </button>
                  {card.holder ? <span className="bl-card-holder">{card.holder}</span> : null}
                </div>
              ) : null}
              <div className="bl-sum">
                <span>{t("bl.sum")}</span>
                <button type="button" onClick={() => copy("sum", String(sum))} title={t("acc.copy")}>
                  <b>{formatSom(sum)}</b> {t("bl.som")}
                  {copied === "sum" ? <Check size={13} weight="bold" /> : <Copy size={13} weight="bold" />}
                </button>
              </div>
              <p className="bl-hint">{t("bl.sumHint", { tail: billing.tail })}</p>
            </div>
          </div>

          <div className="bl-step">
            <span className="bl-step-n">3</span>
            <div className="bl-step-body">
              <b>{t("bl.step2")}</b>
              <input ref={input} type="file" accept="image/*,application/pdf" hidden onChange={(e) => pick(e.target.files?.[0])} />
              <button type="button" className={`bl-file${file ? " has" : ""}`} onClick={() => input.current?.click()}>
                <Paperclip size={16} weight="bold" />
                <span>{file ? file.name : t("bl.choose")}</span>
                {file ? <CheckCircle size={16} weight="fill" /> : null}
              </button>
              <input className="bl-note" type="text" maxLength={300} value={note} onChange={(e) => setNote(e.target.value)}
                placeholder={t("bl.notePh")} />
            </div>
          </div>

          {error ? <div className="tl-notice error" role="alert"><XCircle size={16} weight="fill" /><span>{error}</span></div> : null}
          <button type="button" className="bl-btn primary" disabled={!file || !card || !tier || busy} onClick={submit}>
            {busy ? <CircleNotch size={16} className="au-spin" /> : null}
            {t("bl.send")}
          </button>
        </>
      )}
    </div>
  );
}

function PaymentRow({ p, label }: { p: Payment; label: string }) {
  const { t, locale } = useI18n();
  const icon = p.status === "approved" ? <CheckCircle size={15} weight="fill" />
    : p.status === "rejected" ? <XCircle size={15} weight="fill" /> : <Hourglass size={15} weight="fill" />;
  return (
    <li className={`bl-payment ${p.status}`}>
      {icon}
      <span className="bl-payment-txt">
        <b>{label} {t(`bl.tier.${p.tier ?? "basic"}` as MessageKey)} · {formatSom(p.payAmount)} {t("bl.som")}</b>
        <small>
          {new Date(p.createdAt).toLocaleDateString(locale)} · {t(`bl.st.${p.status}` as MessageKey)}
          {p.status === "rejected" && p.reason ? ` — ${p.reason}` : ""}
        </small>
      </span>
    </li>
  );
}

export function BillingPanel() {
  const { t, locale } = useI18n();
  const [billing, setBilling] = useState<Billing | null>(null);
  const [failed, setFailed] = useState(false);
  const [paying, setPaying] = useState<Product | null>(null);
  const [tier, setTier] = useState<Tier | undefined>(undefined);

  const load = useCallback(() => {
    getBilling(locale).then((b) => { setBilling(b); setFailed(false); }).catch(() => setFailed(true));
  }, [locale]);
  useEffect(load, [load]);

  // The team decided on a payment: show the fresh state, not the "receipt sent" screen.
  useEffect(() => onPaymentDecided(() => { setPaying(null); load(); }), [load]);

  // The header's plan button: open the payment for the app (and plan) it asked for.
  useEffect(() => {
    const open = () => {
      const it = takeCheckout();
      if (!it) return;
      setTier(it.tier);
      setPaying(it.product);
    };
    open();
    return onCheckout(open);
  }, []);

  if (!billing) {
    return (
      <section className="pf-sec bl">
        <header className="pf-sec-head">
          <span className="pf-sec-ic"><Crown size={18} weight="duotone" /></span>
          <span className="pf-sec-txt"><h3>{t("bl.title")}</h3><p>{failed ? t("bl.err.load") : t("bl.loading")}</p></span>
          {failed ? <button type="button" className="tr-chip" onClick={load}>{t("bl.retry")}</button> : <CircleNotch size={16} className="au-spin" />}
        </header>
      </section>
    );
  }

  const plan = billing.products.find((p) => p.id === paying);
  if (plan) {
    return (
      <section className="pf-sec bl">
        <PayFlow key={`${plan.id}-${tier ?? ""}`} billing={billing} plan={plan} initialTier={tier} onClose={() => { setPaying(null); load(); }} onSent={load} />
      </section>
    );
  }

  // The app the pane runs in comes first.
  const here = clientApp();
  const products = [...billing.products].sort((a, b) => Number(b.id === here) - Number(a.id === here));
  const labelOf = (id: Product) => billing.products.find((p) => p.id === id)?.label ?? id;

  return (
    <section className="pf-sec bl">
      <header className="pf-sec-head">
        <span className="pf-sec-ic"><Crown size={18} weight="duotone" /></span>
        <span className="pf-sec-txt"><h3>{t("bl.title")}</h3><p>{t("bl.sub")}</p></span>
      </header>
      <ul className="bl-products">
        {products.map((p) => {
          const q = billing.usage.products[p.id];
          const sub = q?.subscription?.active ? q.subscription : null;
          const pending = billing.payments.some((x) => x.product === p.id && x.status === "pending");
          // The bar is measured against the last plan bought (the list is newest first).
          const bought = billing.payments.find((x) => x.product === p.id && x.status === "approved")?.units ?? p.tiers[0]?.monthlyUnits ?? 1;
          const cheapest = p.tiers[0];
          return (
            <li key={p.id} className={`bl-prod${sub ? " on" : ""}`}>
              <div className="bl-prod-top">
                <span className="bl-prod-ic"><AppIcon product={p.id} /></span>
                <span className="bl-prod-txt">
                  <b>{p.label}{p.id === here ? <em>{t("bl.here")}</em> : null}</b>
                  <small>
                    {sub
                      ? t("bl.activeUntil", { date: new Date(sub.expiresAt).toLocaleDateString(locale) })
                      : t("bl.freeLine", { n: q?.free.remaining ?? 0, limit: q?.free.limit ?? p.freeWeekly })}
                  </small>
                </span>
                {sub
                  ? <span className="pf-pill on"><Crown size={12} weight="fill" />{t("bl.pro")}</span>
                  : <span className="pf-pill"><Sparkle size={12} weight="fill" />{t("acc.planFree")}</span>}
              </div>
              {sub ? (
                <div className="bl-units">
                  <span>{t("bl.unitsLeft")}</span>
                  <b>{sub.unitsLeft}</b>
                  <i style={{ ["--w" as string]: `${Math.min(100, Math.round((sub.unitsLeft / Math.max(1, bought, sub.unitsLeft)) * 100))}%` }} aria-hidden />
                </div>
              ) : null}
              <div className="bl-prod-foot">
                <span className="bl-price">
                  {cheapest ? t("bl.from", { price: formatSom(cheapest.price) }) : null} · {t("bl.tiersCount", { n: p.tiers.length })}
                </span>
                {pending
                  ? <span className="bl-wait"><Hourglass size={13} weight="fill" />{t("bl.st.pending")}</span>
                  : <button type="button" className="bl-btn primary sm" onClick={() => { setTier(undefined); setPaying(p.id); }}>{sub ? t("bl.renew") : t("bl.buy")}</button>}
              </div>
            </li>
          );
        })}
      </ul>
      <p className="bl-hint">{t("bl.unitHint")}</p>
      {billing.payments.length ? (
        <>
          <h4 className="bl-subhead">{t("bl.history")}</h4>
          <ul className="bl-payments">{billing.payments.slice(0, 5).map((p) => <PaymentRow key={p.id} p={p} label={labelOf(p.product)} />)}</ul>
        </>
      ) : null}
    </section>
  );
}
