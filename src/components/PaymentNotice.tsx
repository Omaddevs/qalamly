// The team decided on a payment: a card under the header says so — the subscription is on (with
// what was added), or the payment was not accepted (with the reason). It also refreshes the
// signed-in account, so the account page shows the paid plan at once.

import { useEffect, useState } from "react";
import { ArrowRight, CheckCircle, X, XCircle } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../i18n";
import { useAuth } from "../hooks/useAuth";
import { getMe, type Payment } from "../services/billing/billingApi";
import { onPaymentDecided, takeDecision } from "../services/billing/paymentWatch";

const APP_LABEL: Record<Payment["product"], string> = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };

export function PaymentNotice({ onOpenAccount }: { onOpenAccount: () => void }) {
  const { t, locale } = useI18n();
  const { user, setUser } = useAuth();
  const [p, setP] = useState<Payment | null>(null);

  useEffect(() => {
    const show = () => {
      const it = takeDecision();
      if (!it) return;
      setP(it);
      getMe(locale).then((r) => { if (r?.user) setUser(r.user); }).catch(() => { /* the header still shows the plan */ });
    };
    show();
    return onPaymentDecided(show);
  }, [locale, setUser]);

  useEffect(() => { if (!user) setP(null); }, [user]);

  if (!p) return null;
  const ok = p.status === "approved";
  const app = APP_LABEL[p.product];
  return (
    <div className={`pn-card ${ok ? "ok" : "bad"}`} role="status" aria-live="polite">
      <span className="pn-ic">{ok ? <CheckCircle size={22} weight="fill" /> : <XCircle size={22} weight="fill" />}</span>
      <span className="pn-txt">
        <b>{ok ? t("pn.okTitle", { app }) : t("pn.badTitle", { app })}</b>
        <small>
          {ok
            ? t("pn.okText", { tier: t(`bl.tier.${p.tier ?? "basic"}` as MessageKey), units: p.units, days: p.days })
            : p.reason ? t("pn.badReason", { reason: p.reason }) : t("pn.badText")}
        </small>
        <button type="button" className="pn-link" onClick={() => { setP(null); onOpenAccount(); }}>
          {ok ? t("pn.okOpen") : t("pn.badOpen")} <ArrowRight size={12} weight="bold" />
        </button>
      </span>
      <button type="button" className="pn-close" onClick={() => setP(null)} aria-label={t("pn.close")}><X size={14} weight="bold" /></button>
    </div>
  );
}
