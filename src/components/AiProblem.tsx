import { ArrowRight, Crown, SignIn, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { usePlan } from "../hooks/usePlan";
import { formatSom } from "../services/billing/billingApi";
import { requestCheckout } from "../services/billing/checkoutIntent";
import { AiRequestError } from "../services/ai/chatApi";

/** "quota": the app's free or paid AI units are used up; the account page sells the next month. */
export type Problem = { kind: "signIn" } | { kind: "quota"; text: string } | { kind: "error"; text: string } | null;

/** Turn a failed AI request into what the user should see. */
export function useDescribeProblem() {
  const { t } = useI18n();
  return (err: unknown): Problem => {
    if (err instanceof AiRequestError) {
      if (err.code === "UNAUTHORIZED") return { kind: "signIn" };
      if (err.code === "NETWORK") return { kind: "error", text: t("chat.err.network") };
      if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED" || err.code === "FREE_MONTH_EXCEEDED" || err.code === "FREE_PAUSED") return { kind: "quota", text: err.serverMessage ?? t("bl.quota") };
      return { kind: "error", text: err.serverMessage ?? t("chat.err.generic") };
    }
    return { kind: "error", text: t("chat.err.generic") };
  };
}

export function AiProblem({ problem, onOpenAccount }: { problem: Problem; onOpenAccount?: () => void }) {
  const { t } = useI18n();
  if (!problem) return null;
  if (problem.kind === "signIn") {
    return (
      <div className="tl-notice info" role="status">
        <SignIn size={16} weight="bold" />
        <span>{t("ai.signIn")}</span>
        {onOpenAccount ? <button type="button" className="tr-chip" onClick={onOpenAccount}>{t("ai.signInBtn")}</button> : null}
      </div>
    );
  }
  if (problem.kind === "quota") return <QuotaCard text={problem.text} onOpenAccount={onOpenAccount} />;
  return <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{problem.text}</span></div>;
}

/** The AI units are used up: say so, and sell the subscription (or its renewal) right here. */
function QuotaCard({ text, onOpenAccount }: { text: string; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const st = usePlan();
  const cheapest = st.plan?.tiers[0];
  const resets = st.billing?.usage.resetsAt ? new Date(st.billing.usage.resetsAt) : null;
  const time = resets && !Number.isNaN(resets.getTime())
    ? resets.toLocaleTimeString(locale, { hour: "2-digit", minute: "2-digit" }) : null;
  const buy = () => {
    requestCheckout({ product: st.product, tier: st.plan?.tiers[1]?.id ?? cheapest?.id });
    onOpenAccount?.();
  };
  return (
    <div className="qc" role="alert">
      <i className="qc-glow" aria-hidden />
      <div className="qc-top">
        <span className="qc-orb" aria-hidden><Crown size={18} weight="fill" /></span>
        <span className="qc-txt">
          <b>{text}</b>
          <small>
            {st.pro ? t("qc.subPro") : t("qc.subFree")}
            {!st.pro && time ? ` ${t("qc.orWait", { time })}` : ""}
          </small>
        </span>
      </div>
      {onOpenAccount ? (
        <button type="button" className="pl-go qc-go" onClick={buy}>
          <Crown size={16} weight="fill" className="pl-go-crown" />
          <span>{st.pro ? t("pl.renew") : t("qc.cta")}</span>
          {!st.pro && cheapest ? <em className="qc-price">{t("qc.from", { price: formatSom(cheapest.price) })}</em> : null}
          <ArrowRight size={15} weight="bold" className="pl-go-arrow" />
          <i className="pl-shine" aria-hidden />
        </button>
      ) : null}
    </div>
  );
}
