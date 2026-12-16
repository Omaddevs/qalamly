import { Crown, SignIn, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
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
      if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED") return { kind: "quota", text: err.serverMessage ?? t("bl.quota") };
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
  if (problem.kind === "quota") {
    return (
      <div className="tl-notice info" role="alert">
        <Crown size={16} weight="fill" />
        <span>{problem.text}</span>
        {onOpenAccount ? <button type="button" className="tr-chip" onClick={onOpenAccount}>{t("bl.subscribe")}</button> : null}
      </div>
    );
  }
  return <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{problem.text}</span></div>;
}
