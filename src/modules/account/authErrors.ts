import { ApiError } from "../../services/api/client";
import { DeviceLimitError, DialogAuthError } from "../../services/auth/authService";
import type { MessageKey, MessageParams } from "../../i18n";

export interface AuthErrorView {
  msg: string;
  /** Offer a one-tap switch to the other form ("already registered" / "no account yet"). */
  switchTo: "login" | "signup" | null;
  /** The Telegram request can no longer be used. */
  expired?: boolean;
}

type T = (key: MessageKey, params?: MessageParams) => string;

const SWITCH: Record<string, "login" | "signup"> = {
  ACCOUNT_EXISTS: "login",
  ALREADY_SIGNED_IN: "login",
  ACCOUNT_NOT_FOUND: "signup",
};

/** Turn any sign-in failure into a message for the user. Server messages are already localised. */
export function describeAuthError(err: unknown, t: T): AuthErrorView {
  // The device picker is open over the pane; this stays behind it if the person cancels.
  // (A Telegram code is used up by then: that flow starts again.)
  if (err instanceof DeviceLimitError) return { msg: err.limit.message ?? t("dv.title"), switchTo: null, expired: true };
  if (err instanceof DialogAuthError) {
    const switchTo = SWITCH[err.code] ?? null;
    const msg = err.serverMessage
      ?? (err.code === "ACCOUNT_NOT_FOUND" ? t("au.g.noAccount") : err.code === "ACCOUNT_EXISTS" ? t("au.g.exists") : t("au.g.failed"));
    return { msg, switchTo };
  }
  if (err instanceof ApiError) {
    if (err.kind === "not_configured") return { msg: t("au.err.offline"), switchTo: null };
    if (err.kind === "network" || err.kind === "timeout") return { msg: t("au.err.network"), switchTo: null };
    const code = err.code ?? "";
    return {
      msg: err.serverMessage ?? t("au.err.generic"),
      switchTo: SWITCH[code] ?? null,
      expired: code === "TG_EXPIRED" || code === "TG_TOO_MANY" || code === "SIGNIN_EXPIRED",
    };
  }
  return { msg: t("au.err.generic"), switchTo: null };
}
