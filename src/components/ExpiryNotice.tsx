// The app's subscription is about to end (3 days or less) or has just ended (up to 3 days ago): a
// card under the header says so, with the units left and a way to renew. Nothing renews by itself
// (each month is a card transfer), so this is how the buyer learns in time. Closing it hides it
// until the next stage (the last day, the end) or a new end date. Users linked to Telegram also
// get the reminder there (backend billing/reminders.ts).

import { useEffect, useState } from "react";
import { ArrowRight, Hourglass, X } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useAuth } from "../hooks/useAuth";
import { clientApp } from "../services/api/app";

const DAY_MS = 24 * 3600_000;
const WINDOW_DAYS = 3;
const DISMISS_KEY = "qalam.expiryDismissed";
const APP_LABEL = { word: "Word", excel: "Excel" } as const;

export type ExpiryStage = "soon" | "last" | "ended";

/** Which card to show for an end date, or none. */
export function expiryStage(expiresAt: string, now = Date.now()): ExpiryStage | null {
  const left = Date.parse(expiresAt) - now;
  if (Number.isNaN(left)) return null;
  if (left <= -WINDOW_DAYS * DAY_MS || left > WINDOW_DAYS * DAY_MS) return null;
  return left <= 0 ? "ended" : left <= DAY_MS ? "last" : "soon";
}

const readDismissed = () => {
  try {
    return localStorage.getItem(DISMISS_KEY);
  } catch {
    return null;
  }
};

export function ExpiryNotice({ onOpenAccount }: { onOpenAccount: () => void }) {
  const { t, locale } = useI18n();
  const { user } = useAuth();
  const [now, setNow] = useState(() => Date.now());
  const [dismissed, setDismissed] = useState(readDismissed);

  // The stage moves with time, not only with new data: look again every 10 minutes.
  useEffect(() => {
    const id = window.setInterval(() => setNow(Date.now()), 10 * 60_000);
    return () => window.clearInterval(id);
  }, []);

  const product = clientApp();
  const sub = user?.subscriptions?.[product];
  const stage = sub ? expiryStage(sub.expiresAt, now) : null;
  if (!sub || !stage) return null;
  const key = `${product}|${sub.expiresAt}|${stage}`;
  if (dismissed === key) return null;

  const app = APP_LABEL[product];
  const date = new Date(sub.expiresAt).toLocaleDateString(locale);
  const days = Math.ceil((Date.parse(sub.expiresAt) - now) / DAY_MS);
  const close = () => {
    setDismissed(key);
    try {
      localStorage.setItem(DISMISS_KEY, key);
    } catch { /* private mode: it shows again next time */ }
  };

  return (
    <div className={`pn-card ${stage === "ended" ? "bad" : "warn"}`} role="status" aria-live="polite">
      <span className="pn-ic"><Hourglass size={20} weight="fill" /></span>
      <span className="pn-txt">
        <b>
          {stage === "ended" ? t("ex.endedTitle", { app })
            : stage === "last" ? t("ex.lastTitle", { app })
            : t("ex.soonTitle", { app, days })}
        </b>
        <small>
          {stage === "ended" ? t("ex.endedText", { date }) : t("ex.soonText", { date, units: sub.unitsLeft })}
        </small>
        <button type="button" className="pn-link" onClick={() => { close(); onOpenAccount(); }}>
          {t("ex.renew")} <ArrowRight size={12} weight="bold" />
        </button>
      </span>
      <button type="button" className="pn-close" onClick={close} aria-label={t("pn.close")}><X size={14} weight="bold" /></button>
    </div>
  );
}
