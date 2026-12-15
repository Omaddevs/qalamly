import { useEffect, useMemo, useState } from "react";
import {
  CheckCircle, CircleNotch, Crown, EnvelopeSimple, LockSimple, Phone, SignOut, Sparkle, TelegramLogo,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import type { AuthUser } from "../../services/auth/authService";
import { TemplateThumbnail } from "../templates/TemplateThumbnail";
import { TEMPLATES, type TemplateCategory } from "../templates/catalog";
import { AuthPanel, GoogleMark } from "./AuthPanel";

const TONE: Record<TemplateCategory, { accent: string; soft: string }> = {
  academic: { accent: "#8db310", soft: "#f4fcdb" },
  business: { accent: "#3b6fe0", soft: "#e8efff" },
  personal: { accent: "#8a5cf0", soft: "#f0eafe" },
};
const SHOW_COUNT = 3;

/** Dark showcase card: real template pages drifting on a tilted wall, with rotating captions (as on qalam-ai). */
function Showcase() {
  const { t } = useI18n();
  const [i, setI] = useState(0);
  useEffect(() => {
    if (typeof window === "undefined" || window.matchMedia?.("(prefers-reduced-motion: reduce)").matches) return;
    const id = window.setInterval(() => setI((x) => (x + 1) % SHOW_COUNT), 5200);
    return () => window.clearInterval(id);
  }, []);
  const cols = useMemo(() => [0, 1, 2].map((c) => TEMPLATES.filter((_, k) => k % 3 === c)), []);
  const [title, text] = t(`acc.show.${i}` as MessageKey).split("|");
  return (
    <section className="au-show" aria-live="polite">
      <div className="au-wall" aria-hidden>
        <div className="au-wall-tilt">
          {cols.map((col, c) => (
            <div key={c} className={`au-wall-col ${c % 2 ? "down" : "up"}`} style={{ ["--dur" as string]: `${46 + c * 8}s` }}>
              <div className="au-wall-track">
                {[...col, ...col].map((tpl, k) => (
                  <span key={`${tpl.id}-${k}`} className="au-wall-card">
                    <TemplateThumbnail layout={tpl.layout} width={74} {...TONE[tpl.category]} />
                  </span>
                ))}
              </div>
            </div>
          ))}
        </div>
      </div>
      <div className="au-show-copy">
        <h2 key={`h${i}`}>{title}</h2>
        <p key={`p${i}`}>{text}</p>
        <div className="au-dots" role="tablist">
          {Array.from({ length: SHOW_COUNT }, (_, k) => (
            <button key={k} type="button" role="tab" aria-selected={k === i} aria-label={String(k + 1)}
              className={k === i ? "on" : undefined} onClick={() => setI(k)} />
          ))}
        </div>
      </div>
    </section>
  );
}

const initials = (u: AuthUser) => {
  const base = (u.name ?? u.email ?? u.phone ?? "?").trim();
  const parts = base.split(/\s+/).filter(Boolean);
  return ((parts[0]?.[0] ?? "") + (parts[1]?.[0] ?? "")).toUpperCase() || "?";
};

function Profile({ user }: { user: AuthUser }) {
  const { t, locale } = useI18n();
  const { signOut } = useAuth();
  const [busy, setBusy] = useState(false);
  const plan = user.plan && user.plan !== "free" ? user.plan : null;
  const until = user.planExpiresAt ? new Date(user.planExpiresAt) : null;
  const linked = user.linked;
  const methods = [
    { key: "google", on: linked?.google, icon: <GoogleMark />, label: "Google" },
    { key: "telegram", on: linked?.telegram, icon: <TelegramLogo size={15} weight="fill" color="#229ED9" />, label: "Telegram" },
    { key: "password", on: linked?.password, icon: <LockSimple size={15} weight="bold" />, label: t("acc.password") },
  ];

  return (
    <>
      <section className="pf-card">
        <div className="pf-cover" aria-hidden />
        <span className="pf-avatar">{initials(user)}</span>
        <h2 className="pf-name">{t("au.welcomeBack", { name: user.name?.trim() || t("au.name") })}</h2>
        <div className="pf-ids">
          {user.email ? <span><EnvelopeSimple size={13} weight="bold" />{user.email}</span> : null}
          {user.phone ? <span><Phone size={13} weight="bold" />{user.phone}</span> : null}
        </div>
        <div className={`pf-plan${plan ? " paid" : ""}`}>
          {plan ? <Crown size={14} weight="fill" /> : <Sparkle size={14} weight="fill" />}
          <b>{t("acc.plan")}:</b> {plan ?? t("acc.planFree")}
          {plan && until && !Number.isNaN(until.getTime())
            ? <em>· {t("acc.until", { date: until.toLocaleDateString(locale) })}</em> : null}
        </div>
      </section>

      {linked ? (
        <section className="st-section">
          <h3 className="fm-card-title"><LockSimple size={15} weight="bold" />{t("acc.linked")}</h3>
          <ul className="pf-methods">
            {methods.map((m) => (
              <li key={m.key} className={m.on ? "on" : undefined}>
                <span className="pf-method-ic">{m.icon}</span>{m.label}
                {m.on ? <CheckCircle size={16} weight="fill" className="pf-check" /> : <span className="pf-dash">—</span>}
              </li>
            ))}
          </ul>
        </section>
      ) : null}

      <button type="button" className="pf-signout" disabled={busy}
        onClick={async () => { setBusy(true); await signOut(); }}>
        {busy ? <CircleNotch size={16} className="au-spin" /> : <SignOut size={16} weight="bold" />}{t("acc.signOut")}
      </button>
    </>
  );
}

export function AccountView() {
  const { t } = useI18n();
  const { user, restoring } = useAuth();

  if (restoring) {
    return (
      <div className="tr">
        <div className="pf-restoring"><CircleNotch size={20} className="au-spin" />{t("acc.restoring")}</div>
      </div>
    );
  }

  return (
    <div className="tr">
      {user ? <Profile user={user} /> : (
        <>
          <Showcase />
          <ConnectionAlert compact />
          <AuthPanel />
        </>
      )}
    </div>
  );
}
