import { useState } from "react";
import {
  CheckCircle, CircleNotch, Crown, EnvelopeSimple, LockSimple, Phone, SignOut, Sparkle, TelegramLogo,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import type { AuthUser } from "../../services/auth/authService";
import { AuthPanel, GoogleMark } from "./AuthPanel";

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
          <ConnectionAlert compact />
          <AuthPanel />
        </>
      )}
    </div>
  );
}
