import { useState } from "react";
import {
  CaretRight, Check, CheckCircle, CircleNotch, Copy, Crown, EnvelopeSimple, Key, Phone, Plus,
  ShieldCheck, SignOut, Sparkle, TelegramLogo, UserCircle,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import type { AuthUser } from "../../services/auth/authService";
import { AuthPanel, GoogleMark } from "./AuthPanel";
import { BillingPanel } from "./BillingPanel";
import { DevicesSection } from "./DeviceGate";

const initials = (u: AuthUser) => {
  const base = (u.name ?? u.email ?? u.phone ?? "?").trim();
  const parts = base.split(/\s+/).filter(Boolean);
  return ((parts[0]?.[0] ?? "") + (parts[1]?.[0] ?? "")).toUpperCase() || "?";
};

function Profile({ user }: { user: AuthUser }) {
  const { t, locale } = useI18n();
  const { signOut } = useAuth();
  const [busy, setBusy] = useState(false);
  const [copied, setCopied] = useState(false);
  const [imgOk, setImgOk] = useState(true);
  const plan = user.plan && user.plan !== "free" ? user.plan : null;
  const until = user.planExpiresAt ? new Date(user.planExpiresAt) : null;
  const untilText = plan && until && !Number.isNaN(until.getTime())
    ? t("acc.until", { date: until.toLocaleDateString(locale) }) : null;
  const linked = user.linked;
  const methods = [
    { key: "google", on: !!linked?.google, icon: <GoogleMark />, label: "Google" },
    { key: "telegram", on: !!linked?.telegram, icon: <TelegramLogo size={17} weight="fill" color="#229ED9" />, label: "Telegram" },
    { key: "password", on: !!linked?.password, icon: <Key size={17} weight="duotone" />, label: t("acc.password") },
  ];
  const onCount = methods.filter((m) => m.on).length;
  const name = user.name?.trim() || user.email?.split("@")[0] || user.phone || t("au.name");
  const contact = user.email ?? user.phone;

  const copy = async () => {
    if (!contact) return;
    try {
      await navigator.clipboard.writeText(contact);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1600);
    } catch { /* clipboard unavailable in this host */ }
  };

  return (
    <>
      <section className="tr-head pf-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className={`pf-orb${plan ? " paid" : ""}`} aria-hidden>
          {user.avatarUrl && imgOk
            ? <img src={user.avatarUrl} alt="" referrerPolicy="no-referrer" onError={() => setImgOk(false)} />
            : initials(user)}
          <span className="pf-orb-badge">
            {plan ? <Crown size={11} weight="fill" /> : <Sparkle size={11} weight="fill" />}
          </span>
        </span>
        <span className="tr-greet">
          <UserCircle size={15} weight="duotone" />{t("acc.eyebrow")} · {plan ?? t("acc.planFree")}
        </span>
        <h2 className="tr-title pf-title">{t("acc.hello")}, <em>{name}</em></h2>
        <p className="tr-sub">{t("acc.sub")}</p>
        <div className="pf-chips">
          {contact ? (
            <button type="button" className={`pf-chip${copied ? " ok" : ""}`} onClick={copy} title={t("acc.copy")}>
              {user.email ? <EnvelopeSimple size={13} weight="bold" /> : <Phone size={13} weight="bold" />}
              <span>{contact}</span>
              {copied ? <Check size={12} weight="bold" /> : <Copy size={12} weight="bold" className="pf-chip-copy" />}
            </button>
          ) : null}
          {user.email && user.phone ? (
            <span className="pf-chip"><Phone size={13} weight="bold" /><span>{user.phone}</span></span>
          ) : null}
          {untilText ? (
            <span className="pf-chip paid"><Crown size={13} weight="fill" /><span>{untilText}</span></span>
          ) : null}
        </div>
      </section>

      <BillingPanel />

      {linked ? (
        <section className="pf-sec">
          <header className="pf-sec-head">
            <span className="pf-sec-ic"><ShieldCheck size={18} weight="duotone" /></span>
            <span className="pf-sec-txt">
              <h3>{t("acc.linked")}</h3>
              <p>{onCount < methods.length ? t("acc.linkedHint") : t("acc.linkedAll")}</p>
            </span>
            <span className="pf-sec-count">{onCount}/{methods.length}</span>
          </header>
          <div className="pf-meter" aria-hidden>
            {methods.map((m, i) => <i key={m.key} className={i < onCount ? "on" : undefined} style={{ animationDelay: `${0.15 + i * 0.12}s` }} />)}
          </div>
          <ul className="pf-methods">
            {methods.map((m, i) => (
              <li key={m.key} className={m.on ? "on" : undefined} style={{ animationDelay: `${0.1 + i * 0.06}s` }}>
                <span className="pf-method-ic">{m.icon}</span>
                <span className="pf-method-txt">
                  <b>{m.label}</b>
                  <small>{m.on ? t("acc.connected") : t("acc.notConnected")}</small>
                </span>
                {m.on
                  ? <span className="pf-pill on"><CheckCircle size={14} weight="fill" />{t("acc.active")}</span>
                  : <span className="pf-pill"><Plus size={12} weight="bold" /></span>}
              </li>
            ))}
          </ul>
        </section>
      ) : null}

      <DevicesSection />

      <button type="button" className="pf-signout" disabled={busy}
        onClick={async () => { setBusy(true); await signOut(); }}>
        <span className="pf-signout-ic">
          {busy ? <CircleNotch size={16} className="au-spin" /> : <SignOut size={16} weight="bold" />}
        </span>
        {t("acc.signOut")}
        <CaretRight size={14} weight="bold" className="pf-signout-caret" />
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
