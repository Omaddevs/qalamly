// The device limit, as the person meets it. DeviceGate opens over the whole pane when the server
// answers DEVICE_LIMIT: it lists the devices the account is open on, the person marks the one(s)
// to remove with the bin, and the waiting sign-in (or refresh) finishes here. RemovedNotice tells a
// device that was removed why it is signed out. DeviceRow and deviceName are shared with the
// account page's device list.

import { useEffect, useMemo, useState } from "react";
import {
  AppleLogo, ArrowCounterClockwise, CheckCircle, CircleNotch, Clock, Desktop, DeviceMobile, Globe,
  ShieldCheck, ShieldWarning, SignOut, Trash, WarningCircle, WindowsLogo, X,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { ApiError } from "../../services/api/client";
import { authService, type AuthUser, type DeviceInfo, type DeviceLimit } from "../../services/auth/authService";

type T = ReturnType<typeof useI18n>["t"];

export function useTimeAgo() {
  const { t, locale } = useI18n();
  return (iso: string) => {
    const s = Math.max(0, Math.round((Date.now() - Date.parse(iso)) / 1000));
    if (s < 60) return t("dn.ago.now");
    if (s < 3600) return t("dn.ago.m", { n: Math.round(s / 60) });
    if (s < 86400) return t("dn.ago.h", { n: Math.round(s / 3600) });
    if (s < 30 * 86400) return t("dn.ago.d", { n: Math.round(s / 86400) });
    return new Date(iso).toLocaleDateString(locale);
  };
}

const appName = (app: string | null) => (app === "excel" ? "Excel" : "Word");

/** "Word · Mac", "Word Online · Chrome, Windows". */
export function deviceName(d: Pick<DeviceInfo, "app" | "platform" | "os" | "browser">, t: T): { title: string; sub: string | null } {
  const app = appName(d.app);
  switch (d.platform) {
    case "OfficeOnline":
      return { title: t("dv.online", { app }), sub: [d.browser, d.os].filter(Boolean).join(", ") || null };
    case "Mac":
      return { title: `${app} · Mac`, sub: null };
    case "PC":
      return { title: `${app} · Windows`, sub: null };
    case "iOS":
      return { title: `${app} · iPhone / iPad`, sub: null };
    case "Android":
      return { title: `${app} · Android`, sub: null };
    default:
      return { title: d.os ? `${app} · ${d.os}` : app, sub: d.browser };
  }
}

export function DeviceIcon({ d, size = 20 }: { d: Pick<DeviceInfo, "platform" | "os">; size?: number }) {
  if (d.platform === "OfficeOnline") return <Globe size={size} weight="duotone" />;
  if (d.platform === "iOS" || d.platform === "Android") return <DeviceMobile size={size} weight="duotone" />;
  if (d.platform === "Mac" || d.os === "macOS") return <AppleLogo size={size} weight="fill" />;
  if (d.platform === "PC" || d.os === "Windows") return <WindowsLogo size={size} weight="fill" />;
  return <Desktop size={size} weight="duotone" />;
}

/** One device: icon, name, when it was last used; `action` sits on the right. */
export function DeviceRow({ d, marked, action, delay = 0 }: { d: DeviceInfo; marked?: boolean; action?: React.ReactNode; delay?: number }) {
  const { t } = useI18n();
  const ago = useTimeAgo();
  const name = deviceName(d, t);
  return (
    <li className={`dv-row${marked ? " marked" : ""}${d.current ? " current" : ""}`} style={{ animationDelay: `${delay}s` }}>
      <span className={`dv-ic ${d.app === "excel" ? "xl" : "wd"}`} aria-hidden><DeviceIcon d={d} /></span>
      <span className="dv-txt">
        <b>
          {name.title}
          {d.current ? <em className="dv-this">{t("dv.this")}</em> : null}
          {marked ? <em className="dv-tag">{t("dv.marked")}</em> : null}
        </b>
        <small>
          {name.sub ? <>{name.sub} · </> : null}
          <Clock size={11} weight="bold" aria-hidden /> {d.current ? t("dv.now") : ago(d.lastUsedAt)}
        </small>
      </span>
      {action}
    </li>
  );
}

/** Seconds left until `iso`. */
function useCountdown(iso: string) {
  const [left, setLeft] = useState(() => Math.max(0, Math.round((Date.parse(iso) - Date.now()) / 1000)));
  useEffect(() => {
    const id = window.setInterval(() => setLeft(Math.max(0, Math.round((Date.parse(iso) - Date.now()) / 1000))), 1000);
    return () => window.clearInterval(id);
  }, [iso]);
  return left;
}

export function DeviceGate({ limit, onDone, onCancel }: { limit: DeviceLimit; onDone: (user: AuthUser) => void; onCancel: () => void }) {
  const { t, locale } = useI18n();
  // Nothing is chosen for the person: they press the bin on the device to remove.
  const [marked, setMarked] = useState<string[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [done, setDone] = useState<AuthUser | null>(null);
  const [expired, setExpired] = useState(false);
  const left = useCountdown(limit.expiresAt);
  const { swaps } = limit;
  const swapsLeft = swaps.max > 0 ? Math.max(0, swaps.max - swaps.used) : null;
  const blocked = swapsLeft !== null && swapsLeft < limit.remove;
  const ready = marked.length >= limit.remove && !blocked && !expired;
  const resetDate = swaps.resetAt ? new Date(swaps.resetAt).toLocaleDateString(locale, { day: "numeric", month: "long" }) : "";

  useEffect(() => {
    if (left === 0 && !done) setExpired(true);
  }, [left, done]);

  // Esc closes, like any dialog.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape" && !busy) onCancel();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [busy, onCancel]);

  const toggle = (id: string) => {
    setError(null);
    setMarked((cur) => {
      if (cur.includes(id)) return cur.filter((x) => x !== id);
      // With one to remove, the bin moves to the device tapped last.
      return limit.remove === 1 ? [id] : [...cur, id];
    });
  };

  const confirm = async () => {
    if (!ready) return;
    setBusy(true);
    setError(null);
    try {
      const user = await authService.claimDevices(limit, marked, locale);
      setDone(user);
      window.setTimeout(() => onDone(user), 1100);
    } catch (err) {
      if (err instanceof ApiError && err.code === "DEVICE_HOLD_EXPIRED") setExpired(true);
      else setError(err instanceof ApiError && err.serverMessage ? err.serverMessage : t("au.err.generic"));
      setBusy(false);
    }
  };

  const mm = String(Math.floor(left / 60));
  const ss = String(left % 60).padStart(2, "0");
  const lead = limit.kind === "refresh"
    ? t("dv.leadRefresh", { app: appName(limit.app), n: limit.limit })
    : t("dv.lead", { app: appName(limit.app), n: limit.limit });

  return (
    <div className="dv-scrim" role="dialog" aria-modal="true" aria-labelledby="dv-title">
      <div className={`dv-sheet${done ? " done" : ""}`}>
        <button type="button" className="dv-x" onClick={onCancel} disabled={busy} aria-label={t("dv.cancel")}><X size={16} weight="bold" /></button>

        {done ? (
          <div className="dv-success">
            <span className="dv-success-ic"><CheckCircle size={44} weight="fill" /></span>
            <h2>{t("dv.doneTitle")}</h2>
            <p>{t("dv.done")}</p>
          </div>
        ) : (
          <>
            <div className="dv-hero" aria-hidden>
              <span className="dv-hero-dev old"><DeviceIcon d={limit.devices[0] ?? { platform: null, os: null }} size={22} /></span>
              <span className="dv-hero-line"><i /><i /><i /></span>
              <span className="dv-hero-dev new"><DeviceIcon d={{ platform: null, os: null }} size={22} /></span>
              <span className="dv-hero-lock"><ShieldCheck size={14} weight="fill" /></span>
            </div>
            <h2 id="dv-title" className="dv-h">{t("dv.title")}</h2>
            <p className="dv-lead">{lead}</p>

            <div className="dv-label">
              <span>{limit.remove > 1 ? t("dv.pickN", { n: limit.remove }) : t("dv.pick")}</span>
              {!expired ? <span className={`dv-timer${left < 60 ? " low" : ""}`}><Clock size={12} weight="bold" />{mm}:{ss}</span> : null}
            </div>
            <ul className="dv-list">
              {limit.devices.map((d, i) => {
                const on = marked.includes(d.id);
                return (
                  <DeviceRow key={d.id} d={d} marked={on} delay={0.05 + i * 0.06} action={
                    <button type="button" className={`dv-bin${on ? " on" : ""}`} onClick={() => toggle(d.id)} disabled={busy || expired || blocked}
                      aria-pressed={on} title={on ? t("dv.undo") : t("dv.remove")} aria-label={on ? t("dv.undo") : t("dv.remove")}>
                      {on ? <ArrowCounterClockwise size={16} weight="bold" /> : <Trash size={17} weight="bold" />}
                    </button>
                  } />
                );
              })}
            </ul>

            {expired ? (
              <p className="dv-alert"><WarningCircle size={16} weight="fill" />{t("dv.expired")}</p>
            ) : blocked ? (
              <p className="dv-alert"><ShieldWarning size={16} weight="fill" />{t("dv.swapsNone", { date: resetDate })}</p>
            ) : error ? (
              <p className="dv-alert"><WarningCircle size={16} weight="fill" />{error}</p>
            ) : swapsLeft !== null ? (
              <p className="dv-note"><ArrowCounterClockwise size={13} weight="bold" />{t("dv.swapsLeft", { n: swapsLeft })}</p>
            ) : null}

            {expired ? (
              <button type="button" className="dv-go" onClick={onCancel}>{t("dv.again")}</button>
            ) : (
              <button type="button" className={`dv-go${ready ? " ready" : ""}`} onClick={confirm} disabled={!ready || busy}>
                {busy ? <CircleNotch size={16} className="au-spin" /> : <Trash size={16} weight="bold" />}
                {t("dv.confirm")}
              </button>
            )}
            <button type="button" className="dv-cancel" onClick={onCancel} disabled={busy}>
              {limit.kind === "refresh" ? <><SignOut size={14} weight="bold" />{t("dv.leave")}</> : t("dv.cancel")}
            </button>
            <p className="dv-safe"><ShieldCheck size={13} weight="duotone" />{t("dv.safe")}</p>
          </>
        )}
      </div>
    </div>
  );
}

/** Shown on the sign-in page after this device was removed from the account elsewhere. */
export function RemovedNotice({ onClose }: { onClose: () => void }) {
  const { t } = useI18n();
  return (
    <div className="dv-removed" role="alert">
      <span className="dv-removed-ic"><ShieldWarning size={20} weight="fill" /></span>
      <span className="dv-removed-txt">
        <b>{t("dv.removedTitle")}</b>
        <small>{t("dv.removedBody")}</small>
      </span>
      <button type="button" className="dv-removed-x" onClick={onClose} aria-label={t("dv.removedOk")}><X size={14} weight="bold" /></button>
    </div>
  );
}

/** The account page's list: every device the account is open on, others can be signed out. */
export function DevicesSection() {
  const { t, locale } = useI18n();
  const [data, setData] = useState<Awaited<ReturnType<typeof authService.devices>> | null>(null);
  const [failed, setFailed] = useState(false);
  const [busy, setBusy] = useState<string | null>(null);
  const [ask, setAsk] = useState<string | null>(null);

  useEffect(() => {
    let alive = true;
    authService.devices(locale).then((d) => alive && setData(d)).catch(() => alive && setFailed(true));
    return () => {
      alive = false;
    };
  }, [locale]);

  const remove = async (id: string) => {
    setBusy(id);
    try {
      const res = await authService.removeDevice(id, locale);
      setData((cur) => (cur ? { ...cur, devices: res.devices } : cur));
    } catch {
      setFailed(true);
    } finally {
      setBusy(null);
      setAsk(null);
    }
  };

  const limits = useMemo(() => Object.entries(data?.limits ?? {}).filter(([, n]) => typeof n === "number") as [string, number][], [data]);
  if (failed && !data) return null;

  return (
    <section className="pf-sec dv-sec">
      <header className="pf-sec-head">
        <span className="pf-sec-ic"><Desktop size={18} weight="duotone" /></span>
        <span className="pf-sec-txt">
          <h3>{t("dv.sec.title")}</h3>
          <p>{limits.length
            ? limits.map(([app, n]) => t("dv.sec.limit", { app: appName(app), n })).join(" · ")
            : t("dv.sec.noLimit")}</p>
        </span>
        {data ? <span className="pf-sec-count">{data.devices.length}</span> : null}
      </header>
      {!data ? (
        <div className="dv-loading"><CircleNotch size={16} className="au-spin" /></div>
      ) : (
        <ul className="dv-list">
          {data.devices.map((d, i) => (
            <DeviceRow key={d.id} d={d} delay={0.05 + i * 0.05} action={d.current ? null : ask === d.id ? (
              <span className="dv-ask">
                <button type="button" className="dv-ask-yes" disabled={busy === d.id} onClick={() => remove(d.id)}>
                  {busy === d.id ? <CircleNotch size={13} className="au-spin" /> : t("dv.signOutDevice")}
                </button>
                <button type="button" className="dv-ask-no" onClick={() => setAsk(null)} aria-label={t("dv.cancel")}><X size={12} weight="bold" /></button>
              </span>
            ) : (
              <button type="button" className="dv-bin" onClick={() => setAsk(d.id)} title={t("dv.signOutDevice")} aria-label={t("dv.signOutDevice")}>
                <Trash size={16} weight="bold" />
              </button>
            )} />
          ))}
        </ul>
      )}
    </section>
  );
}
