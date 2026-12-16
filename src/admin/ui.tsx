// Building blocks shared by the admin pages.

import { createContext, useCallback, useContext, useEffect, useRef, useState, type ReactNode } from "react";
import { ArrowClockwise, ArrowDownRight, ArrowUpRight, CheckCircle, GoogleLogo, Key, Minus, TelegramLogo, WarningCircle, X } from "@phosphor-icons/react";
import { AdminError } from "./api";
import { fmt, initials, pct, PLAN_LABEL } from "./format";

/* ───────── data loading ───────── */

export interface Loaded<T> {
  data: T | null;
  error: AdminError | null;
  busy: boolean;
  reload: () => void;
  setData: (next: T) => void;
}

/** Load `fn` now and whenever `deps` change; the previous data stays on screen while reloading. */
export function useLoad<T>(fn: () => Promise<T>, deps: unknown[]): Loaded<T> {
  const [data, setData] = useState<T | null>(null);
  const [error, setError] = useState<AdminError | null>(null);
  const [busy, setBusy] = useState(true);
  const [tick, setTick] = useState(0);
  const fnRef = useRef(fn);
  fnRef.current = fn;
  useEffect(() => {
    let live = true;
    setBusy(true);
    fnRef.current().then(
      (d) => live && (setData(d), setError(null)),
      (e: unknown) => live && setError(e instanceof AdminError ? e : new AdminError(0, "ERROR", String(e))),
    ).finally(() => live && setBusy(false));
    return () => {
      live = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [...deps, tick]);
  const reload = useCallback(() => setTick((t) => t + 1), []);
  return { data, error, busy, reload, setData };
}

/* ───────── toasts ───────── */

interface Toast {
  id: number;
  text: string;
  kind: "ok" | "err";
}
const ToastCtx = createContext<(text: string, kind?: Toast["kind"]) => void>(() => {});
export const useToast = () => useContext(ToastCtx);

export function ToastProvider({ children }: { children: ReactNode }) {
  const [items, setItems] = useState<Toast[]>([]);
  const push = useCallback((text: string, kind: Toast["kind"] = "ok") => {
    const id = Date.now() + Math.random();
    setItems((xs) => [...xs, { id, text, kind }]);
    setTimeout(() => setItems((xs) => xs.filter((x) => x.id !== id)), kind === "err" ? 6000 : 3200);
  }, []);
  return (
    <ToastCtx.Provider value={push}>
      {children}
      <div className="ad-toasts" role="status" aria-live="polite">
        {items.map((t) => (
          <div key={t.id} className={`ad-toast ${t.kind}`}>
            {t.kind === "ok" ? <CheckCircle size={18} weight="fill" /> : <WarningCircle size={18} weight="fill" />}
            <span>{t.text}</span>
          </div>
        ))}
      </div>
    </ToastCtx.Provider>
  );
}

/** Run an admin action: busy flag, a toast for the result, errors shown not thrown. */
export function useAction() {
  const toast = useToast();
  const [busy, setBusy] = useState(false);
  const run = useCallback(async <T,>(fn: () => Promise<T>, done?: string): Promise<T | undefined> => {
    setBusy(true);
    try {
      const out = await fn();
      if (done) toast(done);
      return out;
    } catch (e) {
      toast(e instanceof Error ? e.message : String(e), "err");
      return undefined;
    } finally {
      setBusy(false);
    }
  }, [toast]);
  return { busy, run };
}

/* ───────── layout ───────── */

export function PageHead({ title, sub, children }: { title: ReactNode; sub?: ReactNode; children?: ReactNode }) {
  return (
    <header className="ad-head">
      <div>
        <h1>{title}</h1>
        {sub && <p>{sub}</p>}
      </div>
      {children && <div className="ad-head-tools">{children}</div>}
    </header>
  );
}

export function Card({ title, sub, right, children, className = "" }: { title?: ReactNode; sub?: ReactNode; right?: ReactNode; children?: ReactNode; className?: string }) {
  return (
    <section className={`ad-card ${className}`}>
      {(title || right) && (
        <div className="ad-card-head">
          <div>
            {title && <h2>{title}</h2>}
            {sub && <p>{sub}</p>}
          </div>
          {right}
        </div>
      )}
      {children}
    </section>
  );
}

export function Segmented<T extends string | number>({ value, onChange, options }: { value: T; onChange: (v: T) => void; options: { value: T; label: ReactNode; count?: number }[] }) {
  return (
    <div className="ad-seg" role="tablist">
      {options.map((o) => (
        <button key={String(o.value)} role="tab" aria-selected={value === o.value} className={value === o.value ? "on" : ""} onClick={() => onChange(o.value)}>
          {o.label}
          {o.count != null && <span className="ad-seg-count">{fmt(o.count)}</span>}
        </button>
      ))}
    </div>
  );
}

export const RANGES = [
  { value: 7, label: "7 kun" },
  { value: 30, label: "30 kun" },
  { value: 90, label: "90 kun" },
  { value: 365, label: "1 yil" },
];

export function RefreshButton({ onClick, busy }: { onClick: () => void; busy: boolean }) {
  return (
    <button className={`ad-btn ad-btn-icon ${busy ? "spinning" : ""}`} onClick={onClick} aria-label="Yangilash" title="Yangilash">
      <ArrowClockwise size={16} />
    </button>
  );
}

/** Change against the previous period of the same length. */
export function Delta({ now, prev }: { now: number; prev: number }) {
  if (!prev && !now) return <span className="ad-delta flat"><Minus size={11} /> 0%</span>;
  if (!prev) return <span className="ad-delta up"><ArrowUpRight size={12} /> yangi</span>;
  const d = (now - prev) / prev;
  if (Math.abs(d) < 0.005) return <span className="ad-delta flat"><Minus size={11} /> 0%</span>;
  return (
    <span className={`ad-delta ${d > 0 ? "up" : "down"}`} title={`Oldingi davr: ${fmt(prev)}`}>
      {d > 0 ? <ArrowUpRight size={12} /> : <ArrowDownRight size={12} />}
      {pct(Math.abs(d))}
    </span>
  );
}

export function Kpi({ label, value, icon, delta, foot, accent }: { label: string; value: ReactNode; icon?: ReactNode; delta?: ReactNode; foot?: ReactNode; accent?: boolean }) {
  return (
    <div className={`ad-card ad-kpi ${accent ? "accent" : ""}`}>
      <div className="ad-kpi-top">
        <span className="ad-kpi-label">
          {icon && <span className="ad-kpi-ic">{icon}</span>}
          {label}
        </span>
        {delta}
      </div>
      <b className="ad-kpi-value">{value}</b>
      {foot && <p className="ad-kpi-foot">{foot}</p>}
    </div>
  );
}

export function ErrorBox({ error, onRetry }: { error: Error; onRetry?: () => void }) {
  return (
    <div className="ad-card ad-error">
      <WarningCircle size={22} />
      <div>
        <b>Maʼlumotni yuklab boʻlmadi</b>
        <p>{error.message}</p>
      </div>
      {onRetry && <button className="ad-btn" onClick={onRetry}>Qayta urinish</button>}
    </div>
  );
}

export function Empty({ children }: { children: ReactNode }) {
  return <div className="ad-empty">{children}</div>;
}

export function Skeleton({ h = 120 }: { h?: number }) {
  return <div className="ad-card ad-sk" style={{ height: h }} />;
}

/* ───────── people ───────── */

export function Avatar({ name, fallback, url, size = 34 }: { name: string | null; fallback?: string | null; url?: string | null; size?: number }) {
  const [broken, setBroken] = useState(false);
  if (url && !broken) {
    return <img className="ad-avatar" src={url} alt="" width={size} height={size} referrerPolicy="no-referrer" onError={() => setBroken(true)} />;
  }
  return (
    <span className="ad-avatar" style={{ width: size, height: size, fontSize: size * 0.38 }} aria-hidden>
      {initials(name, fallback ?? null)}
    </span>
  );
}

export function PlanBadge({ plan, blocked }: { plan: string; blocked?: boolean }) {
  if (blocked) return <span className="ad-badge bad">Bloklangan</span>;
  return <span className={`ad-badge ${plan === "free" ? "" : "pro"}`}>{PLAN_LABEL[plan] ?? plan}</span>;
}

export function Methods({ linked }: { linked: { google: boolean; telegram: boolean; password: boolean } }) {
  return (
    <span className="ad-methods">
      {linked.google && <span title="Google" className="m-google"><GoogleLogo size={14} weight="bold" /></span>}
      {linked.telegram && <span title="Telegram" className="m-telegram"><TelegramLogo size={14} weight="fill" /></span>}
      {linked.password && <span title="Parol" className="m-password"><Key size={14} weight="bold" /></span>}
    </span>
  );
}

/* ───────── dialogs ───────── */

export function Modal({ title, onClose, children, footer, wide }: { title: ReactNode; onClose: () => void; children: ReactNode; footer?: ReactNode; wide?: boolean }) {
  useEffect(() => {
    const on = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    window.addEventListener("keydown", on);
    return () => window.removeEventListener("keydown", on);
  }, [onClose]);
  return (
    <div className="ad-modal-wrap" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div className={`ad-modal ${wide ? "wide" : ""}`} role="dialog" aria-modal="true">
        <div className="ad-modal-head">
          <h3>{title}</h3>
          <button className="ad-btn ad-btn-icon ad-btn-ghost" onClick={onClose} aria-label="Yopish"><X size={18} /></button>
        </div>
        <div className="ad-modal-body">{children}</div>
        {footer && <div className="ad-modal-foot">{footer}</div>}
      </div>
    </div>
  );
}

export function Field({ label, hint, children }: { label: string; hint?: ReactNode; children: ReactNode }) {
  return (
    <label className="ad-field">
      <span className="ad-field-label">{label}</span>
      {children}
      {hint && <span className="ad-field-hint">{hint}</span>}
    </label>
  );
}

export function Pager({ page, pages, onPage, total }: { page: number; pages: number; onPage: (p: number) => void; total: number }) {
  if (pages <= 1) return <div className="ad-pager"><span>Jami: {fmt(total)}</span></div>;
  return (
    <div className="ad-pager">
      <span>Jami: {fmt(total)}</span>
      <div>
        <button className="ad-btn ad-btn-sm" disabled={page <= 1} onClick={() => onPage(page - 1)}>← Oldingi</button>
        <span className="ad-pager-n">{page} / {pages}</span>
        <button className="ad-btn ad-btn-sm" disabled={page >= pages} onClick={() => onPage(page + 1)}>Keyingi →</button>
      </div>
    </div>
  );
}
