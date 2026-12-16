// qalamly admin panel: a password gate, then a shell with a sidebar. Pages are picked by the
// hash: #users, #users/<id>, #payments, #donations, #audit, #settings (the dashboard has no hash).

import { useCallback, useEffect, useState, type FormEvent } from "react";
import { ChartLineUp, ClockCounterClockwise, CreditCard, GearSix, Heart, List, LockKey, Moon, SignOut, Sun, Users as UsersIcon, X } from "@phosphor-icons/react";
import { QalamNib } from "../components/Logo";
import { admin, AdminError, onSignedOut } from "./api";
import { Audit } from "./Audit";
import { Dashboard } from "./Dashboard";
import { DonationsPage } from "./Donations";
import { PaymentsPage } from "./Payments";
import { SettingsPage } from "./Settings";
import { ToastProvider } from "./ui";
import { UserPage } from "./UserPage";
import { UsersPage } from "./Users";

const NAV = [
  { id: "stats", label: "Statistika", icon: ChartLineUp },
  { id: "users", label: "Foydalanuvchilar", icon: UsersIcon },
  { id: "payments", label: "Toʻlovlar", icon: CreditCard },
  { id: "donations", label: "Donatlar", icon: Heart },
  { id: "audit", label: "Jurnal", icon: ClockCounterClockwise },
  { id: "settings", label: "Sozlamalar", icon: GearSix },
] as const;
type PageId = (typeof NAV)[number]["id"];

interface Route {
  page: PageId;
  userId: string | null;
}

function readRoute(): Route {
  const [head, rest] = window.location.hash.slice(1).split("/");
  const page = NAV.some((n) => n.id === head) ? (head as PageId) : "stats";
  return { page, userId: page === "users" && rest ? decodeURIComponent(rest) : null };
}

const THEME_KEY = "qalamly.admin.theme";
function useTheme(): [string, () => void] {
  const [theme, setTheme] = useState(() => localStorage.getItem(THEME_KEY) || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));
  useEffect(() => {
    localStorage.setItem(THEME_KEY, theme);
    document.documentElement.dataset.adTheme = theme;
    document.querySelector("meta[name=theme-color]")?.setAttribute("content", theme === "dark" ? "#0b0d11" : "#f5f6f8");
  }, [theme]);
  return [theme, () => setTheme((t) => (t === "dark" ? "light" : "dark"))];
}

function Brand() {
  return (
    <span className="ad-brand-mark">
      <QalamNib height={24} />
      <span className="ad-wm"><span className="wm-qalam">qalam</span><span className="wm-ly">ly</span></span>
      <span className="ad-brand-tag">Admin</span>
    </span>
  );
}

export function AdminApp() {
  const [state, setState] = useState<"checking" | "out" | "in">("checking");
  const [theme, toggleTheme] = useTheme();

  useEffect(() => {
    admin.me().then(() => setState("in"), () => setState("out"));
    return onSignedOut(() => setState("out"));
  }, []);

  return (
    <ToastProvider>
      {state === "checking" && <div className="ad-root ad-boot" />}
      {state === "out" && <Login onIn={() => setState("in")} />}
      {state === "in" && <Shell theme={theme} toggleTheme={toggleTheme} onOut={() => setState("out")} />}
    </ToastProvider>
  );
}

function Login({ onIn }: { onIn: () => void }) {
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const submit = async (e: FormEvent) => {
    e.preventDefault();
    if (!password || busy) return;
    setBusy(true);
    setError("");
    try {
      await admin.login(password);
      onIn();
    } catch (err) {
      setError(err instanceof AdminError ? err.message : "Xatolik");
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="ad-root ad-login">
      <form className="ad-login-card" onSubmit={submit}>
        <Brand />
        <h1>Boshqaruv paneli</h1>
        <p className="ad-muted">Davom etish uchun admin parolini kiriting.</p>
        <label className="ad-field">
          <span className="ad-field-label">Parol</span>
          <div className="ad-input-icon">
            <LockKey size={17} />
            <input type="password" autoFocus autoComplete="current-password" value={password} onChange={(e) => setPassword(e.target.value)} />
          </div>
        </label>
        {error && <div className="ad-form-error">{error}</div>}
        <button className="ad-btn ad-btn-primary ad-btn-block" disabled={busy || !password}>{busy ? "Tekshirilmoqda…" : "Kirish"}</button>
      </form>
    </div>
  );
}

function Shell({ theme, toggleTheme, onOut }: { theme: string; toggleTheme: () => void; onOut: () => void }) {
  const [route, setRoute] = useState(readRoute);
  const [menu, setMenu] = useState(false);

  useEffect(() => {
    const on = () => {
      setRoute(readRoute());
      window.scrollTo({ top: 0 });
    };
    window.addEventListener("hashchange", on);
    return () => window.removeEventListener("hashchange", on);
  }, []);

  const go = (id: PageId) => {
    window.location.hash = id === "stats" ? "" : id;
    setRoute({ page: id, userId: null });
    setMenu(false);
  };
  const logout = useCallback(async () => {
    await admin.logout().catch(() => {});
    onOut();
  }, [onOut]);

  return (
    <div className={`ad-root ad-shell ${menu ? "menu-open" : ""}`}>
      <aside className="ad-side">
        <div className="ad-brand">
          <Brand />
          <button className="ad-btn ad-btn-icon ad-btn-ghost ad-side-close" onClick={() => setMenu(false)} aria-label="Yopish"><X size={18} /></button>
        </div>
        <nav className="ad-nav">
          {NAV.map(({ id, label, icon: Icon }) => (
            <button key={id} className={`ad-nav-item ${route.page === id ? "on" : ""}`} onClick={() => go(id)}>
              <Icon size={19} weight={route.page === id ? "fill" : "regular"} />
              <span>{label}</span>
            </button>
          ))}
        </nav>
        <div className="ad-side-foot">
          <button className="ad-nav-item" onClick={toggleTheme}>
            {theme === "dark" ? <Sun size={19} /> : <Moon size={19} />}
            <span>{theme === "dark" ? "Yorugʻ rejim" : "Qorongʻi rejim"}</span>
          </button>
          <button className="ad-nav-item" onClick={logout}>
            <SignOut size={19} />
            <span>Chiqish</span>
          </button>
        </div>
      </aside>
      <div className="ad-scrim" onClick={() => setMenu(false)} />
      <main className="ad-main">
        <div className="ad-topbar">
          <button className="ad-btn ad-btn-icon ad-btn-ghost" onClick={() => setMenu(true)} aria-label="Menyu"><List size={20} /></button>
          <Brand />
        </div>
        {route.page === "stats" && <Dashboard />}
        {route.page === "users" && (route.userId ? <UserPage key={route.userId} id={route.userId} /> : <UsersPage />)}
        {route.page === "payments" && <PaymentsPage />}
        {route.page === "donations" && <DonationsPage />}
        {route.page === "audit" && <Audit />}
        {route.page === "settings" && <SettingsPage onOut={onOut} />}
      </main>
    </div>
  );
}
