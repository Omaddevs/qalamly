// qalamly admin panel: a password gate, then a shell with a sidebar. Pages are picked by the
// hash: #users, #users/<id>, #payments, #donations, #notifications, #support, #support/<id>,
// #audit, #settings (the dashboard has no hash). The sidebar counts what waits (unanswered
// support, payments, donations), asked every 20 s; something new also shows in the tab title and,
// when allowed, as a browser notification.

import { useCallback, useEffect, useRef, useState, type FormEvent } from "react";
import { BellRinging, ChartLineUp, ClockCounterClockwise, CreditCard, GearSix, Heart, Lifebuoy, List, LockKey, Megaphone, Moon, SignOut, Sun, Users as UsersIcon, X } from "@phosphor-icons/react";
import { QalamNib } from "../components/Logo";
import { admin, AdminError, onSignedOut, type Badges } from "./api";
import { Audit } from "./Audit";
import { Dashboard } from "./Dashboard";
import { DonationsPage } from "./Donations";
import { NotificationsPage } from "./Notifications";
import { PaymentsPage } from "./Payments";
import { SettingsPage } from "./Settings";
import { SupportPage } from "./Support";
import { ToastProvider, useToast } from "./ui";
import { UserPage } from "./UserPage";
import { UsersPage } from "./Users";

const NAV = [
  { id: "stats", label: "Statistika", icon: ChartLineUp },
  { id: "users", label: "Foydalanuvchilar", icon: UsersIcon },
  { id: "payments", label: "Toʻlovlar", icon: CreditCard },
  { id: "donations", label: "Donatlar", icon: Heart },
  { id: "support", label: "Yordam", icon: Lifebuoy },
  { id: "notifications", label: "Xabarnomalar", icon: Megaphone },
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
  return { page, userId: (page === "users" || page === "support") && rest ? decodeURIComponent(rest) : null };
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

const BADGE_OF: Partial<Record<PageId, keyof Badges>> = { support: "support", payments: "payments", donations: "donations" };
const BADGES_MS = 20_000;

/** What waits for the team; new arrivals are announced (toast, tab title, browser notification). */
function useBadges(): Badges | null {
  const [b, setB] = useState<Badges | null>(null);
  const prev = useRef<Badges | null>(null);
  const toast = useToast();
  useEffect(() => {
    let live = true;
    const base = document.title.replace(/^\(\d+\) /, "");
    const tick = () => admin.badges().then((next) => {
      if (!live) return;
      const was = prev.current;
      prev.current = next;
      setB(next);
      const total = next.support + next.payments + next.donations;
      document.title = total ? `(${total}) ${base}` : base;
      if (!was) return;
      const news: string[] = [];
      if (next.support > was.support) news.push("Yordamda yangi xabar");
      if (next.payments > was.payments) news.push("Yangi toʻlov keldi");
      if (next.donations > was.donations) news.push("Yangi donat keldi");
      if (!news.length) return;
      toast(news.join(" · "));
      if (document.visibilityState !== "visible" && "Notification" in window && Notification.permission === "granted") {
        try {
          new Notification("qalamly admin", { body: news.join("\n"), tag: "qalamly-admin" });
        } catch { /* some browsers allow notifications only from a service worker */ }
      }
    }, () => { /* the next tick tries again */ });
    void tick();
    const id = window.setInterval(tick, BADGES_MS);
    return () => {
      live = false;
      window.clearInterval(id);
      document.title = base;
    };
  }, [toast]);
  return b;
}

function Shell({ theme, toggleTheme, onOut }: { theme: string; toggleTheme: () => void; onOut: () => void }) {
  const [route, setRoute] = useState(readRoute);
  const [menu, setMenu] = useState(false);
  const badges = useBadges();
  const [notifyPerm, setNotifyPerm] = useState(() => ("Notification" in window ? Notification.permission : "denied"));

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
          {NAV.map(({ id, label, icon: Icon }) => {
            const key = BADGE_OF[id];
            const n = key && badges ? badges[key] : 0;
            return (
              <button key={id} className={`ad-nav-item ${route.page === id ? "on" : ""}`} onClick={() => go(id)}>
                <Icon size={19} weight={route.page === id ? "fill" : "regular"} />
                <span>{label}</span>
                {n > 0 && <b className={`ad-nav-count${id === "support" ? " hot" : ""}`}>{n > 99 ? "99+" : n}</b>}
              </button>
            );
          })}
        </nav>
        <div className="ad-side-foot">
          {notifyPerm === "default" && (
            <button className="ad-nav-item" onClick={() => void Notification.requestPermission().then(setNotifyPerm)} title="Yangi xabar va toʻlovlar haqida brauzer xabari">
              <BellRinging size={19} />
              <span>Bildirishnomalarni yoqish</span>
            </button>
          )}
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
        {route.page === "support" && <SupportPage userId={route.userId} />}
        {route.page === "notifications" && <NotificationsPage />}
        {route.page === "audit" && <Audit />}
        {route.page === "settings" && <SettingsPage onOut={onOut} />}
      </main>
    </div>
  );
}
