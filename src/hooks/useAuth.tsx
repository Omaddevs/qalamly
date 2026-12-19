import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import { authService, type AuthUser, type DeviceLimit } from "../services/auth/authService";
import { rememberSignedIn } from "../services/auth/firstVisit";
import { useI18n } from "../i18n";
import { DeviceGate } from "../modules/account/DeviceGate";

interface AuthValue {
  user: AuthUser | null;
  /** True while the saved session (refresh cookie) is being checked on start-up. */
  restoring: boolean;
  setUser: (user: AuthUser) => void;
  signOut: () => Promise<void>;
  /** This device was signed out because the account was opened on another one. */
  removed: boolean;
  clearRemoved: () => void;
}

const AuthContext = createContext<AuthValue | null>(null);

export function AuthProvider({ children }: { children: ReactNode }) {
  const { locale } = useI18n();
  const [user, setUserState] = useState<AuthUser | null>(null);
  const [restoring, setRestoring] = useState(authService.configured);
  const [gate, setGate] = useState<DeviceLimit | null>(null);
  const [removed, setRemoved] = useState(false);

  // An account was open on this device: the sign-in page opens on "Kirish" from now on.
  useEffect(() => {
    if (user) rememberSignedIn();
  }, [user]);

  // The server's device limit: a picker over the pane; a removed device: back to sign-in, with why.
  useEffect(() => authService.onEvent((e) => {
    if (e.type === "limit") setGate(e.limit);
    else {
      setUserState(null);
      setRemoved(true);
    }
  }), []);

  useEffect(() => {
    if (!authService.configured) return;
    let alive = true;
    void authService.restore(locale).then((u) => {
      if (!alive) return;
      setUserState(u);
      setRestoring(false);
    });
    return () => {
      alive = false;
    };
    // restore once on start-up, not on every language change
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const setUser = useCallback((u: AuthUser) => {
    setUserState(u);
    setRemoved(false);
  }, []);
  const clearRemoved = useCallback(() => setRemoved(false), []);
  const signOut = useCallback(async () => {
    await authService.logout(locale);
    setUserState(null);
  }, [locale]);

  const closeGate = useCallback(() => {
    // A running session past the limit: leaving means signing this device out.
    if (gate?.kind === "refresh") void signOut();
    setGate(null);
  }, [gate, signOut]);
  const gateDone = useCallback((u: AuthUser) => {
    setGate(null);
    setUser(u);
  }, [setUser]);

  const value = useMemo(() => ({ user, restoring, setUser, signOut, removed, clearRemoved }), [user, restoring, setUser, signOut, removed, clearRemoved]);
  return (
    <AuthContext.Provider value={value}>
      {children}
      {gate ? <DeviceGate key={gate.ticket} limit={gate} onDone={gateDone} onCancel={closeGate} /> : null}
    </AuthContext.Provider>
  );
}

export function useAuth(): AuthValue {
  const ctx = useContext(AuthContext);
  if (!ctx) throw new Error("useAuth must be used inside <AuthProvider>");
  return ctx;
}
