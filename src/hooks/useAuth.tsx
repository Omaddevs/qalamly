import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import { authService, type AuthUser } from "../services/auth/authService";
import { useI18n } from "../i18n";

interface AuthValue {
  user: AuthUser | null;
  /** True while the saved session (refresh cookie) is being checked on start-up. */
  restoring: boolean;
  setUser: (user: AuthUser) => void;
  signOut: () => Promise<void>;
}

const AuthContext = createContext<AuthValue | null>(null);

export function AuthProvider({ children }: { children: ReactNode }) {
  const { locale } = useI18n();
  const [user, setUserState] = useState<AuthUser | null>(null);
  const [restoring, setRestoring] = useState(authService.configured);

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

  const setUser = useCallback((u: AuthUser) => setUserState(u), []);
  const signOut = useCallback(async () => {
    await authService.logout(locale);
    setUserState(null);
  }, [locale]);

  const value = useMemo(() => ({ user, restoring, setUser, signOut }), [user, restoring, setUser, signOut]);
  return <AuthContext.Provider value={value}>{children}</AuthContext.Provider>;
}

export function useAuth(): AuthValue {
  const ctx = useContext(AuthContext);
  if (!ctx) throw new Error("useAuth must be used inside <AuthProvider>");
  return ctx;
}
