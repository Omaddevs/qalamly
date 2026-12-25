import { useCallback, useEffect, useRef, useState } from "react";
import { AppWindow, ArrowLeft, ArrowSquareOut, CircleNotch, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { authService, type BrowserRequest } from "../../services/auth/authService";
import { openExternal } from "../../services/office/dialog";
import { describeAuthError, type AuthErrorView } from "./authErrors";
import { GoogleMark } from "./AuthPanel";

/** Only ever open the page the server named, on the server's own address. */
const sameServer = (url: string, baseUrl: string) => {
  try {
    const u = new URL(url);
    return u.protocol === "https:" || u.hostname === "localhost" ? u.origin === new URL(baseUrl).origin : false;
  } catch {
    return false;
  }
};

/**
 * Google sign-in in the user's own browser (Chrome, Safari, Edge), where their Google accounts are
 * saved. Office's dialog window has none of them. The pane opens the page, shows the code the page
 * shows too, and waits: once Google has named the account, the session starts here.
 */
export function GoogleBrowserFlow({ baseUrl, onCancel, onDialog }: {
  baseUrl: string; onCancel: () => void; onDialog: () => void;
}) {
  const { t, locale } = useI18n();
  const { setUser } = useAuth();
  const [req, setReq] = useState<BrowserRequest | null>(null);
  const [phase, setPhase] = useState<"starting" | "waiting" | "finishing" | "expired">("starting");
  const [error, setError] = useState<AuthErrorView | null>(null);
  const finishing = useRef(false);

  const open = useCallback((r: BrowserRequest) => {
    if (sameServer(r.url, baseUrl)) openExternal(r.url);
  }, [baseUrl]);

  const start = useCallback(async () => {
    setPhase("starting");
    setError(null);
    finishing.current = false;
    try {
      const r = await authService.browserStart(locale);
      setReq(r);
      setPhase("waiting");
      open(r);
    } catch (err) {
      setError(describeAuthError(err, t));
      setPhase("expired");
    }
  }, [locale, open, t]);

  useEffect(() => {
    void start();
    // Once, on opening; "Qaytadan boşlash" starts again.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Ask the server every 2 s, and at once when the person comes back to Office.
  useEffect(() => {
    if (!req || phase !== "waiting") return;
    const ctrl = new AbortController();
    let timer: number | undefined;
    const tick = async () => {
      window.clearTimeout(timer);
      try {
        const s = await authService.browserStatus(req, ctrl.signal);
        if (ctrl.signal.aborted) return;
        if (s.status === "done") {
          if (finishing.current) return;
          finishing.current = true;
          setPhase("finishing");
          try {
            setUser(await authService.browserFinish(req, locale));
          } catch (err) {
            const view = describeAuthError(err, t);
            setError(view);
            setPhase("expired");
          }
          return;
        }
        if (s.status === "failed") {
          setError({ msg: ("error" in s && s.error?.message) || t("au.g.failed"), switchTo: null });
          setPhase("expired");
          return;
        }
        if (s.status === "expired") {
          setPhase("expired");
          return;
        }
      } catch (err) {
        if (ctrl.signal.aborted) return;
        const view = describeAuthError(err, t);
        if (view.expired) {
          setPhase("expired");
          return;
        }
      }
      timer = window.setTimeout(() => void tick(), 2000);
    };
    const onBack = () => {
      if (document.visibilityState === "visible") void tick();
    };
    void tick();
    document.addEventListener("visibilitychange", onBack);
    window.addEventListener("focus", onBack);
    return () => {
      ctrl.abort();
      window.clearTimeout(timer);
      document.removeEventListener("visibilitychange", onBack);
      window.removeEventListener("focus", onBack);
    };
  }, [req, phase, locale, setUser, t]);

  const busy = phase === "starting" || phase === "finishing";

  return (
    <div className="au-form">
      <div className="tg-head">
        <span className="tg-badge gb-badge"><GoogleMark /></span>
        <div><b>{t("gb.title")}</b><small>{t("gb.lead")}</small></div>
      </div>

      {phase === "expired" ? (
        <>
          <div className="au-alert" role="alert"><WarningCircle size={16} weight="fill" /><span>{error?.msg ?? t("gb.expired")}</span></div>
          <button className="au-submit" type="button" onClick={() => void start()}>{t("gb.restart")}</button>
        </>
      ) : (
        <>
          <div className="gb-code" aria-live="polite">
            <div><small>{t("gb.code")}</small><span>{t("gb.codeHint")}</span></div>
            <b>{req?.code ?? "····"}</b>
          </div>
          <p className="tg-status s-opened" aria-live="polite">
            <CircleNotch size={14} className="au-spin" />{t(phase === "finishing" ? "gb.finishing" : "gb.waiting")}
          </p>
          <button className="au-submit gb-open" type="button" disabled={busy || !req} onClick={() => req && open(req)}>
            <ArrowSquareOut size={18} weight="bold" />{t("gb.reopen")}
          </button>
        </>
      )}

      <div className="gb-links">
        <button type="button" className="au-link" onClick={onDialog} disabled={phase === "finishing"}>
          <AppWindow size={14} weight="bold" /> {t("gb.inOffice")}
        </button>
        <button type="button" className="au-link" onClick={onCancel} disabled={phase === "finishing"}>
          <ArrowLeft size={14} weight="bold" /> {t("tg.otherWay")}
        </button>
      </div>
    </div>
  );
}
