import { useEffect, useRef, useState } from "react";
import {
  ArrowRight, CircleNotch, EnvelopeSimple, Eye, EyeSlash, Info, LockSimple, TelegramLogo, User, WarningCircle,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { getApiConfig } from "../../services/api/config";
import { authService, type AuthMode } from "../../services/auth/authService";
import { firstAuthMode } from "../../services/auth/firstVisit";
import { loginProblem, normalizeLogin, passwordStrength, passwordTooShort } from "../../services/auth/validation";
import { openAuthDialog } from "../../services/office/dialog";
import { useBackend } from "../../hooks/useBackend";
import { Wordmark } from "../../components/Logo";
import { describeAuthError, type AuthErrorView } from "./authErrors";
import { TelegramFlow } from "./TelegramFlow";
import { GoogleBrowserFlow } from "./GoogleBrowserFlow";
import { clientPlatform } from "../../services/api/app";
import { RemovedNotice } from "./DeviceGate";

function Field({ icon: Ic, bad, children, trailing }: { icon: Icon; bad?: boolean; children: React.ReactNode; trailing?: React.ReactNode }) {
  return (
    <div className={`au-field${bad ? " bad" : ""}`}>
      <span className="au-field-ic" aria-hidden><Ic size={18} /></span>
      <span className="au-field-sep" aria-hidden />
      {children}
      {trailing}
    </div>
  );
}

export function GoogleMark() {
  return (
    <svg width="18" height="18" viewBox="0 0 48 48" aria-hidden>
      <path fill="#FFC107" d="M43.6 20.5H42V20H24v8h11.3C33.7 32.7 29.2 36 24 36c-6.6 0-12-5.4-12-12s5.4-12 12-12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 12.9 4 4 12.9 4 24s8.9 20 20 20 20-8.9 20-20c0-1.3-.1-2.4-.4-3.5z" />
      <path fill="#FF3D00" d="M6.3 14.7l6.6 4.8C14.7 15.1 19 12 24 12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 16.3 4 9.7 8.3 6.3 14.7z" />
      <path fill="#4CAF50" d="M24 44c5.2 0 9.9-2 13.4-5.2l-6.2-5.2C29.2 35.1 26.7 36 24 36c-5.2 0-9.6-3.3-11.3-7.9l-6.5 5C9.5 39.6 16.2 44 24 44z" />
      <path fill="#1976D2" d="M43.6 20.5H42V20H24v8h11.3c-.8 2.2-2.2 4.2-4.1 5.6l6.2 5.2C37 39.2 44 34 44 24c0-1.3-.1-2.4-.4-3.5z" />
    </svg>
  );
}

/** Sign in / sign up, ported from qalam-ai's AuthPage for the narrow task pane. */
export function AuthPanel() {
  const { t, locale } = useI18n();
  const { setUser, removed, clearRemoved } = useAuth();
  const { features } = useBackend();
  const [mode, setMode] = useState<AuthMode>(firstAuthMode);
  const isSignup = mode === "signup";
  const [name, setName] = useState("");
  const [id, setId] = useState("");
  const [pw, setPw] = useState("");
  const [show, setShow] = useState(false);
  const [touched, setTouched] = useState<{ id?: boolean; pw?: boolean }>({});
  const [busy, setBusy] = useState(false);
  const [googleBusy, setGoogleBusy] = useState(false);
  const [error, setError] = useState<AuthErrorView | null>(null);
  const [note, setNote] = useState<string | null>(null);
  const [viaTelegram, setViaTelegram] = useState(false);
  /** Google in the user's own browser: the api address it runs on. */
  const [viaBrowser, setViaBrowser] = useState<string | null>(null);
  const idRef = useRef<HTMLInputElement>(null);
  const nameRef = useRef<HTMLInputElement>(null);
  /** A note to show once the tab has changed (changing tab clears the old messages). */
  const carryNote = useRef<string | null>(null);

  useEffect(() => {
    setError(null);
    setNote(carryNote.current);
    carryNote.current = null;
    setTouched({});
  }, [mode]);

  const problem = loginProblem(id);
  const idError = problem === "empty" ? t("au.err.loginEmpty") : problem === "phone" ? t("au.err.phone") : problem === "email" ? t("au.err.email") : null;
  const pwError = passwordTooShort(pw) ? t("au.err.password") : null;
  const score = passwordStrength(pw);
  const strengthLabel = t("au.strength").split("|")[score] ?? "";

  const submit = async (e: React.FormEvent) => {
    e.preventDefault();
    setTouched({ id: true, pw: true });
    setError(null);
    setNote(null);
    if (idError || pwError) return;
    setBusy(true);
    try {
      const login = normalizeLogin(id);
      setUser(isSignup ? await authService.register(login, pw, name.trim(), locale) : await authService.login(login, pw, locale));
    } catch (err) {
      const view = describeAuthError(err, t);
      if (!isSignup && view.switchTo === "signup") {
        // No account yet: the sign-up tab, with the login and password kept, one tap from done.
        carryNote.current = t("au.notFoundSignup");
        setMode("signup");
        setTimeout(() => nameRef.current?.focus(), 0);
        return;
      }
      setError(view);
    } finally {
      setBusy(false);
    }
  };

  const google = async (inOffice = false) => {
    setError(null);
    setNote(null);
    setViaBrowser(null);
    const api = getApiConfig();
    if (!api.ok) return setError({ msg: t("au.err.offline"), switchTo: null });
    if (features && !features.google) return setError({ msg: t("au.g.disabled"), switchTo: null });
    // Office on a computer opens its dialog in its own window, without the browser's saved Google
    // accounts: there the sign-in runs in the real browser. Office on the web has the browser's own.
    const platform = clientPlatform();
    if (!inOffice && (platform === "PC" || platform === "Mac")) return setViaBrowser(api.baseUrl);
    setGoogleBusy(true);
    try {
      const res = await openAuthDialog(authService.googleUrl(mode, locale, api.baseUrl));
      if (res.ok) setUser(authService.acceptDialogSession(res.message));
      else if (res.reason === "unsupported") setError({ msg: t("au.g.unsupported"), switchTo: null });
      else if (res.reason === "closed") setNote(t("au.g.cancelled"));
      else setError({ msg: t("au.g.failed"), switchTo: null });
    } catch (err) {
      setError(describeAuthError(err, t));
    } finally {
      setGoogleBusy(false);
    }
  };

  const switchMode = (next: AuthMode) => {
    setMode(next);
    setViaTelegram(false);
    setViaBrowser(null);
    idRef.current?.focus();
  };

  return (
    <section className="au-card">
      <div className="au-logo"><Wordmark size={26} /></div>
      {removed ? <RemovedNotice onClose={clearRemoved} /> : null}

      <div className="au-tabs" role="tablist" aria-label={t("au.tabs")}>
        {(["login", "signup"] as const).map((m) => (
          <button key={m} type="button" role="tab" aria-selected={mode === m} className={mode === m ? "on" : undefined}
            onClick={() => switchMode(m)}>
            {m === "login" ? t("au.login") : t("au.signup")}
          </button>
        ))}
        <span className={`au-tabs-thumb ${mode}`} aria-hidden />
      </div>

      <h1 className="au-h" key={`h-${mode}`}>{isSignup ? t("au.hSignup") : t("au.hLogin")}</h1>
      <p className="au-lead" key={`l-${mode}`}>{isSignup ? t("au.leadSignup") : t("au.leadLogin")}</p>

      {viaBrowser ? (
        <GoogleBrowserFlow baseUrl={viaBrowser} onCancel={() => setViaBrowser(null)} onDialog={() => void google(true)} />
      ) : viaTelegram ? (
        <TelegramFlow name={name.trim()} mode={mode} onCancel={() => setViaTelegram(false)}
          onSwitch={() => setMode(isSignup ? "login" : "signup")} />
      ) : (
        <>
          <form className="au-form" onSubmit={submit} noValidate>
            {isSignup ? (
              <Field icon={User}>
                <input ref={nameRef} type="text" placeholder={t("au.namePh")} autoComplete="name" value={name} maxLength={80}
                  onChange={(e) => setName(e.target.value)} aria-label={t("au.name")} />
              </Field>
            ) : null}

            <Field icon={EnvelopeSimple} bad={!!(touched.id && idError)}>
              <input ref={idRef} type="text" inputMode="email" placeholder={t("au.idPh")} autoComplete="username"
                value={id} maxLength={120} onChange={(e) => setId(e.target.value)}
                onBlur={() => setTouched((x) => ({ ...x, id: true }))}
                aria-label={t("au.idPh")} aria-invalid={!!(touched.id && idError)} aria-describedby="au-id-err" />
            </Field>
            {touched.id && idError ? <p className="au-err" id="au-id-err">{idError}</p> : null}

            <Field icon={LockSimple} bad={!!(touched.pw && pwError)} trailing={
              <button type="button" className="au-eye" onClick={() => setShow((s) => !s)} aria-label={show ? t("au.hidePw") : t("au.showPw")}>
                {show ? <Eye size={18} /> : <EyeSlash size={18} />}
              </button>
            }>
              <input type={show ? "text" : "password"} placeholder={isSignup ? t("au.pwNewPh") : t("au.pwPh")}
                autoComplete={isSignup ? "new-password" : "current-password"} value={pw} maxLength={200}
                onChange={(e) => setPw(e.target.value)} onBlur={() => setTouched((x) => ({ ...x, pw: true }))}
                aria-label={t("au.pw")} aria-invalid={!!(touched.pw && pwError)} aria-describedby="au-pw-err" />
            </Field>
            {touched.pw && pwError ? <p className="au-err" id="au-pw-err">{pwError}</p> : null}

            {isSignup ? (
              pw ? (
                <div className="au-meter" aria-live="polite">
                  <div className="bars">{[1, 2, 3, 4].map((n) => <i key={n} className={score >= n ? `on s${score}` : undefined} />)}</div>
                  <span>{strengthLabel}</span>
                </div>
              ) : null
            ) : (
              <div className="au-row">
                <button type="button" className="au-link" onClick={() => { setError(null); setNote(t("au.soon", { what: t("au.resetPw") })); }}>
                  {t("au.forgot")}
                </button>
              </div>
            )}

            {error ? (
              <div className="au-alert" role="alert">
                <WarningCircle size={16} weight="fill" /><span>{error.msg}</span>
                {error.switchTo && error.switchTo !== mode ? (
                  <button type="button" className="au-alert-go" onClick={() => switchMode(error.switchTo!)}>
                    {error.switchTo === "login" ? t("au.login") : t("au.createAccount")}<ArrowRight size={12} weight="bold" />
                  </button>
                ) : null}
              </div>
            ) : null}
            {note ? <div className="au-alert info" role="status"><Info size={16} weight="fill" /><span>{note}</span></div> : null}

            <button className="au-submit" type="submit" disabled={busy}>
              {busy ? <CircleNotch size={18} className="au-spin" /> : isSignup ? t("au.signup") : t("au.login")}
            </button>
          </form>

          <div className="au-or"><span>{t("au.or")}</span></div>

          <div className="au-social">
            <button type="button" disabled={googleBusy} onClick={() => void google()}>
              {googleBusy ? <CircleNotch size={18} className="au-spin" /> : <GoogleMark />}Google
            </button>
            <button type="button" onClick={() => {
              setNote(null);
              if (features && !features.telegram) return setError({ msg: t("au.tg.disabled"), switchTo: null });
              setError(null);
              setViaTelegram(true);
            }}>
              <TelegramLogo size={19} weight="fill" color="#229ED9" />Telegram
            </button>
          </div>
        </>
      )}

      <p className="au-switch">
        {isSignup ? t("au.haveAccount") : t("au.noAccount")}{" "}
        <button type="button" onClick={() => switchMode(isSignup ? "login" : "signup")}>
          {isSignup ? t("au.login") : t("au.createAccount")}
        </button>
      </p>
      {/* Google and Telegram create an account from either tab, so the terms show on both. */}
      <p className="au-agree">
        {t("au.agree")}{" "}
        <a href="https://qalamly.uz/terms.html" target="_blank" rel="noopener noreferrer">{t("au.terms")}</a>
        {" · "}
        <a href="https://qalamly.uz/privacy.html" target="_blank" rel="noopener noreferrer">{t("au.privacy")}</a>
      </p>
    </section>
  );
}
