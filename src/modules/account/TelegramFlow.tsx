import { useEffect, useRef, useState } from "react";
import { ArrowLeft, ArrowRight, CheckCircle, CircleNotch, Key, Phone, TelegramLogo, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { authService, type AuthMode, type TelegramRequest, type TelegramStatus } from "../../services/auth/authService";
import { phoneDigits, prettyUzPhone } from "../../services/auth/validation";
import { openExternal } from "../../services/office/dialog";
import { describeAuthError, type AuthErrorView } from "./authErrors";

/** Only ever open Telegram links that came back from the server, never anything else. */
const isTelegramLink = (url: string) => /^https:\/\/t\.me\/[\w?=&%-]+$/i.test(url);

const AUTOFILL_KEY = "qalam.tg.autofill";
const readAutofill = () => {
  try {
    return localStorage.getItem(AUTOFILL_KEY) !== "off";
  } catch {
    return true;
  }
};

/**
 * Telegram sign-in, as on qalam-ai: phone → the bot confirms it is the user's own number → 6-digit code.
 * With "avtomatik kiritiş" on, the code is filled in and submitted as soon as the bot confirms.
 */
export function TelegramFlow({ name, mode, onCancel, onSwitch }: {
  name: string; mode: AuthMode; onCancel: () => void; onSwitch: () => void;
}) {
  const { t, locale } = useI18n();
  const { setUser } = useAuth();
  const [phone, setPhone] = useState("");
  const [req, setReq] = useState<TelegramRequest | null>(null);
  const [status, setStatus] = useState<TelegramStatus>("pending");
  const [code, setCode] = useState("");
  const [auto, setAuto] = useState(readAutofill);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<AuthErrorView | null>(null);
  const phoneRef = useRef<HTMLInputElement>(null);
  const codeRef = useRef<HTMLInputElement>(null);
  const submitted = useRef(false);

  useEffect(() => phoneRef.current?.focus(), []);

  const start = async (e: React.FormEvent) => {
    e.preventDefault();
    const d = phoneDigits(phone).replace(/^998/, "");
    if (d.length !== 9) return setError({ msg: t("tg.fullNumber"), switchTo: null });
    setBusy(true);
    setError(null);
    try {
      const r = await authService.telegramStart(`+998${d}`, mode, locale);
      setReq(r);
      setStatus("pending");
      setCode("");
      submitted.current = false;
    } catch (err) {
      setError(describeAuthError(err, t));
    } finally {
      setBusy(false);
    }
  };

  const verify = async (value = code) => {
    if (!req || phoneDigits(value).length !== 6 || busy) return;
    setBusy(true);
    setError(null);
    try {
      setUser(await authService.telegramVerify(req.id, phoneDigits(value), name, mode, locale));
    } catch (err) {
      const view = describeAuthError(err, t);
      setError(view);
      submitted.current = false;
      if (view.expired) setStatus("expired");
    } finally {
      setBusy(false);
    }
  };

  // poll while waiting for the bot; stop once expired or verified
  useEffect(() => {
    if (!req || status === "expired" || status === "verified") return;
    const ctrl = new AbortController();
    let timer: number | undefined;
    const tick = async () => {
      try {
        const s = await authService.telegramStatus(req.id, ctrl.signal);
        setStatus(s.status);
        if (s.status === "verified") {
          if (auto && s.code && !submitted.current) {
            submitted.current = true;
            setCode(s.code);
            void verify(s.code);
          } else codeRef.current?.focus();
          return;
        }
        if (s.status === "expired") return;
      } catch {
        if (ctrl.signal.aborted) return;
      }
      timer = window.setTimeout(tick, 2000);
    };
    void tick();
    return () => {
      ctrl.abort();
      window.clearTimeout(timer);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [req, auto, status === "verified", status === "expired"]);

  const toggleAuto = (on: boolean) => {
    setAuto(on);
    try {
      localStorage.setItem(AUTOFILL_KEY, on ? "on" : "off");
    } catch {
      // storage unavailable: the choice lasts for this session only
    }
  };

  const alert = error ? (
    <div className="au-alert" role="alert">
      <WarningCircle size={16} weight="fill" /><span>{error.msg}</span>
      {error.switchTo && error.switchTo !== mode ? (
        <button type="button" className="au-alert-go" onClick={() => { setError(null); onSwitch(); }}>
          {error.switchTo === "login" ? t("au.login") : t("au.createAccount")}<ArrowRight size={12} weight="bold" />
        </button>
      ) : null}
    </div>
  ) : null;
  const back = (
    <button type="button" className="au-link tg-back" onClick={req ? () => { setReq(null); setError(null); } : onCancel}>
      <ArrowLeft size={14} weight="bold" />{req ? t("tg.changeNumber") : t("tg.otherWay")}
    </button>
  );

  if (!req) {
    return (
      <form className="au-form" onSubmit={start} noValidate>
        <div className="tg-head">
          <span className="tg-badge"><TelegramLogo size={22} weight="fill" /></span>
          <div><b>{t("tg.title")}</b><small>{t("tg.lead")}</small></div>
        </div>
        <div className={`au-field${error ? " bad" : ""}`}>
          <span className="au-field-ic" aria-hidden><Phone size={18} /></span>
          <span className="au-field-sep" aria-hidden />
          <span className="tg-prefix">+998</span>
          <input ref={phoneRef} type="tel" inputMode="numeric" autoComplete="tel-national" placeholder="90 123 45 67"
            value={prettyUzPhone(phone)} onChange={(e) => setPhone(e.target.value)} aria-label={t("tg.phone")} />
        </div>
        {alert}
        <button className="au-submit tg-submit" type="submit" disabled={busy}>
          {busy ? <CircleNotch size={18} className="au-spin" /> : <><TelegramLogo size={18} weight="fill" />{t("tg.getCode")}</>}
        </button>
        {back}
      </form>
    );
  }

  return (
    <form className="au-form" onSubmit={(e) => { e.preventDefault(); void verify(); }} noValidate>
      <div className="tg-head">
        <span className="tg-badge"><TelegramLogo size={22} weight="fill" /></span>
        <div>
          <b>{req.phone.replace(/^(\+998)(\d\d)(\d{3})(\d\d)(\d\d)$/, "$1 $2 $3 $4 $5")}</b>
          <small>{t("tg.goBot")}</small>
        </div>
      </div>

      {status === "expired" ? (
        <div className="au-alert" role="alert"><WarningCircle size={16} weight="fill" /><span>{t("tg.expired")}</span></div>
      ) : (
        <>
          <button type="button" className="au-submit tg-bot" disabled={!isTelegramLink(req.botUrl)}
            onClick={() => isTelegramLink(req.botUrl) && openExternal(req.botUrl)}>
            <TelegramLogo size={19} weight="fill" />{t("tg.fromBot")}
          </button>
          <p className="tg-howto">{t("tg.howto")}</p>
          <p className={`tg-status s-${status}`} aria-live="polite">
            {status === "verified" ? <CheckCircle size={15} weight="fill" /> : <CircleNotch size={14} className="au-spin" />}
            {t(status === "verified" ? "tg.st.verified" : status === "opened" ? "tg.st.opened" : "tg.st.pending")}
          </p>
          <div className="au-field tg-code">
            <span className="au-field-ic" aria-hidden><Key size={18} /></span>
            <span className="au-field-sep" aria-hidden />
            <input ref={codeRef} inputMode="numeric" autoComplete="one-time-code" placeholder="• • • • • •" maxLength={6}
              value={code} aria-label={t("tg.code")}
              onChange={(e) => {
                const v = phoneDigits(e.target.value).slice(0, 6);
                setCode(v);
                if (v.length === 6) void verify(v);
              }} />
          </div>
        </>
      )}

      <label className="tg-auto">
        <input type="checkbox" checked={auto} onChange={(e) => toggleAuto(e.target.checked)} />
        {t("tg.auto")}
      </label>

      {status !== "expired" ? alert : null}

      {status === "expired" ? (
        <button className="au-submit tg-submit" type="button" onClick={() => setReq(null)}>{t("tg.restart")}</button>
      ) : (
        <button className="au-submit tg-submit" type="submit" disabled={busy || code.length !== 6}>
          {busy ? <CircleNotch size={18} className="au-spin" /> : t("tg.confirm")}
        </button>
      )}
      {back}
    </form>
  );
}
