import { useEffect, useState, type FormEvent } from "react";
import { BookBookmark, CaretDown, Plus, Trash } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { ApiError } from "../../services/api/client";
import { authed } from "../../services/inbox/inboxApi";
import { firstLanguages, TERM_CHARS, type GlossaryState } from "./glossary";
import { languageLabelKey, TRANSLATION_LANGUAGES, type TranslationLanguage } from "./languages";

/** The user's own terms, under the translation form in Word and Excel. Same markup: src/legacy/glossary.ts. */
export function GlossaryCard() {
  const { t, locale } = useI18n();
  const { user } = useAuth();
  const userId = user?.id ?? null;
  const [open, setOpen] = useState(false);
  const [state, setState] = useState<GlossaryState | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [langs, setLangs] = useState(() => firstLanguages(locale));
  const [source, setSource] = useState("");
  const [target, setTarget] = useState("");

  const call = async (path: string, init?: { method: "POST" | "DELETE"; body?: unknown }): Promise<boolean> => {
    setBusy(true);
    setError(null);
    try {
      setState(await authed<GlossaryState>(path, locale, init));
      return true;
    } catch (err) {
      setError((err instanceof ApiError && err.serverMessage) || t("gl.error"));
      return false;
    } finally {
      setBusy(false);
    }
  };

  // Another account: its own terms.
  useEffect(() => {
    setState(null);
    setError(null);
  }, [userId]);
  useEffect(() => {
    if (open && userId) void call("me/glossary");
  }, [open, userId]); // eslint-disable-line react-hooks/exhaustive-deps

  const sameLang = langs[0] === langs[1];
  const canAdd = !busy && !!state && !sameLang && !!source.trim() && !!target.trim();
  const add = async (e: FormEvent) => {
    e.preventDefault();
    if (!canAdd) return;
    if (await call("me/glossary", { method: "POST", body: { source, sourceLang: langs[0], target, targetLang: langs[1] } })) {
      setSource("");
      setTarget("");
    }
  };

  const field = (side: 0 | 1) => (
    <div className="gl-row">
      <select aria-label={t("gl.lang")} value={langs[side]} onChange={(e) => {
        const l = e.target.value as TranslationLanguage;
        setLangs(side === 0 ? [l, langs[1]] : [langs[0], l]);
      }}>
        {TRANSLATION_LANGUAGES.map((l) => <option key={l} value={l}>{t(languageLabelKey(l))}</option>)}
      </select>
      <input type="text" maxLength={TERM_CHARS} aria-label={t(side === 0 ? "gl.source" : "gl.target")}
        placeholder={t(side === 0 ? "gl.sourcePh" : "gl.targetPh")} value={side === 0 ? source : target}
        onChange={(e) => (side === 0 ? setSource : setTarget)(e.target.value)} />
    </div>
  );

  return (
    <section className="tr-card">
      <button type="button" className="gl-head" aria-expanded={open} onClick={() => setOpen(!open)}>
        <span className="gl-ic"><BookBookmark size={18} weight="duotone" /></span>
        <span className="gl-title">{t("gl.title")}</span>
        {state ? <span className="gl-count">{state.terms.length} / {state.limit}</span> : null}
        <span className={`gl-caret${open ? " on" : ""}`}><CaretDown size={14} weight="bold" /></span>
      </button>
      {open ? <p className="gl-sub">{t("gl.sub")}</p> : null}
      {!open ? null : !user ? <p className="tr-hint">{t("gl.signIn")}</p> : (
        <>
          <form className="tr-card" onSubmit={(e) => void add(e)}>
            {field(0)}
            {field(1)}
            <button type="submit" className="tr-chip gl-add" disabled={!canAdd}><Plus size={13} weight="bold" />{t("gl.add")}</button>
          </form>
          {sameLang ? <p className="tr-hint">{t("gl.sameLang")}</p> : null}
          {error ? <p className="tr-hint" role="alert">{error}</p> : null}
          {!state && error ? <button type="button" className="tr-chip gl-add" onClick={() => void call("me/glossary")}>{t("gl.retry")}</button> : null}
          {!state ? (error ? null : <p className="sp-hint">{t("gl.loading")}</p>) : !state.terms.length ? <p className="sp-hint">{t("gl.empty")}</p> : (
            <ul className="gl-list">
              {state.terms.map((x) => (
                <li key={x.id}>
                  <span className="gl-pair">
                    <small>{x.sourceLang.toUpperCase()}</small><b>{x.source}</b>{" ↔ "}<small>{x.targetLang.toUpperCase()}</small>{x.target}
                  </span>
                  <button type="button" className="gl-del" disabled={busy} aria-label={`${t("gl.remove")}: ${x.source}`}
                    onClick={() => void call(`me/glossary/${x.id}`, { method: "DELETE" })}><Trash size={15} /></button>
                </li>
              ))}
            </ul>
          )}
          <p className="sp-hint">{t("gl.note")}</p>
        </>
      )}
    </section>
  );
}
