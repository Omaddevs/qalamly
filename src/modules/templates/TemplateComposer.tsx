import { useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowLeft, ArrowsClockwise, Buildings, CheckCircle, Circle, CircleNotch, DownloadSimple, FileArrowUp,
  FilePlus, ListNumbers, MapPin, PencilSimple, Play, ShieldCheck, SignIn,
  Sparkle, Stop, User, WarningCircle,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, type Problem } from "../../components/AiProblem";
import { AiRequestError } from "../../services/ai/chatApi";
import { planTemplate, writeTemplate, type TemplatePlan } from "../../services/ai/templateApi";
import { insertDocxIntoDocument, openDocxAsNewDocument } from "../../services/office/document";
import { isWordForMac } from "../../services/office/officeHost";
import { MarkdownView } from "../chat/MarkdownView";
import { blueprintOf, type DocLang } from "./blueprints";
import type { TemplateInfo } from "./catalog";
import { dropRepeatedHeading, parseTemplateMarkdown, spansText } from "./docx/blocks";
import { buildDocx, docxFileName, type BuildInput } from "./docx/build";
import { toBase64 } from "./docx/zip";

type Stage = "form" | "planning" | "plan" | "writing" | "done";

interface Form {
  topic: string;
  details: string;
  lang: DocLang;
  /** Cover page: the organisation, the author and the city. */
  institution: string;
  author: string;
  city: string;
}
type TitleField = "institution" | "author" | "city";

/** Cover page details are remembered between documents: they rarely change. */
const PROFILE_KEY = "qalam.tpl.profile";
const TITLE_FIELDS: readonly TitleField[] = ["institution", "author", "city"];
const FIELD_ICON: Record<TitleField, Icon> = { institution: Buildings, author: User, city: MapPin };
const LANGS: readonly DocLang[] = ["uz", "ru", "en"];
const LANG_NAME: Record<DocLang, string> = { uz: "Oʻzbekcha", ru: "Русский", en: "English" };

function loadProfile(): Partial<Form> {
  try {
    const raw = JSON.parse(localStorage.getItem(PROFILE_KEY) ?? "{}") as Record<string, unknown>;
    return Object.fromEntries(TITLE_FIELDS.filter((k) => typeof raw[k] === "string").map((k) => [k, raw[k]]));
  } catch {
    return {};
  }
}
function saveProfile(f: Form) {
  try {
    localStorage.setItem(PROFILE_KEY, JSON.stringify(Object.fromEntries(TITLE_FIELDS.map((k) => [k, f[k]]))));
  } catch {
    // Storage may be off in some webviews: nothing to remember then.
  }
}

/** Alignment marks are for Word; the live preview shows plain lines. */
const previewText = (s: string) => s.replace(/^\s*(\^\^|>>)\s?/gm, "");
const countWords = (texts: readonly string[]) => texts.join(" ").split(/\s+/).filter((w) => /\p{L}/u.test(w)).length;

export function TemplateComposer({ template, inWord, onBack, onOpenAccount }: {
  template: TemplateInfo;
  inWord: boolean;
  onBack: () => void;
  onOpenAccount?: () => void;
}) {
  const { t, locale } = useI18n();
  const { connected } = useBackend();
  const { user } = useAuth();
  const bp = blueprintOf(template.id);
  const [form, setForm] = useState<Form>(() => ({
    topic: "", details: "", lang: template.languages.includes(locale) ? locale : "uz",
    institution: "", author: "", city: "", ...loadProfile(),
  }));
  const [stage, setStage] = useState<Stage>("form");
  const [plan, setPlan] = useState<TemplatePlan | null>(null);
  const [texts, setTexts] = useState<string[]>([]);
  const [current, setCurrent] = useState(0);
  const [live, setLive] = useState("");
  const [paused, setPaused] = useState(false);
  const [problem, setProblem] = useState<Problem>(null);
  const [note, setNote] = useState<"opened" | "inserted" | null>(null);
  const [acting, setActing] = useState(false);
  const abortRef = useRef<AbortController | null>(null);
  const liveRef = useRef<HTMLDivElement>(null);

  useEffect(() => () => abortRef.current?.abort(), []);
  useEffect(() => {
    const el = liveRef.current;
    if (el) el.scrollTop = el.scrollHeight;
  }, [live]);

  const set = <K extends keyof Form>(k: K, v: Form[K]) => setForm((f) => ({ ...f, [k]: v }));
  const request = (signal?: AbortSignal) => ({
    template: template.id, topic: form.topic.trim(), details: form.details, lang: form.lang, uiLang: locale, signal,
  });

  const describe = (err: unknown): Problem => {
    if (err instanceof AiRequestError) {
      if (err.code === "UNAUTHORIZED") return { kind: "signIn" };
      if (err.code === "NETWORK") return { kind: "error", text: t("chat.err.network") };
      if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED" || err.code === "FREE_MONTH_EXCEEDED" || err.code === "FREE_PAUSED") return { kind: "quota", text: err.serverMessage ?? t("bl.quota") };
      return { kind: "error", text: err.serverMessage ?? t("chat.err.generic") };
    }
    return { kind: "error", text: t("chat.err.generic") };
  };

  const begin = (): AbortController | null => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return null;
    }
    setProblem(null);
    abortRef.current?.abort();
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    return ctrl;
  };

  const makePlan = async () => {
    const ctrl = begin();
    if (!ctrl) return;
    saveProfile(form);
    setStage("planning");
    try {
      const p = await planTemplate(request(ctrl.signal));
      setPlan(p);
      setTexts([]);
      setStage("plan");
    } catch (err) {
      if (ctrl.signal.aborted) return;
      setProblem(describe(err));
      setStage(plan ? "plan" : "form");
    }
  };

  /** Write every section that is not written yet, one request each; stops at the first failure. */
  const write = async (p: TemplatePlan | null, have: string[]) => {
    const ctrl = begin();
    if (!ctrl) return;
    if (!p) saveProfile(form);
    setStage("writing");
    setPaused(false);
    const out = [...have];
    const total = p ? p.sections.length : 1;
    try {
      for (let i = out.length; i < total; i++) {
        setCurrent(i);
        setLive("");
        const res = await writeTemplate({ ...request(ctrl.signal), ...(p ? { plan: p, section: i } : {}), onText: setLive });
        out.push(res.text);
        setTexts([...out]);
      }
      setLive("");
      setStage("done");
    } catch (err) {
      setPaused(true);
      if (!ctrl.signal.aborted) setProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
    }
  };

  const stop = () => {
    abortRef.current?.abort();
    setPaused(true);
  };

  const restart = () => {
    abortRef.current?.abort();
    setPlan(null);
    setTexts([]);
    setLive("");
    setPaused(false);
    setProblem(null);
    setNote(null);
    setStage("form");
  };

  const buildInput = useMemo((): BuildInput | null => {
    if (stage !== "done") return null;
    const info = { ...form, year: new Date().getFullYear() };
    if (plan) {
      return {
        templateId: template.id, lang: form.lang, title: plan.title, info,
        sections: plan.sections.map((s, i) => ({ heading: s.heading, blocks: dropRepeatedHeading(parseTemplateMarkdown(texts[i] ?? "", 1), s.heading) })),
      };
    }
    const blocks = parseTemplateMarkdown(texts[0] ?? "", 0);
    const head = blocks.find((b) => b.type === "heading" && b.level === 0);
    const title = head && head.type === "heading" ? spansText(head.spans) : form.topic.trim();
    return { templateId: template.id, lang: form.lang, title, info, blocks };
  }, [stage, plan, texts, form, template.id]);

  const act = async (kind: "open" | "insert" | "download") => {
    if (!buildInput) return;
    setProblem(null);
    setNote(null);
    const bytes = buildDocx(buildInput);
    if (kind === "download") {
      const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
      const a = document.createElement("a");
      a.href = url;
      a.download = docxFileName(buildInput.title);
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      return;
    }
    setActing(true);
    try {
      if (kind === "open") await openDocxAsNewDocument(toBase64(bytes));
      else await insertDocxIntoDocument(toBase64(bytes));
      setNote(kind === "open" ? "opened" : "inserted");
    } catch {
      setProblem({ kind: "error", text: t(kind === "open" ? "tpl.err.open" : "tpl.err.insert") });
    } finally {
      setActing(false);
    }
  };

  /** Word for Mac cannot save a download from the pane: there the document is opened instead. */
  const canDownload = !(inWord && isWordForMac());
  const canStart = connected && form.topic.trim().length >= 2;
  const total = plan ? plan.sections.length : 1;

  const problemBox = problem?.kind === "signIn" ? (
    <div className="tl-notice info" role="status">
      <SignIn size={16} weight="bold" />
      <span>{t("tpl.signIn")}</span>
      {onOpenAccount ? <button type="button" className="tr-chip" onClick={onOpenAccount}>{t("tpl.signInBtn")}</button> : null}
    </div>
  ) : problem?.kind === "quota" ? (
    <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
  ) : problem?.kind === "error" ? (
    <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{problem.text}</span></div>
  ) : null;

  const header = (
    <div className="tc-head">
      <button type="button" className="tc-back" onClick={() => { abortRef.current?.abort(); onBack(); }}>
        <ArrowLeft size={15} weight="bold" />{t("tpl.back")}
      </button>
      <span className="tp-cat">{t(`tpl.cat.${template.category}` as MessageKey)}</span>
      <h2 className="tc-title">{template.title[locale]}</h2>
      <p className="tc-desc">{template.description[locale]}</p>
    </div>
  );

  // ── Form ────────────────────────────────────────────────────────────────
  if (stage === "form" || stage === "planning") {
    const busy = stage === "planning";
    return (
      <div className="tr tc">
        {header}
        <section className="tr-card tc-form">
          <label className="tc-label" htmlFor="tc-topic">{t("tpl.form.topic")}</label>
          <textarea id="tc-topic" className="tc-input tc-topic" rows={2} maxLength={500} value={form.topic} disabled={busy}
            placeholder={t(`tpl.form.topicPh.${template.category}` as MessageKey)} onChange={(e) => set("topic", e.target.value)} />

          <label className="tc-label" htmlFor="tc-details">{t("tpl.form.details")} <i>· {t("tpl.form.optional")}</i></label>
          <textarea id="tc-details" className="tc-input" rows={3} maxLength={3000} value={form.details} disabled={busy}
            placeholder={t("tpl.form.detailsPh")} onChange={(e) => set("details", e.target.value)} />

          <span className="tc-label">{t("tpl.form.lang")}</span>
          <div className="tc-langs" role="radiogroup" aria-label={t("tpl.form.lang")}>
            {LANGS.filter((l) => template.languages.includes(l)).map((l) => (
              <button key={l} type="button" role="radio" aria-checked={form.lang === l} disabled={busy}
                className={`tc-lang${form.lang === l ? " on" : ""}`} onClick={() => set("lang", l)}>{LANG_NAME[l]}</button>
            ))}
          </div>

          {bp.titlePage ? (
            <fieldset className="tc-title-page" disabled={busy}>
              <legend className="tc-label">{t("tpl.form.titlePage")}</legend>
              {TITLE_FIELDS.map((k) => {
                const Ic = FIELD_ICON[k];
                return (
                  <div key={k} className="au-field tc-field">
                    <span className="au-field-ic" aria-hidden><Ic size={17} /></span>
                    <span className="au-field-sep" aria-hidden />
                    <input value={form[k]} maxLength={200} placeholder={t(`tpl.form.${k}` as MessageKey)}
                      aria-label={t(`tpl.form.${k}` as MessageKey)} onChange={(e) => set(k, e.target.value)} />
                  </div>
                );
              })}
              <p className="tc-hint">{t("tpl.form.titleHint")}</p>
            </fieldset>
          ) : null}

          {problemBox}

          <button type="button" className="tr-go" disabled={!canStart || busy}
            onClick={() => void (bp.long ? makePlan() : write(null, []))}>
            {busy ? <CircleNotch size={18} weight="bold" className="au-spin" /> : bp.long ? <ListNumbers size={18} weight="fill" /> : <Sparkle size={18} weight="fill" />}
            {busy ? t("tpl.planning") : t(bp.long ? "tpl.start.long" : "tpl.start.single")}
          </button>
          {busy ? <button type="button" className="tr-chip tc-cancel" onClick={() => { abortRef.current?.abort(); setStage("form"); }}>{t("tpl.stop")}</button> : null}
        </section>
        <ConnectionAlert compact />
      </div>
    );
  }

  // ── Plan ────────────────────────────────────────────────────────────────
  if (stage === "plan" && plan) {
    return (
      <div className="tr tc">
        {header}
        <section className="tr-card">
          <span className="tc-label">{t("tpl.plan.title")}</span>
          <h3 className="tc-plan-title">{plan.title}</h3>
          <ol className="tc-plan">
            {plan.sections.map((s, i) => (
              <li key={i}>
                <b>{s.heading}</b>
                {s.subsections.length ? <ul>{s.subsections.map((sub, k) => <li key={k}>{sub}</li>)}</ul> : null}
              </li>
            ))}
          </ol>
          <p className="tc-hint">{t("tpl.plan.hint", { count: plan.sections.length })}</p>
          {problemBox}
          <button type="button" className="tr-go" disabled={!connected} onClick={() => void write(plan, [])}>
            <Play size={18} weight="fill" />{t("tpl.plan.write")}
          </button>
          <div className="tc-row">
            <button type="button" className="tr-chip" onClick={() => void makePlan()}><ArrowsClockwise size={13} weight="bold" />{t("tpl.plan.again")}</button>
            <button type="button" className="tr-chip" onClick={() => setStage("form")}><PencilSimple size={13} weight="bold" />{t("tpl.edit")}</button>
          </div>
        </section>
      </div>
    );
  }

  // ── Writing and done ────────────────────────────────────────────────────
  const writing = stage === "writing" && !paused;
  const doneCount = texts.length;
  return (
    <div className="tr tc">
      {header}
      <section className="tr-card">
        {plan ? (
          <>
            <div className="tc-progress-head">
              <span className="tc-label">{t("tpl.progress", { done: doneCount, total })}</span>
              <span className="tc-bar" aria-hidden><i style={{ width: `${(doneCount / total) * 100}%` }} /></span>
            </div>
            <ol className="tc-steps">
              {plan.sections.map((s, i) => {
                const state = i < doneCount ? "done" : i === current && writing ? "now" : "todo";
                return (
                  <li key={i} className={state}>
                    {state === "done" ? <CheckCircle size={16} weight="fill" /> : state === "now" ? <CircleNotch size={16} weight="bold" className="au-spin" /> : <Circle size={16} />}
                    <span>{s.heading}</span>
                  </li>
                );
              })}
            </ol>
          </>
        ) : null}

        {stage === "writing" ? (
          <>
            <span className="tc-label">{writing ? (plan ? t("tpl.writing", { name: plan.sections[current]?.heading ?? "" }) : t("tpl.writingDoc")) : t("tpl.paused")}</span>
            {live || writing ? (
              <div className="tc-live" ref={liveRef}>
                {live ? <MarkdownView text={previewText(live)} /> : <div className="tr-skel" aria-hidden><i /><i /><i /></div>}
              </div>
            ) : null}
            {problemBox}
            {writing ? (
              <button type="button" className="tr-go" onClick={stop}><Stop size={18} weight="fill" />{t("tpl.stop")}</button>
            ) : (
              <>
                <button type="button" className="tr-go" disabled={!connected} onClick={() => void write(plan, texts)}>
                  <Play size={18} weight="fill" />{t("tpl.resume")}
                </button>
                <div className="tc-row">
                  <button type="button" className="tr-chip" onClick={restart}><FilePlus size={13} weight="bold" />{t("tpl.restart")}</button>
                </div>
              </>
            )}
          </>
        ) : (
          <>
            <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{t("tpl.done", { words: countWords(texts).toLocaleString(locale) })}</span></div>
            {inWord ? (
              <>
                <button type="button" className="tr-go" disabled={acting} onClick={() => void act("open")}>
                  {acting ? <CircleNotch size={18} weight="bold" className="au-spin" /> : <FilePlus size={18} weight="fill" />}{t("tpl.open")}
                </button>
                <button type="button" className="btn tc-wide" disabled={acting} onClick={() => void act("insert")}>
                  <FileArrowUp size={16} weight="bold" />{t("tpl.insert")}
                </button>
              </>
            ) : null}
            {canDownload ? (
              <button type="button" className={inWord ? "tr-chip tc-wide" : "tr-go"} onClick={() => void act("download")}>
                <DownloadSimple size={inWord ? 14 : 18} weight="bold" />{t("tpl.download")}
              </button>
            ) : null}
            {note ? <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{t(note === "opened" ? "tpl.opened" : "tpl.inserted")}</span></div> : null}
            {problemBox}
            {plan && bp.tocHeading ? <p className="tc-hint">{t("tpl.tocNote")}</p> : null}
            <div className="wr-integrity"><ShieldCheck size={16} weight="fill" /><span>{t("tpl.verify")}</span></div>
            <div className="tc-row">
              <button type="button" className="tr-chip" onClick={restart}><FilePlus size={13} weight="bold" />{t("tpl.restart")}</button>
            </div>
          </>
        )}
      </section>
    </div>
  );
}
