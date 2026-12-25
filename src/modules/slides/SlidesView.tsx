// PowerPoint's presentation builder. The open presentation is the template: the add-in reads its
// layouts and sample slides, the AI writes an academic deck for them, the person looks it through
// (swapping pictures, reading the speaker notes), and the add-in builds it in PowerPoint from the
// template itself. A copy of the file taken first puts everything back with one button.

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowClockwise, ArrowCounterClockwise, ArrowsClockwise, Buildings, CaretDown, ChalkboardTeacher, CheckCircle, CircleNotch, Copy,
  FileArrowUp, FilePlus, GraduationCap, Image as ImageIcon, ImageBroken, MapPin, Paperclip, PencilSimple, PresentationChart,
  ShieldCheck, SignIn, Sparkle, Stop, Table as TableIcon, User, WarningCircle, X,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, type Problem } from "../../components/AiProblem";
import { AiRequestError } from "../../services/ai/chatApi";
import { fetchImage, generateDeck, searchImages, type CommonsImage, type DeckLang, type Level } from "../../services/ai/slidesApi";
import { readAttachment, AttachmentError, type Attachment } from "../chat/attachments";
import { buildDeck, pictureKey, restorePresentation, snapshotPresentation, type BuildResult, type PictureData } from "../../services/office/slides/build";
import { cutPicture } from "../../services/office/slides/picture";
import { readTemplate, type TemplateRead } from "../../services/office/slides/template";
import { creditLine, parseSlotText, type Deck, type DeckSlide, type SlideRole, type Slot } from "../../services/office/slides/text";

type Stage = "form" | "writing" | "review" | "building" | "done";

interface Form {
  topic: string;
  details: string;
  lang: DeckLang;
  level: Level;
  slides: number;
  images: boolean;
  removeSamples: boolean;
  name: string;
  institution: string;
  supervisor: string;
  city: string;
}
type AuthorField = "name" | "institution" | "supervisor" | "city";

/** The title slide details and the usual choices are remembered between decks. */
const PROFILE_KEY = "qalam.slides.profile";
const AUTHOR_FIELDS: readonly AuthorField[] = ["name", "institution", "supervisor", "city"];
const FIELD_ICON: Record<AuthorField, Icon> = { name: User, institution: Buildings, supervisor: ChalkboardTeacher, city: MapPin };
const FIELD_LABEL: Record<AuthorField, MessageKey> = {
  name: "sl.form.author", institution: "sl.form.institution", supervisor: "sl.form.supervisor", city: "sl.form.city",
};
const LEVELS: readonly Level[] = ["school", "college", "bachelor", "master", "conference"];
const LANGS: readonly DeckLang[] = ["uz", "ru", "en"];
const LANG_NAME: Record<DeckLang, string> = { uz: "Oʻzbekcha", ru: "Русский", en: "English" };
const MIN_SLIDES = 6;
const MAX_SLIDES = 25;
const MAX_SOURCES = 5;
/** Matches the server's price (backend/src/me/quota.ts slidesCost) for the hint by the button. */
const slidesCost = (n: number, sources: readonly Attachment[]) => {
  let chars = 0;
  let files = 0;
  for (const s of sources) {
    if (s.kind === "text") chars += s.text.length;
    else files += s.kind === "image" ? 1 : Math.ceil(s.data.length / 1_000_000);
  }
  return Math.min(30, 4 + Math.floor(n / 12) + Math.floor(chars / 10_000) + files);
};

function loadProfile(): Partial<Form> {
  try {
    const raw = JSON.parse(localStorage.getItem(PROFILE_KEY) ?? "{}") as Record<string, unknown>;
    const out: Partial<Form> = {};
    for (const k of AUTHOR_FIELDS) if (typeof raw[k] === "string") out[k] = raw[k] as string;
    if (LEVELS.includes(raw.level as Level)) out.level = raw.level as Level;
    if (typeof raw.slides === "number" && raw.slides >= MIN_SLIDES && raw.slides <= MAX_SLIDES) out.slides = raw.slides;
    if (typeof raw.images === "boolean") out.images = raw.images;
    return out;
  } catch {
    return {};
  }
}
function saveProfile(f: Form) {
  try {
    localStorage.setItem(PROFILE_KEY, JSON.stringify({ ...Object.fromEntries(AUTHOR_FIELDS.map((k) => [k, f[k]])), level: f.level, slides: f.slides, images: f.images }));
  } catch {
    // Storage may be off in some webviews.
  }
}

/** A picture for one slot of one slide, as the review shows it. */
interface Pic {
  status: "loading" | "ready" | "none" | "off";
  candidates: CommonsImage[];
  /** Which candidate is shown; -1 for the person's own picture. */
  index: number;
  data?: PictureData & { preview: string };
  credit?: string;
}

const ROLE_ICON: Partial<Record<SlideRole, Icon>> = { title: PresentationChart, table: TableIcon, picture: ImageIcon, references: GraduationCap };

/** The slot a fill goes in, for its size. */
function slotOf(tpl: TemplateRead | null, use: string, key: string): Slot | undefined {
  return (tpl?.samples.get(use)?.slots ?? tpl?.layouts.get(use)?.slots)?.find((s) => s.key === key);
}

/** A slide's title and its first lines, for its card. */
function summary(slide: DeckSlide, tpl: TemplateRead | null): { title: string; lines: string[]; table: DeckSlide["fills"][number]["table"] } {
  const kinds = slide.fills.map((f) => ({ f, kind: slotOf(tpl, slide.use, f.slot)?.kind }));
  const titleFill = kinds.find((k) => k.kind === "title" && k.f.text) ?? kinds.find((k) => k.f.text);
  const title = titleFill?.f.text ? parseSlotText(titleFill.f.text, "title").map((p) => p.text).join(" ") : "";
  const lines = kinds
    .filter((k) => k !== titleFill && k.f.text)
    .flatMap((k) => parseSlotText(k.f.text as string, k.kind ?? "body").map((p) => (p.level ? `   ${p.text}` : p.text)));
  const table = slide.fills.find((f) => f.table)?.table ?? null;
  return { title, lines, table };
}

export function SlidesView({ inPowerPoint, onOpenAccount }: { inPowerPoint: boolean; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { connected } = useBackend();
  const { user } = useAuth();
  const [form, setForm] = useState<Form>(() => ({
    topic: "", details: "", lang: locale === "ru" || locale === "en" ? locale : "uz", level: "bachelor", slides: 12, images: true,
    removeSamples: true, name: "", institution: "", supervisor: "", city: "", ...loadProfile(),
  }));
  const [sources, setSources] = useState<Attachment[]>([]);
  const [sourceError, setSourceError] = useState<string | null>(null);
  const [tpl, setTpl] = useState<TemplateRead | null>(null);
  const [tplState, setTplState] = useState<"idle" | "reading" | "ready" | "error" | "old">("idle");
  const [stage, setStage] = useState<Stage>("form");
  const [deck, setDeck] = useState<Deck | null>(null);
  const [deckTpl, setDeckTpl] = useState<TemplateRead | null>(null);
  const [progress, setProgress] = useState<{ slides: number; titles: string[] }>({ slides: 0, titles: [] });
  const [pics, setPics] = useState<Record<string, Pic>>({});
  const [built, setBuilt] = useState<{ done: number; total: number }>({ done: 0, total: 0 });
  const [result, setResult] = useState<BuildResult | null>(null);
  const [stoppedBuild, setStoppedBuild] = useState(false);
  const [problem, setProblem] = useState<Problem>(null);
  const [restore, setRestore] = useState<"idle" | "busy" | "done" | "failed">("idle");
  const [snapshotMissing, setSnapshotMissing] = useState(false);
  const [openNotes, setOpenNotes] = useState<number | null>(null);
  const [copied, setCopied] = useState<string | null>(null);
  const [authorOpen, setAuthorOpen] = useState(false);
  const abortRef = useRef<AbortController | null>(null);
  const picsAbort = useRef<AbortController | null>(null);
  const snapshot = useRef<string | null>(null);
  const stopBuild = useRef(false);
  const fileInput = useRef<HTMLInputElement>(null);
  const ownPicInput = useRef<HTMLInputElement>(null);
  const ownPicFor = useRef<{ key: string; slot: Slot | undefined } | null>(null);

  const set = <K extends keyof Form>(k: K, v: Form[K]) => setForm((f) => ({ ...f, [k]: v }));

  const read = useCallback(async () => {
    if (!inPowerPoint) return;
    setTplState("reading");
    try {
      const r = await readTemplate();
      setTpl(r);
      setTplState("ready");
    } catch (err) {
      setTplState(err instanceof Error && /PowerPointApi/.test(err.message) ? "old" : "error");
    }
  }, [inPowerPoint]);

  useEffect(() => {
    void read();
    return () => {
      abortRef.current?.abort();
      picsAbort.current?.abort();
    };
  }, [read]);

  const describe = (err: unknown): Problem => {
    if (err instanceof AiRequestError) {
      if (err.code === "UNAUTHORIZED") return { kind: "signIn" };
      if (err.code === "NETWORK") return { kind: "error", text: t("chat.err.network") };
      if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED" || err.code === "FREE_PAUSED") return { kind: "quota", text: err.serverMessage ?? t("bl.quota") };
      return { kind: "error", text: err.serverMessage ?? t("chat.err.generic") };
    }
    return { kind: "error", text: t("chat.err.generic") };
  };

  // ── Sources ────────────────────────────────────────────────────────────────
  const addSources = async (files: FileList | null) => {
    setSourceError(null);
    for (const file of Array.from(files ?? []).slice(0, MAX_SOURCES - sources.length)) {
      try {
        const a = await readAttachment(file);
        setSources((list) => (list.length < MAX_SOURCES ? [...list, a] : list));
      } catch (err) {
        const name = err instanceof AttachmentError ? err.fileName : file.name;
        const code = err instanceof AttachmentError ? err.code : "unreadable";
        setSourceError(t(`chat.file.${code}` as MessageKey, { name }));
      }
    }
  };

  // ── Pictures ───────────────────────────────────────────────────────────────
  /** Show candidate `index` of a picture (or the next that loads), cut to its slot. */
  const showCandidate = async (key: string, slot: Slot | undefined, candidates: CommonsImage[], from: number, signal: AbortSignal) => {
    for (let i = from; i < Math.min(candidates.length, from + 4); i++) {
      const c = candidates[i];
      if (!c) break;
      try {
        const blob = await fetchImage(c.url, locale, signal);
        const credit = creditLine(c);
        const data = await cutPicture(blob, slot?.w ?? 16, slot?.h ?? 9, credit);
        if (signal.aborted) return;
        setPics((p) => ({ ...p, [key]: { status: "ready", candidates, index: i, data, credit } }));
        return;
      } catch {
        if (signal.aborted) return;
      }
    }
    setPics((p) => ({ ...p, [key]: { status: "none", candidates, index: -2 } }));
  };

  const loadPictures = useCallback(async (d: Deck, read: TemplateRead) => {
    picsAbort.current?.abort();
    const ctrl = new AbortController();
    picsAbort.current = ctrl;
    const jobs: { key: string; query: string; slot: Slot | undefined }[] = [];
    d.slides.forEach((s, i) => s.fills.forEach((f) => {
      if (f.image) jobs.push({ key: pictureKey(i, f.slot), query: f.image, slot: slotOf(read, s.use, f.slot) });
    }));
    setPics(Object.fromEntries(jobs.map((j) => [j.key, { status: "loading", candidates: [], index: 0 } satisfies Pic])));
    // Two at a time: quick enough, and gentle on Wikimedia.
    let next = 0;
    const worker = async () => {
      while (next < jobs.length && !ctrl.signal.aborted) {
        const job = jobs[next++];
        if (!job) break;
        try {
          const candidates = await searchImages(job.query, locale, ctrl.signal);
          if (!candidates.length) setPics((p) => ({ ...p, [job.key]: { status: "none", candidates, index: -2 } }));
          else await showCandidate(job.key, job.slot, candidates, 0, ctrl.signal);
        } catch {
          if (!ctrl.signal.aborted) setPics((p) => ({ ...p, [job.key]: { status: "none", candidates: [], index: -2 } }));
        }
      }
    };
    await Promise.all([worker(), worker()]);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [locale]);

  const nextPicture = (key: string, slot: Slot | undefined) => {
    const p = pics[key];
    if (!p?.candidates.length || !picsAbort.current) return;
    const from = (p.index + 1) % p.candidates.length;
    setPics((all) => ({ ...all, [key]: { ...p, status: "loading" } }));
    void showCandidate(key, slot, p.candidates, Math.max(0, from), picsAbort.current.signal);
  };

  const pickOwn = (key: string, slot: Slot | undefined) => {
    ownPicFor.current = { key, slot };
    ownPicInput.current?.click();
  };

  const ownPicked = async (files: FileList | null) => {
    const file = files?.[0];
    const target = ownPicFor.current;
    if (!file || !target) return;
    try {
      const data = await cutPicture(file, target.slot?.w ?? 16, target.slot?.h ?? 9);
      setPics((p) => ({ ...p, [target.key]: { status: "ready", candidates: p[target.key]?.candidates ?? [], index: -1, data } }));
    } catch {
      setProblem({ kind: "error", text: t("chat.file.unreadable", { name: file.name }) });
    }
  };

  const togglePicture = (key: string) => setPics((p) => {
    const cur = p[key];
    if (!cur) return p;
    if (cur.status === "off") return { ...p, [key]: { ...cur, status: cur.data ? "ready" : "none" } };
    return { ...p, [key]: { ...cur, status: "off" } };
  });

  // ── Writing ────────────────────────────────────────────────────────────────
  const write = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    saveProfile(form);
    // The template is read again: the person may have opened another one since.
    let read = tpl;
    try {
      read = await readTemplate();
      setTpl(read);
      setTplState("ready");
    } catch {
      if (!read) {
        setTplState("error");
        return;
      }
    }
    abortRef.current?.abort();
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setProgress({ slides: 0, titles: [] });
    setStage("writing");
    try {
      const d = await generateDeck({
        topic: form.topic, details: form.details, lang: form.lang, level: form.level, slides: form.slides, images: form.images,
        author: { name: form.name, institution: form.institution, supervisor: form.supervisor, city: form.city },
        template: read.desc, sources, uiLang: locale, signal: ctrl.signal,
        onProgress: (slides, titles) => setProgress({ slides, titles }),
      });
      setDeck(d);
      setDeckTpl(read);
      setStage("review");
      setOpenNotes(null);
      if (form.images) void loadPictures(d, read);
      else setPics({});
    } catch (err) {
      if (ctrl.signal.aborted) {
        setStage("form");
        return;
      }
      setProblem(describe(err));
      setStage("form");
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
    }
  };

  // ── Building ───────────────────────────────────────────────────────────────
  const build = async () => {
    if (!deck || !deckTpl) return;
    setProblem(null);
    setResult(null);
    setRestore("idle");
    setStoppedBuild(false);
    stopBuild.current = false;
    setBuilt({ done: 0, total: deck.slides.length });
    setStage("building");
    snapshot.current = await snapshotPresentation().catch(() => null);
    setSnapshotMissing(!snapshot.current);
    const pictures = new Map<string, PictureData>();
    for (const [key, p] of Object.entries(pics)) if (p.status === "ready" && p.data) pictures.set(key, p.data);
    try {
      const r = await buildDeck(deck, deckTpl, snapshot.current, {
        removeSamples: form.removeSamples && deckTpl.samples.size > 0,
        pictures,
        onProgress: (done, total) => setBuilt({ done, total }),
        stopped: () => stopBuild.current,
      });
      setResult(r);
      setStoppedBuild(stopBuild.current);
      setStage("done");
      void read();
    } catch {
      setProblem({ kind: "error", text: t("sl.err.build") });
      setStage("review");
    }
  };

  const undo = async () => {
    if (!snapshot.current) return;
    setRestore("busy");
    try {
      await restorePresentation(snapshot.current);
      setRestore("done");
      void read();
    } catch {
      setRestore("failed");
    }
  };

  const restart = () => {
    abortRef.current?.abort();
    picsAbort.current?.abort();
    setDeck(null);
    setPics({});
    setResult(null);
    setProblem(null);
    setRestore("idle");
    setStage("form");
  };

  const copy = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopied(id);
      window.setTimeout(() => setCopied((c) => (c === id ? null : c)), 1600);
    } catch {
      // clipboard unavailable in this host
    }
  };

  const credits = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    for (const p of Object.values(pics)) {
      if (p.status === "ready" && p.credit && !seen.has(p.credit)) {
        seen.add(p.credit);
        list.push(p.credit);
      }
    }
    return list;
  }, [pics]);

  const allNotes = useMemo(() => (deck ? deck.slides.map((s, i) => (s.notes ? `${t("sl.slide", { n: i + 1 })}\n${s.notes}` : "")).filter(Boolean).join("\n\n") : ""), [deck, t]);

  // ── Pieces ─────────────────────────────────────────────────────────────────
  const problemBox = problem?.kind === "signIn" ? (
    <div className="tl-notice info" role="status">
      <SignIn size={16} weight="bold" />
      <span>{t("sl.signIn")}</span>
      {onOpenAccount ? <button type="button" className="tr-chip" onClick={onOpenAccount}>{t("sl.signInBtn")}</button> : null}
    </div>
  ) : problem?.kind === "quota" ? (
    <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
  ) : problem?.kind === "error" ? (
    <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{problem.text}</span></div>
  ) : null;

  const hero = (
    <header className="tr-head sl-head">
      <div className="tr-wash" aria-hidden />
      <div className="tr-paper" aria-hidden />
      <span className="tr-greet"><PresentationChart size={14} weight="fill" />{t("sl.greet")}</span>
      <h2 className="tr-title">{t("sl.title1")} <em>{t("sl.title2")}</em></h2>
      <p className="tr-sub">{t("sl.sub")}</p>
      <ul className="tr-words" aria-hidden>
        <li style={{ animationDelay: "0s" }}><GraduationCap size={13} weight="duotone" />{t("sl.words.academic")}</li>
        <li style={{ animationDelay: ".6s" }}><ImageIcon size={13} weight="duotone" />{t("sl.words.pictures")}</li>
        <li style={{ animationDelay: "1.2s" }}><TableIcon size={13} weight="duotone" />{t("sl.words.tables")}</li>
      </ul>
    </header>
  );

  if (!inPowerPoint) {
    return (
      <div className="tr sl">
        {hero}
        <div className="tl-notice info" role="status"><PresentationChart size={16} weight="fill" /><span>{t("sl.outside")}</span></div>
      </div>
    );
  }

  const templateCard = (
    <section className="tr-card sl-tpl" aria-live="polite">
      <span className="sl-tpl-ic" aria-hidden><PresentationChart size={20} weight="duotone" /></span>
      <div className="sl-tpl-text">
        <span className="sl-tpl-cap">{t("sl.tpl.label")}</span>
        {tplState === "reading" || tplState === "idle" ? (
          <span className="sl-tpl-main"><CircleNotch size={13} weight="bold" className="au-spin" /> {t("sl.tpl.reading")}</span>
        ) : tplState === "ready" && tpl ? (
          <span className="sl-tpl-main">
            {tpl.samples.size
              ? t("sl.tpl.summary", { layouts: tpl.layouts.size, samples: tpl.samples.size })
              : t("sl.tpl.summaryNoSamples", { layouts: tpl.layouts.size })}
          </span>
        ) : (
          <span className="sl-tpl-main bad">{t(tplState === "old" ? "sl.tpl.old" : "sl.tpl.error")}</span>
        )}
      </div>
      <button type="button" className="sl-icon-btn" onClick={() => void read()} disabled={tplState === "reading"} title={t("sl.tpl.refresh")} aria-label={t("sl.tpl.refresh")}>
        <ArrowClockwise size={15} weight="bold" />
      </button>
    </section>
  );

  // ── Form ───────────────────────────────────────────────────────────────────
  if (stage === "form") {
    const ready = tplState === "ready" && !!tpl && tpl.layouts.size + tpl.samples.size > 0;
    const canStart = connected && ready && form.topic.trim().length >= 2;
    const filled = AUTHOR_FIELDS.filter((k) => form[k].trim()).length;
    return (
      <div className="tr sl">
        {hero}
        {templateCard}
        {tplState === "ready" && tpl && !tpl.samples.size ? <p className="tc-hint sl-hint">{t("sl.tpl.hint")}</p> : null}

        <section className="tr-card sl-form">
          <label className="tc-label" htmlFor="sl-topic">{t("sl.form.topic")}</label>
          <textarea id="sl-topic" className="tc-input tc-topic" rows={2} maxLength={500} value={form.topic}
            placeholder={t("sl.form.topicPh")} onChange={(e) => set("topic", e.target.value)} />

          <label className="tc-label" htmlFor="sl-details">{t("sl.form.details")} <i>· {t("tpl.form.optional")}</i></label>
          <textarea id="sl-details" className="tc-input" rows={2} maxLength={3000} value={form.details}
            placeholder={t("sl.form.detailsPh")} onChange={(e) => set("details", e.target.value)} />

          <span className="tc-label">{t("sl.form.sources")} <i>· {t("tpl.form.optional")}</i></span>
          <div className="sl-sources">
            {sources.map((s, i) => (
              <span key={`${s.name}-${i}`} className="sl-file">
                <Paperclip size={12} weight="bold" />
                <span className="sl-file-name">{s.name}</span>
                <button type="button" aria-label="×" onClick={() => setSources((l) => l.filter((_, k) => k !== i))}><X size={11} weight="bold" /></button>
              </span>
            ))}
            {sources.length < MAX_SOURCES ? (
              <button type="button" className="tr-chip" onClick={() => fileInput.current?.click()}>
                <FileArrowUp size={13} weight="bold" />{t("sl.form.addSource")}
              </button>
            ) : null}
            <input ref={fileInput} type="file" hidden multiple accept="application/pdf,.docx,.pptx,.txt,.md,image/png,image/jpeg,image/webp"
              onChange={(e) => { void addSources(e.target.files); e.target.value = ""; }} />
          </div>
          <p className="tc-hint">{t("sl.form.sourcesHint")}</p>
          {sourceError ? <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{sourceError}</span></div> : null}

          <span className="tc-label">{t("sl.form.level")}</span>
          <div className="tr-seg sl-seg" role="radiogroup" aria-label={t("sl.form.level")}>
            {LEVELS.map((l) => (
              <button key={l} type="button" role="radio" aria-checked={form.level === l} className={form.level === l ? "on" : ""} onClick={() => set("level", l)}>
                {t(`sl.level.${l}` as MessageKey)}
              </button>
            ))}
          </div>

          <div className="sl-count">
            <label className="tc-label" htmlFor="sl-count">{t("sl.form.count")}</label>
            <output className="sl-count-n" htmlFor="sl-count">{form.slides}</output>
          </div>
          <input id="sl-count" className="sl-range" type="range" min={MIN_SLIDES} max={MAX_SLIDES} step={1} value={form.slides}
            style={{ ["--p" as string]: `${((form.slides - MIN_SLIDES) / (MAX_SLIDES - MIN_SLIDES)) * 100}%` }}
            onChange={(e) => set("slides", Number(e.target.value))} />

          <span className="tc-label">{t("sl.form.lang")}</span>
          <div className="tc-langs" role="radiogroup" aria-label={t("sl.form.lang")}>
            {LANGS.map((l) => (
              <button key={l} type="button" role="radio" aria-checked={form.lang === l} className={`tc-lang${form.lang === l ? " on" : ""}`} onClick={() => set("lang", l)}>
                {LANG_NAME[l]}
              </button>
            ))}
          </div>

          <button type="button" className={`sl-fold${authorOpen ? " open" : ""}`} aria-expanded={authorOpen} onClick={() => setAuthorOpen((o) => !o)}>
            <span className="tc-label">{t("sl.form.titleSlide")}</span>
            {filled ? <span className="sl-fold-n">{filled}/4</span> : null}
            <CaretDown size={14} weight="bold" />
          </button>
          {authorOpen ? (
            <div className="sl-author">
              {AUTHOR_FIELDS.map((k) => {
                const Ic = FIELD_ICON[k];
                return (
                  <div key={k} className="au-field tc-field">
                    <span className="au-field-ic" aria-hidden><Ic size={17} /></span>
                    <span className="au-field-sep" aria-hidden />
                    <input value={form[k]} maxLength={k === "institution" ? 300 : 200} placeholder={t(FIELD_LABEL[k])} aria-label={t(FIELD_LABEL[k])}
                      onChange={(e) => set(k, e.target.value)} />
                  </div>
                );
              })}
            </div>
          ) : null}

          <label className="sl-switch">
            <input type="checkbox" checked={form.images} onChange={(e) => set("images", e.target.checked)} />
            <span className="sl-switch-ui" aria-hidden />
            <span className="sl-switch-text"><b>{t("sl.form.images")}</b><small>{t("sl.form.imagesHint")}</small></span>
          </label>
          {tpl?.samples.size ? (
            <label className="sl-switch">
              <input type="checkbox" checked={form.removeSamples} onChange={(e) => set("removeSamples", e.target.checked)} />
              <span className="sl-switch-ui" aria-hidden />
              <span className="sl-switch-text"><b>{t("sl.form.removeSamples")}</b><small>{t("sl.form.removeSamplesHint")}</small></span>
            </label>
          ) : null}

          {problemBox}

          <button type="button" className="tr-go sl-go" disabled={!canStart} onClick={() => void write()}>
            <Sparkle size={18} weight="fill" />{t("sl.start")}
            <span className="sl-cost">{t("sl.cost", { units: slidesCost(form.slides, sources) })}</span>
          </button>
        </section>
        <ConnectionAlert compact />
      </div>
    );
  }

  // ── Writing ────────────────────────────────────────────────────────────────
  if (stage === "writing") {
    const share = Math.min(1, progress.slides / form.slides);
    return (
      <div className="tr sl">
        {templateCard}
        <section className="tr-card sl-writing">
          <div className="tc-progress-head">
            <span className="tc-label">{t("sl.writing")}</span>
            <span className="tc-bar" aria-hidden><i style={{ width: `${Math.max(4, share * 100)}%` }} /></span>
            <span className="sl-count-line">{t("sl.writingCount", { done: progress.slides, total: form.slides })}</span>
          </div>
          {progress.titles.length ? (
            <ol className="sl-live">
              {progress.titles.map((title, i) => <li key={i} style={{ ["--i" as string]: i }}><span className="sl-live-n">{i + 1}</span>{title}</li>)}
            </ol>
          ) : <div className="tr-skel" aria-hidden><i /><i /><i /></div>}
          <p className="tc-hint">{t("sl.writingHint")}</p>
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}><Stop size={18} weight="fill" />{t("sl.stop")}</button>
        </section>
      </div>
    );
  }

  // ── Review ─────────────────────────────────────────────────────────────────
  if ((stage === "review" || stage === "building") && deck) {
    const building = stage === "building";
    const loadingPics = Object.values(pics).some((p) => p.status === "loading");
    return (
      <div className="tr sl">
        <section className="tr-card sl-review-head">
          <span className="tc-label">{t("sl.review.label")}</span>
          <h3 className="tc-plan-title">{deck.title}</h3>
          <p className="tc-hint">{t("sl.review.hint")}</p>
        </section>

        <ol className="sl-slides">
          {deck.slides.map((s, i) => {
            const sum = summary(s, deckTpl);
            const RoleIc = ROLE_ICON[s.role];
            const imageFills = s.fills.filter((f) => f.image);
            return (
              <li key={i} className={`sl-slide role-${s.role}`} style={{ ["--i" as string]: Math.min(i, 12) }}>
                <div className="sl-slide-top">
                  <span className="sl-num">{i + 1}</span>
                  <span className="sl-role">{RoleIc ? <RoleIc size={11} weight="bold" /> : null}{t(`sl.role.${s.role}` as MessageKey)}</span>
                </div>
                {sum.title ? <h4 className="sl-slide-title">{sum.title}</h4> : null}
                {sum.lines.length ? (
                  <ul className="sl-lines">
                    {sum.lines.slice(0, 5).map((l, k) => <li key={k} className={l.startsWith("   ") ? "sub" : ""}>{l.trim()}</li>)}
                    {sum.lines.length > 5 ? <li className="more">+{sum.lines.length - 5}</li> : null}
                  </ul>
                ) : null}
                {sum.table ? (
                  <div className="sl-table" role="table">
                    {[sum.table.header, ...sum.table.rows.slice(0, 3)].map((row, r) => (
                      <div key={r} role="row" className={r === 0 ? "head" : ""} style={{ gridTemplateColumns: `repeat(${row.length}, minmax(0, 1fr))` }}>
                        {row.map((c, k) => <span key={k} role="cell">{c}</span>)}
                      </div>
                    ))}
                  </div>
                ) : null}
                {imageFills.map((f) => {
                  const key = pictureKey(i, f.slot);
                  const p = pics[key];
                  const slot = slotOf(deckTpl, s.use, f.slot);
                  const ratio = slot && slot.w > 0 && slot.h > 0 ? `${slot.w} / ${slot.h}` : "16 / 9";
                  return (
                    <figure key={f.slot} className={`sl-pic ${p?.status ?? "loading"}`}>
                      <div className="sl-pic-frame" style={{ aspectRatio: ratio }}>
                        {p?.status === "ready" && p.data ? <img src={p.data.preview} alt={f.image ?? ""} />
                          : p?.status === "off" ? <span className="sl-pic-empty"><ImageBroken size={20} />{t("sl.pic.off")}</span>
                          : p?.status === "none" ? <span className="sl-pic-empty"><ImageBroken size={20} />{t("sl.pic.none")}</span>
                          : <span className="sl-pic-empty"><CircleNotch size={18} weight="bold" className="au-spin" />{t("sl.pic.loading")}</span>}
                      </div>
                      <figcaption>
                        <span className="sl-pic-q">{f.image}</span>
                        {!building ? (
                          <span className="sl-pic-acts">
                            {p && p.candidates.length > 1 && p.status !== "off" ? (
                              <button type="button" className="sl-icon-btn" title={t("sl.pic.next")} aria-label={t("sl.pic.next")} onClick={() => nextPicture(key, slot)}><ArrowsClockwise size={13} weight="bold" /></button>
                            ) : null}
                            <button type="button" className="sl-icon-btn" title={t("sl.pic.own")} aria-label={t("sl.pic.own")} onClick={() => pickOwn(key, slot)}><FileArrowUp size={13} weight="bold" /></button>
                            <button type="button" className="sl-icon-btn" title={t(p?.status === "off" ? "sl.pic.restore" : "sl.pic.remove")} aria-label={t(p?.status === "off" ? "sl.pic.restore" : "sl.pic.remove")} onClick={() => togglePicture(key)}>
                              {p?.status === "off" ? <ArrowCounterClockwise size={13} weight="bold" /> : <X size={13} weight="bold" />}
                            </button>
                          </span>
                        ) : null}
                      </figcaption>
                    </figure>
                  );
                })}
                {s.notes ? (
                  <div className="sl-notes">
                    <button type="button" className="sl-notes-btn" aria-expanded={openNotes === i} onClick={() => setOpenNotes((o) => (o === i ? null : i))}>
                      <ChalkboardTeacher size={13} weight="bold" />{t("sl.notes")}<CaretDown size={11} weight="bold" />
                    </button>
                    {openNotes === i ? (
                      <div className="sl-notes-body">
                        <p>{s.notes}</p>
                        <button type="button" className="tr-chip" onClick={() => void copy(`n${i}`, s.notes)}>
                          {copied === `n${i}` ? <CheckCircle size={13} weight="fill" /> : <Copy size={13} weight="bold" />}{t(copied === `n${i}` ? "sl.copied" : "sl.copy")}
                        </button>
                      </div>
                    ) : null}
                  </div>
                ) : null}
              </li>
            );
          })}
        </ol>
        <input ref={ownPicInput} type="file" hidden accept="image/png,image/jpeg,image/webp" onChange={(e) => { void ownPicked(e.target.files); e.target.value = ""; }} />

        <section className="tr-card sl-dock">
          {problemBox}
          {building ? (
            <>
              <div className="tc-progress-head">
                <span className="tc-label">{built.done ? t("sl.building", { done: built.done, total: built.total }) : t("sl.preparing")}</span>
                <span className="tc-bar" aria-hidden><i style={{ width: `${Math.max(4, (built.done / Math.max(1, built.total)) * 100)}%` }} /></span>
              </div>
              <p className="tc-hint">{t("sl.buildingHint")}</p>
              <button type="button" className="tr-chip tc-cancel" onClick={() => { stopBuild.current = true; }}><Stop size={13} weight="fill" />{t("sl.stop")}</button>
            </>
          ) : (
            <>
              <button type="button" className="tr-go" disabled={loadingPics} onClick={() => void build()}>
                <PresentationChart size={18} weight="fill" />{t("sl.build")}
                {loadingPics ? <CircleNotch size={14} weight="bold" className="au-spin sl-go-spin" /> : null}
              </button>
              <div className="tc-row">
                <button type="button" className="tr-chip" onClick={() => void write()} disabled={!connected}><ArrowsClockwise size={13} weight="bold" />{t("sl.again")}</button>
                <button type="button" className="tr-chip" onClick={() => setStage("form")}><PencilSimple size={13} weight="bold" />{t("sl.edit")}</button>
              </div>
            </>
          )}
        </section>
      </div>
    );
  }

  // ── Done ───────────────────────────────────────────────────────────────────
  const failed = result?.failed.length ?? 0;
  return (
    <div className="tr sl">
      <section className="tr-card sl-done">
        <span className="sl-done-ic" aria-hidden><CheckCircle size={30} weight="fill" /></span>
        <h3 className="sl-done-title">{t("sl.done", { count: result?.created.length ?? 0 })}</h3>
        {deck ? <p className="tc-hint sl-done-deck">{deck.title}</p> : null}
        {stoppedBuild ? <div className="tl-notice warn" role="status"><WarningCircle size={16} weight="fill" /><span>{t("sl.stopped")}</span></div> : null}
        {result?.removed ? <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{t("sl.doneRemoved", { count: result.removed })}</span></div> : null}
        {failed ? <div className="tl-notice warn" role="status"><WarningCircle size={16} weight="fill" /><span>{t("sl.doneFailed", { count: failed })}</span></div> : null}
        {snapshotMissing ? <div className="tl-notice warn" role="status"><WarningCircle size={16} weight="fill" /><span>{t("sl.noSnapshot")}</span></div> : null}
        {restore === "done" ? <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{t("sl.restored")}</span></div> : null}
        {restore === "failed" ? <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{t("sl.restoreFailed")}</span></div> : null}
        <div className="wr-integrity"><ShieldCheck size={16} weight="fill" /><span>{t("sl.verify")}</span></div>

        {credits.length ? (
          <div className="sl-credits">
            <span className="tc-label">{t("sl.credits")}</span>
            <ol>{credits.map((c) => <li key={c}>{c}</li>)}</ol>
            <p className="tc-hint">{t("sl.creditsHint")}</p>
            <button type="button" className="tr-chip" onClick={() => void copy("credits", credits.join("\n"))}>
              {copied === "credits" ? <CheckCircle size={13} weight="fill" /> : <Copy size={13} weight="bold" />}{t(copied === "credits" ? "sl.copied" : "sl.copy")}
            </button>
          </div>
        ) : null}
        {allNotes ? (
          <button type="button" className="btn tc-wide" onClick={() => void copy("notes", allNotes)}>
            {copied === "notes" ? <CheckCircle size={16} weight="fill" /> : <ChalkboardTeacher size={16} weight="bold" />}
            {copied === "notes" ? t("sl.copied") : t("sl.allNotes")}
          </button>
        ) : null}

        <button type="button" className="tr-go" onClick={restart}><FilePlus size={18} weight="fill" />{t("sl.new")}</button>
        {snapshot.current && restore !== "done" ? (
          <button type="button" className="tr-chip tc-cancel" disabled={restore === "busy"} onClick={() => void undo()}>
            {restore === "busy" ? <CircleNotch size={13} weight="bold" className="au-spin" /> : <ArrowCounterClockwise size={13} weight="bold" />}
            {t(restore === "busy" ? "sl.restoring" : "sl.restore")}
          </button>
        ) : null}
      </section>
    </div>
  );
}
