// «Qöllab-quvvatlaş»: the donation page, opened from the heart in the header. As in QalamAI: the
// team's story and this month's goal on top, then three soft steps — pick a sum, transfer it to the
// team's card and send the receipt, a warm thank-you with confetti — the supporters' wall running
// along the bottom, and the donor's own gifts with the team's thank-you notes. The team checks each
// receipt in the admin panel (Donatlar).

import { useCallback, useEffect, useId, useMemo, useRef, useState, type CSSProperties, type ReactNode } from "react";
import {
  ArrowLeft, ArrowRight, Check, CheckCircle, Copy, Cpu, FileText, GraduationCap, Hourglass, ShieldCheck,
  SignIn, Sparkle, UploadSimple, XCircle,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { DonateHeart } from "../../components/DonateHeart";
import { ApiError } from "../../services/api/client";
import { fileToBase64, formatCard, formatSom, type PayCard } from "../../services/billing/billingApi";
import { getDonateInfo, getMyDonations, sendDonation, type DonateInfo, type Donation, type WallItem } from "../../services/billing/donateApi";

/** 3D pictures for the ready sums (public/assets/donate). */
const ICONS = ["tea", "croissant", "lunch", "server", "gem"];
const icon = (name: string) => `${import.meta.env.BASE_URL}assets/donate/${name}.png`;
const FALLBACK_PRESETS = [5_000, 15_000, 30_000, 50_000, 100_000];
const METHOD_LABEL: Record<PayCard["id"], string> = { humo: "HUMO", uzcard: "UZCARD", visa: "VISA" };

type Step = "pick" | "pay" | "thanks";

/** Qalam's nib hugging a lime heart: hopeful eyes while you choose, a big smile once you've helped. */
function HeartNib({ happy = false, size = 104 }: { happy?: boolean; size?: number }) {
  const uid = useId().replace(/[^a-zA-Z0-9_-]/g, "");
  return (
    <svg className={`dn-nib${happy ? " happy" : ""}`} width={size} height={size * 1.22} viewBox="-30 -20 260 318" aria-hidden="true">
      <defs>
        <linearGradient id={`dnb-${uid}`} x1="0" y1="0" x2="1" y2="1">
          <stop offset="0" stopColor="#3a3c42" />
          <stop offset=".5" stopColor="#141518" />
          <stop offset="1" stopColor="#050506" />
        </linearGradient>
        <radialGradient id={`dnh-${uid}`} cx=".35" cy=".3" r=".8">
          <stop offset="0" stopColor="#f1ffb0" />
          <stop offset=".45" stopColor="#c6f432" />
          <stop offset="1" stopColor="#7fbf0c" />
        </radialGradient>
      </defs>
      <ellipse className="dn-nib-shadow" cx="100" cy="292" rx="62" ry="7" fill="#0b0b0d" opacity=".12" />
      <g className="dn-nib-body">
        <path d="M30 12C80 2 140 0 170 6c16 4 20 16 19 34l3 110c0 50-32 100-64 128-8 6-22 6-30 0C66 250 30 210 12 160 2 120 0 70 4 40 7 22 16 15 30 12z" fill={`url(#dnb-${uid})`} />
        <path d="M38 24c30-6 70-8 96-5" stroke="#fff" strokeOpacity=".16" strokeWidth="6" strokeLinecap="round" fill="none" />
        {happy ? (
          <g fill="none" stroke="#fff" strokeWidth="9" strokeLinecap="round">
            <path d="M44 118q18-20 36 0" />
            <path d="M116 112q18-20 36 0" />
          </g>
        ) : (
          <g className="dn-nib-eyes">
            <ellipse cx="62" cy="112" rx="17" ry="20" fill="#fff" />
            <ellipse cx="134" cy="106" rx="17" ry="20" fill="#fff" />
            <circle cx="65" cy="117" r="10" fill="#0b0b0d" />
            <circle cx="137" cy="111" r="10" fill="#0b0b0d" />
            <circle cx="69" cy="111" r="4" fill="#fff" />
            <circle cx="141" cy="105" r="4" fill="#fff" />
            <path d="M44 86q14-8 30-4M118 78q16-6 30 0" stroke="#fff" strokeOpacity=".75" strokeWidth="5" strokeLinecap="round" fill="none" />
          </g>
        )}
        <ellipse cx="40" cy="146" rx="13" ry="8" fill="#ff8fb1" opacity=".55" />
        <ellipse cx="160" cy="140" rx="13" ry="8" fill="#ff8fb1" opacity=".55" />
        {happy
          ? <path d="M84 142q16 18 32 0" fill="#fff" stroke="#fff" strokeWidth="4" strokeLinejoin="round" />
          : <path d="M88 146q12 8 24 0" fill="none" stroke="#fff" strokeWidth="5" strokeLinecap="round" />}
      </g>
      <g className="dn-nib-heart">
        <path
          d="M100 268c-3 0-5-1-7-3-34-29-60-52-60-82 0-21 16-37 36-37 13 0 24 7 31 17 7-10 18-17 31-17 20 0 36 16 36 37 0 30-26 53-60 82-2 2-4 3-7 3z"
          fill={`url(#dnh-${uid})`} stroke="#0b0b0d" strokeWidth="4"
        />
        <path d="M54 172c2-8 8-14 16-15" stroke="#fff" strokeOpacity=".85" strokeWidth="6" strokeLinecap="round" fill="none" />
        <ellipse cx="36" cy="200" rx="13" ry="16" fill="#0b0b0d" />
        <ellipse cx="164" cy="200" rx="13" ry="16" fill="#0b0b0d" />
      </g>
    </svg>
  );
}

function useCopy() {
  const [copied, setCopied] = useState<string | null>(null);
  const timer = useRef(0);
  useEffect(() => () => window.clearTimeout(timer.current), []);
  const copy = async (key: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      return; // clipboard unavailable in this host
    }
    setCopied(key);
    window.clearTimeout(timer.current);
    timer.current = window.setTimeout(() => setCopied(null), 1800);
  };
  return { copied, copy };
}

/** A number that counts up to its value once it is known. */
function CountUp({ value }: { value: number }) {
  const [shown, setShown] = useState(0);
  useEffect(() => {
    if (typeof requestAnimationFrame === "undefined" || window.matchMedia?.("(prefers-reduced-motion: reduce)").matches) {
      setShown(value);
      return;
    }
    let raf = 0;
    const start = performance.now();
    const tick = (now: number) => {
      const p = Math.min(1, (now - start) / 1100);
      setShown(Math.round(value * (1 - Math.pow(1 - p, 3))));
      if (p < 1) raf = requestAnimationFrame(tick);
    };
    raf = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(raf);
  }, [value]);
  return <>{formatSom(shown)}</>;
}

/** This month's goal: an animated bar with what came in and how many people helped. */
function Goal({ goal }: { goal: DonateInfo["goal"] | undefined }) {
  const { t } = useI18n();
  const [grown, setGrown] = useState(false);
  useEffect(() => {
    if (!goal || typeof requestAnimationFrame === "undefined") return;
    const id = requestAnimationFrame(() => setGrown(true));
    return () => cancelAnimationFrame(id);
  }, [goal]);
  if (!goal) return <div className="dn-goal sk" aria-hidden />;
  const pct = Math.min(100, (goal.raised / Math.max(1, goal.amount)) * 100);
  const left = Math.max(0, goal.amount - goal.raised);
  return (
    <div className="dn-goal">
      <div className="dn-goal-top">
        <span>{t("dn.goal")}</span>
        <b>{Math.round(pct)}%</b>
      </div>
      <div className="dn-goal-bar" role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={Math.round(pct)}>
        <span style={{ width: `${grown ? Math.max(pct, pct > 0 ? 3 : 0) : 0}%` }} />
      </div>
      <div className="dn-goal-foot">
        <span><b><CountUp value={goal.raised} /></b> / {formatSom(goal.amount)} {t("dn.som")}</span>
        <span>{t("dn.helped", { n: formatSom(goal.supporters) })}</span>
      </div>
      <p className="dn-goal-left">{left > 0 ? t("dn.goalLeft", { left: formatSom(left) }) : t("dn.goalDone")}</p>
    </div>
  );
}

function useTimeAgo() {
  const { t, locale } = useI18n();
  return (iso: string) => {
    const s = Math.max(0, Math.round((Date.now() - Date.parse(iso)) / 1000));
    if (s < 60) return t("dn.ago.now");
    if (s < 3600) return t("dn.ago.m", { n: Math.round(s / 60) });
    if (s < 86400) return t("dn.ago.h", { n: Math.round(s / 3600) });
    if (s < 30 * 86400) return t("dn.ago.d", { n: Math.round(s / 86400) });
    return new Date(iso).toLocaleDateString(locale);
  };
}

/** The supporters' wall: a slow, endless ribbon of names and kind words. */
function Wall({ wall, total }: { wall: WallItem[] | undefined; total: number }) {
  const { t } = useI18n();
  const timeAgo = useTimeAgo();
  const chips = (wall ?? []).map((w, i) => {
    const name = w.name || t("dn.anon");
    return (
      <span className="dn-wall-chip" key={w.id} style={{ "--hue": `${(i * 47) % 360}` } as CSSProperties}>
        <span className="dn-wall-ava">{name.trim().charAt(0).toUpperCase()}</span>
        <span className="dn-wall-text">
          <b>{name}</b>
          <small>{formatSom(w.amount)} {t("dn.som")} · {timeAgo(w.at)}</small>
        </span>
        {w.message ? <q>{w.message}</q> : null}
      </span>
    );
  });
  const loop = chips.length > 1;
  return (
    <section className="dn-wall-wrap">
      <header className="dn-wall-head">
        <DonateHeart size={14} /> {t("dn.wall")}
        {total > 0 ? <em>{formatSom(total)}</em> : null}
      </header>
      {!wall ? <div className="dn-wall-sk" aria-hidden /> : !wall.length ? <p className="dn-wall-empty">{t("dn.wallEmpty")}</p> : (
        <div className={`dn-wall${loop ? " loop" : ""}`} style={{ "--dn-wall-s": `${Math.max(22, chips.length * 6)}s` } as CSSProperties}>
          <div className="dn-wall-track">
            {chips}
            {loop ? <span aria-hidden className="dn-wall-dup">{chips}</span> : null}
          </div>
        </div>
      )}
    </section>
  );
}

function Dropzone({ file, onFile, maxMb }: { file: File | null; onFile: (f: File) => void; maxMb: number }) {
  const { t } = useI18n();
  const input = useRef<HTMLInputElement>(null);
  const [drag, setDrag] = useState(false);
  const preview = useMemo(() => (file && file.type.startsWith("image/") && file.type !== "image/heic" ? URL.createObjectURL(file) : null), [file]);
  useEffect(() => () => { if (preview) URL.revokeObjectURL(preview); }, [preview]);
  return (
    <div
      className={`dn-drop${drag ? " drag" : ""}${file ? " has" : ""}`}
      role="button"
      tabIndex={0}
      onClick={() => input.current?.click()}
      onKeyDown={(e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.current?.click(); } }}
      onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
      onDragLeave={() => setDrag(false)}
      onDrop={(e) => {
        e.preventDefault();
        setDrag(false);
        const f = e.dataTransfer.files[0];
        if (f) onFile(f);
      }}
    >
      <input ref={input} type="file" accept="image/*,application/pdf" hidden
        onChange={(e) => { const f = e.target.files?.[0]; if (f) onFile(f); e.target.value = ""; }} />
      {file ? (
        <>
          <span className="dn-drop-thumb">{preview ? <img src={preview} alt="" /> : <FileText size={22} weight="duotone" />}</span>
          <span className="dn-drop-text"><b>{file.name}</b><small>{t("dn.change")}</small></span>
          <span className="dn-drop-ok"><Check size={14} weight="bold" /></span>
        </>
      ) : (
        <>
          <span className="dn-drop-ic"><UploadSimple size={19} weight="bold" /></span>
          <span className="dn-drop-text"><b>{t("dn.drop")}</b><small>{t("dn.dropSub", { mb: maxMb })}</small></span>
        </>
      )}
    </div>
  );
}

/** Hearts and lime confetti raining down on the thank-you screen. */
function Confetti() {
  const bits = useMemo(() => Array.from({ length: 30 }, (_, i) => ({
    left: Math.random() * 100,
    delay: Math.random() * 0.9,
    dur: 2.2 + Math.random() * 1.6,
    rot: Math.random() * 360,
    kind: i % 4 === 0 ? "heart" : i % 3 === 0 ? "dot" : "bar",
    color: ["#c6f432", "#0b0b0d", "#9be01a", "#ff8fb1", "#e4ff7a"][i % 5],
  })), []);
  return (
    <div className="dn-confetti" aria-hidden="true">
      {bits.map((b, i) => (
        <i key={i} className={b.kind} style={{
          left: `${b.left}%`, animationDelay: `${b.delay}s`, animationDuration: `${b.dur}s`, "--r": `${b.rot}deg`, "--c": b.color,
        } as CSSProperties} />
      ))}
    </div>
  );
}

/** The team's card, drawn as a real one: tap the number to copy it. */
function BankCard({ card, copied, onCopy }: { card: PayCard; copied: boolean; onCopy: () => void }) {
  const { t } = useI18n();
  return (
    <div className={`dn-card m-${card.id}`}>
      <span className="dn-card-glow" aria-hidden />
      <span className="dn-card-shine" aria-hidden />
      <div className="dn-card-top">
        <span className="dn-card-chip" aria-hidden />
        <svg className="dn-card-wave" width="20" height="20" viewBox="0 0 24 24" aria-hidden>
          <path d="M8.5 7.5a6 6 0 0 1 0 9M12 5a9.5 9.5 0 0 1 0 14M15.5 2.5a13 13 0 0 1 0 19" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
        </svg>
        <span className="dn-card-brand">{METHOD_LABEL[card.id]}</span>
      </div>
      <button type="button" className="dn-card-number" onClick={onCopy} title={t("dn.copy")}>
        <span>{formatCard(card.number)}</span>
        <span className="dn-card-copy">{copied ? <Check size={14} weight="bold" /> : <Copy size={14} weight="bold" />}</span>
      </button>
      <div className="dn-card-foot">
        <span><small>{t("dn.holder")}</small>{card.holder || "—"}</span>
        <span className="dn-card-logo" aria-hidden><DonateHeart size={22} /></span>
      </div>
    </div>
  );
}

function StepDots({ step }: { step: Step }) {
  const i = step === "pick" ? 0 : step === "pay" ? 1 : 2;
  return (
    <div className="dn-steps" aria-hidden>
      {[0, 1, 2].map((n) => <i key={n} className={n < i ? "done" : n === i ? "on" : undefined} />)}
    </div>
  );
}

function MyGifts({ items }: { items: Donation[] }) {
  const { t, locale } = useI18n();
  if (!items.length) return null;
  return (
    <section className="dn-mine">
      <h3 className="dn-mine-h"><Sparkle size={14} weight="fill" /> {t("dn.mine")}</h3>
      <ul>
        {items.map((d) => (
          <li key={d.id} className={`dn-mine-item ${d.status}`}>
            <span className="dn-mine-ic">
              {d.status === "approved" ? <CheckCircle size={17} weight="fill" /> : d.status === "rejected" ? <XCircle size={17} weight="fill" /> : <Hourglass size={17} weight="fill" />}
            </span>
            <span className="dn-mine-txt">
              <b>{formatSom(d.amount)} {t("dn.som")}</b>
              <small>
                {new Date(d.createdAt).toLocaleDateString(locale)} · {t(`dn.st.${d.status}` as MessageKey)}
                {d.status === "rejected" && d.reason ? ` — ${d.reason}` : ""}
              </small>
              {d.reply ? (
                <span className="dn-mine-reply">
                  <em><DonateHeart size={12} /> {t("dn.reply")}</em>
                  {d.reply}
                </span>
              ) : null}
            </span>
          </li>
        ))}
      </ul>
    </section>
  );
}

export function DonateView({ onOpenAccount }: { onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { user } = useAuth();
  const [info, setInfo] = useState<DonateInfo | null>(null);
  const [loadFailed, setLoadFailed] = useState(false);
  const [mine, setMine] = useState<Donation[]>([]);
  const [step, setStep] = useState<Step>("pick");
  const [amount, setAmount] = useState(30_000);
  const [custom, setCustom] = useState("");
  const [name, setName] = useState(() => (user?.name ?? "").slice(0, 40));
  const [message, setMessage] = useState("");
  const [isPublic, setPublic] = useState(true);
  const [method, setMethod] = useState<PayCard["id"] | null>(null);
  const [file, setFile] = useState<File | null>(null);
  const [sending, setSending] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const { copied, copy } = useCopy();
  const top = useRef<HTMLDivElement>(null);

  const load = useCallback(() => {
    setLoadFailed(false);
    getDonateInfo(locale).then((r) => {
      setInfo(r);
      setMethod((m) => m ?? r.methods[0]?.id ?? null);
    }, () => setLoadFailed(true));
  }, [locale]);
  useEffect(load, [load]);

  const loadMine = useCallback(() => {
    if (!user) return setMine([]);
    getMyDonations(locale).then(setMine, () => {});
  }, [user, locale]);
  useEffect(loadMine, [loadMine]);
  useEffect(() => { if (user?.name) setName((n) => n || user.name!.slice(0, 40)); }, [user?.name]);

  const presets = info?.presets ?? FALLBACK_PRESETS;
  const min = info?.min ?? 1_000;
  const max = info?.max ?? 50_000_000;
  const customSum = Number(custom.replace(/\D/g, "")) || 0;
  const sum = custom ? customSum : amount;
  const sumOk = sum >= min && sum <= max;
  const card = info?.methods.find((m) => m.id === method) ?? info?.methods[0] ?? null;

  const go = (next: Step) => {
    setError(null);
    setStep(next);
    top.current?.scrollIntoView?.({ behavior: "smooth", block: "start" });
  };

  const toPay = () => {
    if (!sumOk) return setError(t("dn.minErr", { min: formatSom(min), max: formatSom(max) }));
    go("pay");
  };

  const pickFile = (f: File) => {
    setError(null);
    if (info && f.size > info.receiptMaxMb * 1024 * 1024) return setError(t("dn.tooBig", { mb: info.receiptMaxMb }));
    setFile(f);
  };

  const send = async () => {
    if (!card) return;
    if (!file) return setError(t("dn.needReceipt"));
    setSending(true);
    setError(null);
    try {
      await sendDonation({ amount: sum, method: card.id, name, message, isPublic, receipt: await fileToBase64(file) }, locale);
      setFile(null);
      go("thanks");
      loadMine();
      load();
    } catch (err) {
      setError(err instanceof ApiError && err.serverMessage ? err.serverMessage : t("dn.sendErr"));
    } finally {
      setSending(false);
    }
  };

  let body: ReactNode;
  if (loadFailed && !info) {
    body = (
      <div className="dn-state">
        <p>{t("dn.loadErr")}</p>
        <button type="button" className="dn-ghost" onClick={load}>{t("dn.retry")}</button>
      </div>
    );
  } else if (info && !info.enabled) {
    body = <div className="dn-state"><p>{t("dn.off")}</p></div>;
  } else if (step === "pick") {
    body = (
      <div className="dn-step" key="pick">
        <StepDots step={step} />
        <h3 className="dn-h">{t("dn.pick")}</h3>
        <div className="dn-amounts" role="radiogroup" aria-label={t("dn.pick")}>
          {presets.map((v, i) => (
            <button key={v} type="button" role="radio" aria-checked={!custom && amount === v}
              className={`dn-amount${!custom && amount === v ? " on" : ""}${i === 2 ? " loved" : ""}`}
              style={{ animationDelay: `${0.04 * i}s` }}
              onClick={() => { setAmount(v); setCustom(""); setError(null); }}>
              {i === 2 ? <span className="dn-amount-tag">{t("dn.loved")}</span> : null}
              {ICONS[i]
                ? <img className="dn-amount-ic" src={icon(ICONS[i]!)} alt="" width={40} height={40} loading="lazy" decoding="async" draggable={false} />
                : <span className="dn-amount-ic emoji" aria-hidden>💚</span>}
              <b>{formatSom(v)} <small>{t("dn.som")}</small></b>
              <span className="dn-amount-what">{i < 5 ? t(`dn.preset.${i}` as MessageKey) : ""}</span>
            </button>
          ))}
          <label className={`dn-amount custom${custom ? " on" : ""}`} style={{ animationDelay: "0.2s" }}>
            <img className="dn-amount-ic" src={icon("wallet")} alt="" width={40} height={40} loading="lazy" decoding="async" draggable={false} />
            <span className="dn-custom-row">
              <input inputMode="numeric" placeholder={t("dn.custom")} value={custom} aria-label={t("dn.custom")}
                onChange={(e) => {
                  const d = e.target.value.replace(/\D/g, "").slice(0, 8);
                  setCustom(d ? formatSom(Number(d)) : "");
                  setError(null);
                }} />
              <small>{t("dn.som")}</small>
            </span>
            <span className="dn-amount-what">{t("dn.customHint", { min: formatSom(min) })}</span>
          </label>
        </div>

        <div className="dn-fields">
          <label className="dn-field">
            <span>{t("dn.name")}</span>
            <input value={name} maxLength={40} onChange={(e) => setName(e.target.value)} placeholder={t("dn.namePh")} />
          </label>
          <label className="dn-field">
            <span>{t("dn.message")}</span>
            <input value={message} maxLength={200} onChange={(e) => setMessage(e.target.value)} placeholder={t("dn.messagePh")} />
          </label>
        </div>
        <label className="dn-switch">
          <input type="checkbox" checked={isPublic} onChange={(e) => setPublic(e.target.checked)} />
          <span className="dn-switch-ui" aria-hidden />
          {t("dn.public")}
        </label>

        {error ? <p className="dn-error" role="alert">{error}</p> : null}
        <button type="button" className="dn-cta" onClick={toPay} disabled={!info}>
          <DonateHeart size={18} />
          <span>{sumOk ? t("dn.next", { sum: formatSom(sum) }) : t("dn.nextEmpty")}</span>
          <ArrowRight size={17} weight="bold" />
        </button>
        <p className="dn-safe"><ShieldCheck size={14} weight="duotone" /> {t("dn.safe")}</p>
      </div>
    );
  } else if (step === "pay" && info) {
    body = (
      <div className="dn-step" key="pay">
        <StepDots step={step} />
        <button type="button" className="dn-back" onClick={() => go("pick")}>
          <ArrowLeft size={14} weight="bold" /> {t("dn.back")}
        </button>
        <h3 className="dn-h">{t("dn.payTitle", { sum: formatSom(sum) })}</h3>
        <p className="dn-sub">{t("dn.payHint")}</p>

        {!user ? (
          <div className="dn-signin">
            <span>{t("dn.signIn")}</span>
            <button type="button" className="dn-ghost dark" onClick={onOpenAccount}>
              <SignIn size={15} weight="bold" /> {t("dn.signInBtn")}
            </button>
          </div>
        ) : null}

        {info.methods.length > 1 ? (
          <div className="dn-methods" role="tablist">
            {info.methods.map((m) => (
              <button key={m.id} type="button" role="tab" aria-selected={m.id === card?.id} className={m.id === card?.id ? "on" : undefined}
                onClick={() => setMethod(m.id)}>
                {METHOD_LABEL[m.id]}
              </button>
            ))}
          </div>
        ) : null}

        {card
          ? <BankCard key={card.id} card={card} copied={copied === "num"} onCopy={() => copy("num", card.number)} />
          : <p className="dn-state small">{t("dn.noCards")}</p>}

        <div className="dn-sum">
          <span><small>{t("dn.sumLabel")}</small><b>{formatSom(sum)} {t("dn.som")}</b></span>
          <button type="button" onClick={() => copy("sum", String(sum))}>
            {copied === "sum" ? <Check size={14} weight="bold" /> : <Copy size={14} weight="bold" />}
            {copied === "sum" ? t("dn.copied") : t("dn.copy")}
          </button>
        </div>

        {user ? <Dropzone file={file} onFile={pickFile} maxMb={info.receiptMaxMb} /> : null}

        {error ? <p className="dn-error" role="alert">{error}</p> : null}
        {user ? (
          <button type="button" className="dn-cta" onClick={send} disabled={sending || !card}>
            {sending ? <span className="dn-spin" aria-hidden /> : <DonateHeart size={18} />}
            <span>{sending ? t("dn.sending") : t("dn.send")}</span>
          </button>
        ) : null}
        <p className="dn-safe"><ShieldCheck size={14} weight="duotone" /> {t("dn.checked")}</p>
      </div>
    );
  } else {
    const who = name.trim();
    body = (
      <div className="dn-step dn-thanks" key="thanks">
        <Confetti />
        <StepDots step="thanks" />
        <div className="dn-thanks-badge"><DonateHeart size={32} /></div>
        <h3 className="dn-h big">{who ? t("dn.thanksTitle", { name: who }) : t("dn.thanksTitleAnon")}</h3>
        <p className="dn-sub center">{isPublic ? t("dn.thanksText") : t("dn.thanksTextPrivate")}</p>
        <div className="dn-thanks-card">
          <span>{formatSom(sum)} {t("dn.som")}</span>
          <small><Hourglass size={12} weight="fill" /> {t("dn.thanksPending")}</small>
        </div>
        <button type="button" className="dn-cta" onClick={() => { setCustom(""); setMessage(""); go("pick"); }}>
          <span>{t("dn.done")}</span>
        </button>
      </div>
    );
  }

  return (
    <div className="dn" ref={top}>
      <section className={`dn-hero${step === "thanks" ? " happy" : ""}`}>
        <span className="dn-hero-glow" aria-hidden />
        <span className="dn-hero-grain" aria-hidden />
        <div className="dn-mascot">
          <HeartNib happy={step === "thanks"} />
          <span className="dn-rise r1" aria-hidden><DonateHeart size={15} /></span>
          <span className="dn-rise r2" aria-hidden><DonateHeart size={11} /></span>
          <span className="dn-rise r3" aria-hidden><DonateHeart size={19} /></span>
          <span className="dn-rise r4" aria-hidden><DonateHeart size={13} /></span>
        </div>
        <span className="dn-kicker">{t("dn.kicker")}</span>
        <h2 className="dn-title">{t("dn.title")}</h2>
        <p className="dn-text">{t("dn.story")}</p>
        <Goal goal={info?.goal} />
        <ul className="dn-for">
          <li><Cpu size={14} weight="duotone" /> {t("dn.for.0")}</li>
          <li><Sparkle size={14} weight="duotone" /> {t("dn.for.1")}</li>
          <li><GraduationCap size={14} weight="duotone" /> {t("dn.for.2")}</li>
        </ul>
      </section>

      <section className={`dn-panel step-${step}`}>{body}</section>

      <Wall wall={info?.wall} total={info?.supporters ?? 0} />
      <MyGifts items={mine} />
    </div>
  );
}
