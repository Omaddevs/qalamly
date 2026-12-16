// Donatlar: gifts sent with «Qoʻllab-quvvatlash» in the add-in (as in QalamAI). Each comes with a
// receipt: the team checks that the money arrived, then approves it — with the sum that really
// arrived — or rejects it with a reason. An approved gift counts toward this month's goal, shows on
// the supporters' wall when the donor allowed it (it can be hidden here), and may get a thank-you
// note the donor sees in the add-in (and in Telegram when linked). Here too: donations on/off and
// the month's goal.

import { useEffect, useState } from "react";
import {
  CalendarBlank, CalendarDots, CheckCircle, Eye, EyeSlash, FilePdf, Heart, Hourglass, PaperPlaneTilt, Receipt,
  Sun, TelegramLogo, XCircle,
} from "@phosphor-icons/react";
import { admin, type DonationList, type DonationSettings, type DonationStatus, type ListedDonation } from "./api";
import { DayBars } from "./charts";
import { ago, dateTime, displayName, fmt } from "./format";
import { openUser } from "./nav";
import { Avatar, Card, Delta, Empty, ErrorBox, Kpi, PageHead, Pager, RefreshButton, Segmented, Skeleton, useLoad, useToast } from "./ui";

const STATUS_LABEL: Record<DonationStatus, string> = { pending: "Kutilmoqda", approved: "Tasdiqlangan", rejected: "Rad etilgan" };
const REASONS = ["Pul tushmagan", "Chek oʻqilmaydi", "Summa mos emas", "Bu chek boshqa joyda ishlatilgan"];
const digits = (v: string) => Number(v.replace(/\D/g, "")) || 0;

/** Ready thank-you notes: a click fills the box (name and sum filled in), then it can be edited. */
const THANKS: { label: string; text: (name: string, sum: string) => string }[] = [
  {
    label: "Samimiy rahmat",
    text: (n, s) => `Hurmatli ${n}! ${s} soʻm yordamingiz uchun chin dildan rahmat. Sizning qoʻllab-quvvatlashingiz Qalamly'ni har kuni yanada yaxshiroq qilishimizga kuch beradi. Biz buni hech qachon unutmaymiz! 💚\n\nHurmat bilan, Qalamly jamoasi`,
  },
  {
    label: "Jamoa nomidan",
    text: (n, s) => `Assalomu alaykum, ${n}! Bizga ishonganingiz va ${s} soʻm hadyangiz uchun butun jamoamiz nomidan katta rahmat. Sizning hissangiz bilan yangi imkoniyatlar ustida ishlayapmiz — tez orada ularni birinchilardan boʻlib koʻrasiz. 🚀\n\nQalamly jamoasi`,
  },
  {
    label: "Ilhomli tilak",
    text: (n, s) => `Aziz ${n}, siz kabi homiylar borligi — bizning eng katta ilhomimiz. ${s} soʻm hadyangiz minglab oʻquvchi va talabalarning ilm yoʻlidagi qadamlariga xizmat qiladi. Sizga omad, baraka va doimo yaxshi kayfiyat tilaymiz! 🙏\n\nMinnatdorchilik bilan, Qalamly jamoasi`,
  },
];

const PERIODS = [
  { key: "day", prev: "prevDay", label: "Bugun", icon: <Sun size={15} />, was: "kecha shu vaqtgacha" },
  { key: "week", prev: "prevWeek", label: "Shu hafta", icon: <CalendarDots size={15} />, was: "oʻtgan hafta" },
  { key: "month", prev: "prevMonth", label: "Shu oy", icon: <CalendarBlank size={15} />, was: "oʻtgan oy" },
] as const;

export function DonationStatusBadge({ status }: { status: DonationStatus }) {
  const cls = status === "approved" ? "pro" : status === "rejected" ? "bad" : "warn";
  return <span className={`ad-badge ${cls}`}>{STATUS_LABEL[status]}</span>;
}

function SettingsCard({ settings, month, onSaved }: { settings: DonationSettings; month: { n: number; som: number }; onSaved: () => void }) {
  const [goal, setGoal] = useState(fmt(settings.goal));
  const [busy, setBusy] = useState(false);
  const toast = useToast();
  useEffect(() => setGoal(fmt(settings.goal)), [settings.goal]);
  const save = async (patch: Partial<DonationSettings>, done: string) => {
    setBusy(true);
    try {
      await admin.saveDonationSettings(patch);
      toast(done);
      onSaved();
    } catch (e) {
      toast(e instanceof Error ? e.message : String(e), "err");
    } finally {
      setBusy(false);
    }
  };
  const pct = Math.min(100, (month.som / Math.max(1, settings.goal)) * 100);
  return (
    <Card title="Oylik maqsad" sub="Add-in'dagi «Qoʻllab-quvvatlash» sahifasida koʻrinadi" className="ad-don-settings">
      <div className="ad-don-set">
        <label className="ad-don-toggle">
          <input type="checkbox" checked={settings.enabled} disabled={busy}
            onChange={(e) => save({ enabled: e.target.checked }, e.target.checked ? "Donat yoqildi" : "Donat oʻchirildi")} />
          <span className="ad-don-toggle-ui" aria-hidden />
          <span>{settings.enabled ? "Donat qabul qilinmoqda" : "Donat oʻchirilgan"}</span>
        </label>
        <div className="ad-don-goal-row">
          <input className="ad-input" inputMode="numeric" aria-label="Oylik maqsad (soʻm)" value={goal} onChange={(e) => setGoal(fmt(digits(e.target.value)))} />
          <span className="ad-muted">soʻm</span>
          <button className="ad-btn ad-btn-primary" disabled={busy || digits(goal) < 10_000 || digits(goal) === settings.goal}
            onClick={() => save({ goal: digits(goal) }, "Maqsad saqlandi")}>Saqlash</button>
        </div>
      </div>
      <div className="ad-don-bar" role="progressbar" aria-valuenow={Math.round(pct)} aria-valuemin={0} aria-valuemax={100}>
        <span style={{ width: `${pct}%` }} />
      </div>
      <p className="ad-muted ad-don-bar-foot">
        Shu oy: <b>{fmt(month.som)}</b> / {fmt(settings.goal)} soʻm · {fmt(month.n)} ta donat · <b>{Math.round(pct)}%</b>
      </p>
    </Card>
  );
}

function ReceiptThumb({ d }: { d: ListedDonation }) {
  const [url, setUrl] = useState<string | null>(null);
  const image = d.receiptMime.startsWith("image/") && d.receiptMime !== "image/heic";
  useEffect(() => {
    let alive = true;
    let made: string | null = null;
    admin.donationReceipt(d.id).then((blob) => {
      made = URL.createObjectURL(blob);
      if (alive) setUrl(made);
    }, () => {});
    return () => {
      alive = false;
      if (made) URL.revokeObjectURL(made);
    };
  }, [d.id]);
  const inner = image && url ? <img src={url} alt="Chek" /> : <span>{d.receiptMime.includes("pdf") ? <FilePdf size={26} /> : <Receipt size={26} />}<small>{d.receiptMime.includes("pdf") ? "PDF" : d.receiptMime.includes("heic") ? "HEIC" : "…"}</small></span>;
  return url
    ? <a className="ad-don-receipt" href={url} target="_blank" rel="noreferrer" title="Chekni ochish" download={image ? undefined : `${d.id}.${d.receiptMime.split("/")[1]}`}>{inner}</a>
    : <span className="ad-don-receipt loading">{inner}</span>;
}

function Thanks({ d, onDone }: { d: ListedDonation; onDone: () => void }) {
  const [open, setOpen] = useState(false);
  const [text, setText] = useState("");
  const [busy, setBusy] = useState(false);
  const toast = useToast();
  const name = d.name || d.user?.name || "doʻstimiz";
  if (!d.user) return <p className="ad-muted ad-don-note">Hisob oʻchirilgan — tashakkurnoma yetib bormaydi.</p>;
  const send = async () => {
    setBusy(true);
    try {
      await admin.replyDonation(d.id, text.trim());
      toast(d.user?.telegram ? "Tashakkurnoma yuborildi (add-in va Telegram)" : "Tashakkurnoma yuborildi (add-in'da koʻrinadi)");
      setOpen(false);
      onDone();
    } catch (e) {
      toast(e instanceof Error ? e.message : String(e), "err");
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="ad-don-thanks">
      {d.reply && !open ? (
        <div className="ad-don-sent">
          <b><Heart size={13} weight="fill" /> Tashakkurnoma yuborilgan <span className="ad-muted">· {ago(d.repliedAt)}</span></b>
          <p>{d.reply}</p>
        </div>
      ) : null}
      {open ? (
        <div className="ad-don-compose">
          <div className="ad-presets">
            {THANKS.map((x) => (
              <button key={x.label} type="button" className="ad-chip" onClick={() => setText(x.text(name, fmt(d.amount)))}>{x.label}</button>
            ))}
          </div>
          <textarea className="ad-input ad-don-text" rows={5} maxLength={1500} autoFocus value={text}
            placeholder="Tashakkurnoma matni — yuqoridagi namunalardan birini bosing yoki oʻzingiz yozing"
            onChange={(e) => setText(e.target.value)} />
          <div className="ad-don-acts">
            <button className="ad-btn ad-btn-primary" disabled={busy || text.trim().length < 2} onClick={send}><PaperPlaneTilt size={15} /> Yuborish</button>
            <button className="ad-btn" disabled={busy} onClick={() => setOpen(false)}>Bekor qilish</button>
            <span className="ad-muted ad-don-note">
              {d.user.telegram ? <><TelegramLogo size={13} /> Add-in'da va Telegramda koʻrinadi</> : "Add-in'dagi «Mening yordamlarim» roʻyxatida koʻrinadi"}
            </span>
          </div>
        </div>
      ) : (
        <div className="ad-don-acts">
          <button className="ad-btn ad-btn-sm" onClick={() => { setText(d.reply || ""); setOpen(true); }}>
            <Heart size={14} /> {d.reply ? "Yana tashakkurnoma yozish" : "Tashakkurnoma yozish"}
          </button>
        </div>
      )}
    </div>
  );
}

function Row({ d, onDone }: { d: ListedDonation; onDone: () => void }) {
  const [amount, setAmount] = useState(fmt(d.amount));
  const [reason, setReason] = useState("");
  const [rejecting, setRejecting] = useState(false);
  const [busy, setBusy] = useState(false);
  const toast = useToast();
  const act = async (fn: () => Promise<unknown>, done: string) => {
    setBusy(true);
    try {
      await fn();
      toast(done);
      onDone();
    } catch (e) {
      toast(e instanceof Error ? e.message : String(e), "err");
      setBusy(false);
    }
  };
  const paid = digits(amount);
  return (
    <article className={`ad-card ad-don-item s-${d.status}`}>
      <ReceiptThumb d={d} />
      <div className="ad-don-body">
        <div className="ad-don-top">
          <b className="ad-don-sum">{fmt(d.amount)} <small>soʻm</small></b>
          <span className={`ad-don-method m-${d.method}`}>{d.method.toUpperCase()} ·{d.card.number.slice(-4)}</span>
          <DonationStatusBadge status={d.status} />
          <span className="ad-muted ad-don-when" title={dateTime(d.createdAt)}>{ago(d.createdAt)}</span>
        </div>
        <p className="ad-don-name">
          <Heart size={14} weight="fill" /> <b>{d.name || "Ismsiz"}</b>
          {!d.public ? <span className="ad-don-tag"><EyeSlash size={12} /> devorda koʻrinmaydi</span> : null}
          <span className="ad-muted"> · hisob: </span>
          {d.user ? (
            <button className="ad-link ad-don-user" onClick={() => openUser(d.user!.id)}>
              <Avatar name={d.user.name} fallback={d.user.email ?? d.user.phone} url={d.user.avatarUrl} size={20} />
              {displayName(d.user)}
            </button>
          ) : <span className="ad-muted">oʻchirilgan</span>}
        </p>
        {d.message ? <q className="ad-don-msg">{d.message}</q> : null}
        {d.status === "rejected" && d.reason ? <p className="ad-don-reason">Sabab: {d.reason}</p> : null}

        {d.status === "pending" ? (
          rejecting ? (
            <div className="ad-don-reject">
              <div className="ad-presets">
                {REASONS.map((r) => <button key={r} type="button" className={`ad-chip ${reason === r ? "on" : ""}`} onClick={() => setReason(r)}>{r}</button>)}
              </div>
              <div className="ad-don-acts">
                <input className="ad-input" autoFocus value={reason} maxLength={300} placeholder="Sabab (donorga koʻrinadi)" onChange={(e) => setReason(e.target.value)} />
                <button className="ad-btn ad-btn-danger" disabled={busy || reason.trim().length < 2}
                  onClick={() => act(() => admin.rejectDonation(d.id, reason.trim()), "Donat rad etildi")}><XCircle size={15} /> Rad etish</button>
                <button className="ad-btn" disabled={busy} onClick={() => setRejecting(false)}>Orqaga</button>
              </div>
            </div>
          ) : (
            <div className="ad-don-acts">
              <label className="ad-don-paid">
                <span>Tushgan summa</span>
                <input className="ad-input" inputMode="numeric" value={amount} onChange={(e) => setAmount(fmt(digits(e.target.value)))} />
              </label>
              <button className="ad-btn ad-btn-primary" disabled={busy || !paid}
                onClick={() => act(() => admin.approveDonation(d.id, paid !== d.amount ? paid : undefined), `${fmt(paid)} soʻm donat tasdiqlandi`)}>
                <CheckCircle size={16} weight="fill" /> Tasdiqlash
              </button>
              <button className="ad-btn" disabled={busy} onClick={() => setRejecting(true)}><XCircle size={16} /> Rad etish</button>
              <span className="ad-muted ad-don-note"><Hourglass size={13} /> Bank ilovasida pul tushganini tekshiring</span>
            </div>
          )
        ) : d.status === "approved" ? (
          <>
            <div className="ad-don-acts">
              <button className="ad-btn ad-btn-sm" disabled={busy}
                onClick={() => act(() => admin.setDonationPublic(d.id, !d.public), d.public ? "Devordan yashirildi" : "Devorda koʻrsatildi")}>
                {d.public ? <EyeSlash size={14} /> : <Eye size={14} />} {d.public ? "Devordan yashirish" : "Devorda koʻrsatish"}
              </button>
              {d.reviewedAt ? <span className="ad-muted ad-don-note">Tasdiqlangan: {dateTime(d.reviewedAt)}</span> : null}
            </div>
            <Thanks d={d} onDone={onDone} />
          </>
        ) : null}
      </div>
    </article>
  );
}

function Overview({ data, onSaved }: { data: DonationList; onSaved: () => void }) {
  const p = data.periods;
  return (
    <>
      <div className="ad-kpis ad-don-kpis">
        {PERIODS.map(({ key, prev, label, icon, was }) => (
          <Kpi key={key} label={label} icon={icon} accent={key === "day"}
            value={<>{fmt(p[key].som)} <small className="ad-don-unit">soʻm</small></>}
            delta={<Delta now={p[key].som} prev={p[prev].som} />}
            foot={`${fmt(p[key].n)} ta donat · ${was}: ${fmt(p[prev].som)} soʻm`} />
        ))}
        <Kpi label="Jami tasdiqlangan" icon={<Heart size={15} />} value={<>{fmt(data.amounts.approved)} <small className="ad-don-unit">soʻm</small></>}
          foot={`${fmt(data.counts.approved)} ta donat · kutilmoqda: ${fmt(data.counts.pending)} (${fmt(data.amounts.pending)} soʻm)`} />
      </div>
      <div className="ad-grid-2 ad-grid-wide">
        <Card title="Soʻnggi 14 kun" sub="Tasdiqlangan donatlar, kun boʻyicha">
          <DayBars data={p.days.map((d) => ({ day: d.day, value: d.som }))} unit="soʻm" height={150} />
        </Card>
        <SettingsCard settings={data.settings} month={p.month} onSaved={onSaved} />
      </div>
    </>
  );
}

export function DonationsPage() {
  const [status, setStatus] = useState<DonationStatus | "all">("pending");
  const [page, setPage] = useState(1);
  const list = useLoad(() => admin.donations({ status, page }), [status, page]);
  const counts = list.data?.counts;
  return (
    <div className="ad-page ad-donations">
      <PageHead title="Donatlar" sub="«Qoʻllab-quvvatlash» orqali kelgan yordamlar — chekni koʻrib, pul tushganini tekshirib tasdiqlang">
        <RefreshButton onClick={list.reload} busy={list.busy} />
      </PageHead>
      {list.error && !list.data ? <ErrorBox error={list.error} onRetry={list.reload} /> : !list.data ? <Skeleton h={320} /> : (
        <>
          <Overview data={list.data} onSaved={list.reload} />
          <Segmented value={status} onChange={(v) => { setStatus(v); setPage(1); }} options={[
            { value: "pending", label: "Kutilmoqda", count: counts?.pending ?? 0 },
            { value: "approved", label: "Tasdiqlangan", count: counts?.approved ?? 0 },
            { value: "rejected", label: "Rad etilgan", count: counts?.rejected ?? 0 },
            { value: "all", label: "Hammasi" },
          ]} />
          {list.data.items.length === 0 ? (
            <Empty>{status === "pending" ? "Tekshirilishi kerak boʻlgan donat yoʻq." : "Bu yerda hozircha donat yoʻq."}</Empty>
          ) : (
            <>
              <div className="ad-don-list">
                {list.data.items.map((d) => <Row key={`${d.id}-${d.status}-${d.public}-${d.repliedAt}`} d={d} onDone={list.reload} />)}
              </div>
              <Pager page={list.data.page} pages={Math.ceil(list.data.total / list.data.limit)} total={list.data.total} onPage={setPage} />
            </>
          )}
        </>
      )}
    </div>
  );
}
