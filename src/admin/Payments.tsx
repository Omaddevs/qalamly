// Toʻlovlar: card-transfer receipts to check. Pending ones come oldest first; the receipt opens
// next to the sum the buyer was asked to send (price + their own last söm), so the admin can
// match it with the bank's record, then approve (the app's month and units are added) or reject
// with a reason the buyer sees.

import { useEffect, useState } from "react";
import { CheckCircle, FilePdf, Hourglass, Receipt, XCircle } from "@phosphor-icons/react";
import { admin, PRODUCT_LABEL, TIER_LABEL, type ListedPayment, type PaymentStatus } from "./api";
import { openUser } from "./nav";
import { PayCards } from "./PayCards";
import { dateTime, displayName, fmt } from "./format";
import { Avatar, Empty, ErrorBox, Field, Modal, PageHead, Pager, RefreshButton, Segmented, Skeleton, useAction, useLoad } from "./ui";

const STATUS_LABEL: Record<PaymentStatus, string> = { pending: "Kutilmoqda", approved: "Tasdiqlangan", rejected: "Rad etilgan" };

export function PaymentStatusBadge({ status }: { status: PaymentStatus }) {
  const cls = status === "approved" ? "pro" : status === "rejected" ? "bad" : "warn";
  return <span className={`ad-badge ${cls}`}>{STATUS_LABEL[status]}</span>;
}

const REASONS = ["Summa tushmagan", "Chek oʻqilmaydi", "Summa mos emas", "Bu chek boshqa toʻlovda ishlatilgan"];

export function PaymentsPage() {
  const [status, setStatus] = useState<PaymentStatus | "all">("pending");
  const [page, setPage] = useState(1);
  const list = useLoad(() => admin.payments({ status, page }), [status, page]);
  const [open, setOpen] = useState<ListedPayment | null>(null);
  const counts = list.data?.counts ?? {};
  return (
    <div className="ad-page">
      <PageHead title="Toʻlovlar" sub="Karta orqali oʻtkazmalar: chekni tekshiring va obunani yoqing">
        <RefreshButton onClick={list.reload} busy={list.busy} />
      </PageHead>
      <PayCards />
      <Segmented value={status} onChange={(v) => { setStatus(v); setPage(1); }} options={[
        { value: "pending", label: "Kutilmoqda", count: counts.pending ?? 0 },
        { value: "approved", label: "Tasdiqlangan", count: counts.approved ?? 0 },
        { value: "rejected", label: "Rad etilgan", count: counts.rejected ?? 0 },
        { value: "all", label: "Hammasi" },
      ]} />
      {list.error && !list.data ? <ErrorBox error={list.error} onRetry={list.reload} /> : !list.data ? <Skeleton h={300} /> : (
        list.data.items.length === 0 ? (
          <Empty>{status === "pending" ? "Tekshirilishi kerak boʻlgan toʻlov yoʻq." : "Toʻlov yoʻq."}</Empty>
        ) : (
          <>
            <div className="ad-card ad-table-wrap">
              <table className="ad-table">
                <thead>
                  <tr><th>Foydalanuvchi</th><th>Ilova</th><th className="num">Summa</th><th>Karta</th><th>Yuborilgan</th><th>Holat</th><th /></tr>
                </thead>
                <tbody>
                  {list.data.items.map((p) => (
                    <tr key={p.id} className="clickable" onClick={() => setOpen(p)}>
                      <td>
                        <div className="ad-person">
                          <Avatar name={p.user.name} fallback={p.user.email ?? p.user.phone} url={p.user.avatarUrl} />
                          <div className="ad-person-main">
                            <b>{displayName(p.user)}</b>
                            <span className="ad-muted">{p.user.email ?? p.user.phone}</span>
                          </div>
                        </div>
                      </td>
                      <td>{PRODUCT_LABEL[p.product]}</td>
                      <td className="num"><b>{fmt(p.payAmount)}</b></td>
                      <td>{p.method.toUpperCase()} ·{p.card.number.slice(-4)}</td>
                      <td>{dateTime(p.createdAt)}</td>
                      <td><PaymentStatusBadge status={p.status} /></td>
                      <td><button className="ad-btn ad-btn-sm" onClick={(e) => { e.stopPropagation(); setOpen(p); }}><Receipt size={14} /> Chek</button></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <Pager page={list.data.page} pages={Math.ceil(list.data.total / list.data.limit)} total={list.data.total} onPage={setPage} />
          </>
        )
      )}
      {open && <Review p={open} onClose={() => setOpen(null)} onDone={() => { setOpen(null); list.reload(); }} />}
    </div>
  );
}

function ReceiptView({ id, mime }: { id: string; mime: string }) {
  const [url, setUrl] = useState<string | null>(null);
  const [error, setError] = useState(false);
  useEffect(() => {
    let alive = true;
    let made: string | null = null;
    admin.receipt(id).then((blob) => {
      made = URL.createObjectURL(blob);
      if (alive) setUrl(made);
    }, () => alive && setError(true));
    return () => {
      alive = false;
      if (made) URL.revokeObjectURL(made);
    };
  }, [id]);
  if (error) return <p className="ad-form-error">Chekni yuklab boʻlmadi.</p>;
  if (!url) return <Skeleton h={280} />;
  if (mime === "application/pdf") {
    return <a className="ad-btn" href={url} target="_blank" rel="noreferrer"><FilePdf size={16} /> PDF chekni ochish</a>;
  }
  if (mime === "image/heic") {
    return <a className="ad-btn" href={url} download={`${id}.heic`}><Receipt size={16} /> HEIC chekni yuklab olish</a>;
  }
  return <a href={url} target="_blank" rel="noreferrer"><img className="ad-receipt" src={url} alt="Toʻlov cheki" /></a>;
}

function Review({ p, onClose, onDone }: { p: ListedPayment; onClose: () => void; onDone: () => void }) {
  const [rejecting, setRejecting] = useState(false);
  const [reason, setReason] = useState("");
  const { busy, run } = useAction();
  const approve = async () => {
    if (await run(() => admin.approvePayment(p.id), `${PRODUCT_LABEL[p.product]} obunasi yoqildi`)) onDone();
  };
  const reject = async () => {
    if (await run(() => admin.rejectPayment(p.id, reason.trim()), "Toʻlov rad etildi")) onDone();
  };
  const pending = p.status === "pending";
  return (
    <Modal wide title={<>Toʻlov · {PRODUCT_LABEL[p.product]}</>} onClose={onClose} footer={pending ? (
      rejecting ? (
        <>
          <button className="ad-btn" onClick={() => setRejecting(false)}>Orqaga</button>
          <button className="ad-btn ad-btn-danger" disabled={busy || reason.trim().length < 2} onClick={reject}><XCircle size={16} /> Rad etish</button>
        </>
      ) : (
        <>
          <button className="ad-btn ad-btn-danger" onClick={() => setRejecting(true)}><XCircle size={16} /> Rad etish</button>
          <button className="ad-btn ad-btn-primary" disabled={busy} onClick={approve}><CheckCircle size={16} weight="fill" /> Tasdiqlash</button>
        </>
      )
    ) : <button className="ad-btn" onClick={onClose}>Yopish</button>}>
      <div className="ad-review">
        <div className="ad-review-receipt"><ReceiptView id={p.id} mime={p.receiptMime} /></div>
        <dl className="ad-review-facts">
          <dt>Kutilgan summa</dt><dd><b className="ad-big">{fmt(p.payAmount)} soʻm</b><span className="ad-muted"> (narx {fmt(p.amount)} + {fmt(p.payAmount - p.amount)})</span></dd>
          <dt>Karta</dt><dd>{p.method.toUpperCase()} {p.card.number.replace(/(\d{4})(?=\d)/g, "$1 ")}{p.card.holder ? ` · ${p.card.holder}` : ""}</dd>
          <dt>Beriladi</dt><dd>{PRODUCT_LABEL[p.product]} · {TIER_LABEL[p.tier] ?? p.tier}: {p.days} kun, {fmt(p.units)} AI birlik</dd>
          <dt>Foydalanuvchi</dt>
          <dd><button className="ad-link" onClick={() => openUser(p.user.id)}>{displayName(p.user)}</button> <span className="ad-muted">{p.user.email ?? p.user.phone}</span></dd>
          <dt>Yuborilgan</dt><dd>{dateTime(p.createdAt)}</dd>
          {p.note ? <><dt>Izoh</dt><dd>{p.note}</dd></> : null}
          <dt>Holat</dt>
          <dd>
            <PaymentStatusBadge status={p.status} />
            {p.reviewedAt ? <span className="ad-muted"> {dateTime(p.reviewedAt)}</span> : null}
            {p.reason ? <span className="ad-muted"> — {p.reason}</span> : null}
          </dd>
        </dl>
      </div>
      {pending && !rejecting && (
        <p className="ad-muted ad-small"><Hourglass size={13} /> Bank ilovasida shu summa tushganini tekshirib, keyin tasdiqlang. Obuna faol boʻlsa, oy va birliklar ustiga qoʻshiladi.</p>
      )}
      {pending && rejecting && (
        <>
          <div className="ad-presets">
            {REASONS.map((r) => <button key={r} type="button" className={`ad-chip ${reason === r ? "on" : ""}`} onClick={() => setReason(r)}>{r}</button>)}
          </div>
          <Field label="Sabab (foydalanuvchiga koʻrinadi)">
            <input className="ad-input" value={reason} maxLength={300} onChange={(e) => setReason(e.target.value)} autoFocus />
          </Field>
        </>
      )}
    </Modal>
  );
}
