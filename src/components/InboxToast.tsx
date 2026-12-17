// Something new in the inbox: a card under the header with the team's answer or the newest
// notification, a way to open it, and a close button. It goes away by itself after a while.

import { useEffect } from "react";
import { ArrowRight, ChatsCircle, X } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useInbox, type InboxTab } from "../hooks/useInbox";
import { KindIcon } from "../modules/inbox/kinds";

const LIFE_MS = 14_000;

export function InboxToast({ onOpen }: { onOpen: (tab: InboxTab) => void }) {
  const { t } = useI18n();
  const { announcement: a, dismiss } = useInbox();

  useEffect(() => {
    if (!a) return undefined;
    const id = window.setTimeout(dismiss, LIFE_MS);
    return () => window.clearTimeout(id);
  }, [a, dismiss]);

  if (!a) return null;
  const support = a.kind === "support";
  const kind = support ? "support" : a.note.kind;
  const open = () => {
    dismiss();
    onOpen(support ? "support" : "notes");
  };
  return (
    <div className={`ib-toast k-${kind}`} role="status" aria-live="polite" key={support ? a.at : a.note.id}>
      <span className="ib-toast-ic">
        {support ? <ChatsCircle size={20} weight="fill" /> : <KindIcon kind={a.note.kind} size={20} />}
      </span>
      <span className="ib-toast-txt">
        <small className="ib-toast-eyebrow">{support ? t("ib.team") : t(`ib.kind.${a.note.kind}`)}</small>
        <b>{support ? t("ib.toast.support") : a.note.title}</b>
        <span className="ib-toast-body">{support ? t("ib.toast.supportText") : a.note.body}</span>
        <button type="button" className="pn-link" onClick={open}>
          {support ? t("ib.toast.reply") : t("ib.toast.open")} <ArrowRight size={12} weight="bold" />
        </button>
      </span>
      <button type="button" className="pn-close" onClick={dismiss} aria-label={t("pn.close")}><X size={14} weight="bold" /></button>
      <span className="ib-toast-timer" style={{ animationDuration: `${LIFE_MS}ms` }} aria-hidden />
    </div>
  );
}
