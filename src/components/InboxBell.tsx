// The header's bell: opens the inbox (notifications and support). A number shows what is unread;
// when it grows, the bell rings once.

import { useEffect, useRef, useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import { Bell } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { useInbox } from "../hooks/useInbox";

export function InboxBell({ on, onOpen }: { on: boolean; onOpen: () => void }) {
  const { t } = useI18n();
  const { badge } = useInbox();
  const last = useRef(badge);
  const [ring, setRing] = useState(false);

  useEffect(() => {
    if (badge > last.current) {
      setRing(true);
      const id = window.setTimeout(() => setRing(false), 1400);
      last.current = badge;
      return () => window.clearTimeout(id);
    }
    last.current = badge;
    return undefined;
  }, [badge]);

  const label = badge ? `${t("ib.bell")} · ${badge}` : t("ib.bell");
  return (
    <Tooltip content={label} relationship="label">
      <button type="button" className={`icon-btn ib-bell${on ? " on" : ""}${ring ? " ring" : ""}`} onClick={onOpen}>
        <Bell size={20} weight={on || badge ? "duotone" : "regular"} />
        {badge > 0 && <span className="ib-dot" aria-hidden>{badge > 9 ? "9+" : badge}</span>}
      </button>
    </Tooltip>
  );
}
