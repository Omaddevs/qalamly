import { Tooltip } from "@fluentui/react-components";
import { GearSix, UserCircle } from "@phosphor-icons/react";
import { Wordmark } from "./Logo";
import { StatusPill } from "./StatusPill";
import { DonateHeart } from "./DonateHeart";
import { PlanButton } from "./PlanButton";
import { InboxBell } from "./InboxBell";
import { useI18n } from "../i18n";
import type { View } from "../types/navigation";
import type { HostInfo } from "../services/office/officeHost";

export function Header(props: { active: View; onOpen: (view: View) => void; host: HostInfo | null }) {
  const { t } = useI18n();
  const donating = props.active === "donate";
  return (
    <header className="qa-header">
      <h1 style={{ margin: 0, display: "flex" }}>
        <button type="button" className="qa-header-brand" onClick={() => props.onOpen("chat")} aria-label={t("nav.chat")}>
          <Wordmark />
        </button>
      </h1>
      <StatusPill host={props.host} />
      <div className="qa-header-spacer" />
      <PlanButton active={props.active} onOpen={props.onOpen} />
      <div className="qa-header-actions">
        <Tooltip content={t("nav.donate")} relationship="label">
          <button type="button" className={`dn-heart-btn${donating ? " on" : ""}`} onClick={() => props.onOpen("donate")}>
            <span className="dn-heart-orb" aria-hidden>
              <DonateHeart size={15} />
              <i className="dn-heart-float a" />
              <i className="dn-heart-float b" />
              <i className="dn-heart-float c" />
            </span>
            <span className="dn-heart-shine" aria-hidden />
          </button>
        </Tooltip>
        <InboxBell on={props.active === "inbox"} onOpen={() => props.onOpen("inbox")} />
        <Tooltip content={t("nav.settings")} relationship="label">
          <button type="button" className={`icon-btn ${props.active === "settings" ? "on" : ""}`} onClick={() => props.onOpen("settings")}>
            <GearSix size={20} weight={props.active === "settings" ? "duotone" : "regular"} />
          </button>
        </Tooltip>
        <Tooltip content={t("nav.account")} relationship="label">
          <button type="button" className={`icon-btn ${props.active === "account" ? "on" : ""}`} onClick={() => props.onOpen("account")}>
            <UserCircle size={21} weight={props.active === "account" ? "duotone" : "regular"} />
          </button>
        </Tooltip>
      </div>
    </header>
  );
}
