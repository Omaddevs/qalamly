// The header's plan button: shows at a glance whether this app (Word or Excel) runs on the free
// plan or Pro and what is left, and sells the subscription. The popover lays out today's
// allowance and the three plans; buying opens the account page straight on the payment.

import { useEffect, useState } from "react";
import { Popover, PopoverSurface, PopoverTrigger } from "@fluentui/react-components";
import {
  ArrowRight, CheckCircle, Crown, Hourglass, Lightning, MicrosoftExcelLogo, MicrosoftPowerpointLogo, MicrosoftWordLogo, Sparkle, UserCircle,
} from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../i18n";
import { usePlan } from "../hooks/usePlan";
import { formatSom, type Product, type Tier } from "../services/billing/billingApi";
import { requestCheckout } from "../services/billing/checkoutIntent";
import { APP_LABEL } from "../services/api/app";
import type { View } from "../types/navigation";


function AppIcon({ product, size = 16 }: { product: Product; size?: number }) {
  if (product === "powerpoint") return <MicrosoftPowerpointLogo size={size} weight="fill" color="#e3683e" />;
  return product === "excel"
    ? <MicrosoftExcelLogo size={size} weight="fill" color="#21a366" />
    : <MicrosoftWordLogo size={size} weight="fill" color="#4b8bf5" />;
}

/** A small ring filled by the share of today's free units still left. */
function Ring({ left, limit }: { left: number; limit: number }) {
  const share = limit > 0 ? Math.max(0, Math.min(1, left / limit)) : 0;
  return (
    <span className={`pl-ring${left <= 0 ? " empty" : share <= 0.34 ? " low" : ""}`} style={{ ["--p" as string]: `${share * 360}deg` }} aria-hidden>
      <b>{left}</b>
    </span>
  );
}

export function PlanButton({ active, onOpen }: { active: View; onOpen: (view: View) => void }) {
  const { t, locale } = useI18n();
  const st = usePlan(active);
  const [open, setOpen] = useState(false);
  const tiers = st.plan?.tiers ?? [];
  const [tier, setTier] = useState<Tier>("standard");

  useEffect(() => { if (open) st.refresh(); }, [open]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const fallback = tiers[Math.min(1, tiers.length - 1)];
    if (fallback && !tiers.some((x) => x.id === tier)) setTier(fallback.id);
  }, [tiers, tier]);

  const free = st.quota?.free ?? null;
  const sub = st.pro ? st.quota?.subscription ?? null : null;
  const left = free?.remaining ?? 0;
  const limit = free?.limit ?? st.plan?.freeWeekly ?? 0;
  const chosen = tiers.find((x) => x.id === tier) ?? tiers[0];
  const base = tiers[0] ? tiers[0].price / Math.max(1, tiers[0].monthlyUnits) : 0;
  const maxUnits = tiers.reduce((n, x) => Math.max(n, x.monthlyUnits), 0);
  // Free units come back each Monday (00:00 UTC, shown in local time).
  const resetsAt = free?.resetsAt ?? st.billing?.usage.resetsAt;
  const resets = resetsAt ? new Date(resetsAt) : null;
  const resetsText = resets && !Number.isNaN(resets.getTime())
    ? t("pl.resets", {
      time: resets.toLocaleTimeString(locale, { hour: "2-digit", minute: "2-digit" }),
    }) : null;

  const goAccount = () => {
    setOpen(false);
    if (active !== "account") onOpen("account");
  };
  const buy = () => {
    requestCheckout({ product: st.product, tier: chosen?.id });
    goAccount();
  };

  const trigger = st.pro ? (
    <button type="button" className="pl-btn pro" aria-label={t("pl.ariaPro", { n: sub?.unitsLeft ?? 0 })}>
      <span className="pl-pro-crown"><Crown size={13} weight="fill" /></span>
      <span className="pl-pro-txt">Pro</span>
      <span className="pl-pro-units">{sub?.unitsLeft ?? 0}</span>
      <i className="pl-shine" aria-hidden />
    </button>
  ) : (
    <button type="button" className="pl-btn free" aria-label={t("pl.ariaFree")}>
      <span className="pl-seg">
        {st.signedIn && free ? <Ring left={left} limit={limit} /> : <Sparkle size={13} weight="fill" className="pl-seg-ic" />}
        <span className="pl-seg-txt">{t("pl.free")}</span>
      </span>
      <span className="pl-cta">
        <Crown size={14} weight="fill" className="pl-cta-crown" />
        <span>{t("pl.cta")}</span>
        <i className="pl-shine" aria-hidden />
      </span>
    </button>
  );

  return (
    <Popover open={open} onOpenChange={(_, d) => setOpen(d.open)} positioning={{ position: "below", align: "end", offset: 8 }}>
      <PopoverTrigger disableButtonEnhancement>{trigger}</PopoverTrigger>
      <PopoverSurface className="pl-pop">
        <div className={`pl-hero${st.pro ? " pro" : ""}`}>
          <div className="pl-hero-glow" aria-hidden />
          <div className="pl-hero-top">
            <span className="pl-hero-app"><AppIcon product={st.product} size={18} /></span>
            <span className="pl-hero-title">
              <b>{!st.signedIn ? t("pl.guestTitle") : st.pro ? t("pl.proTitle", { app: APP_LABEL[st.product] }) : t("pl.freeTitle", { app: APP_LABEL[st.product] })}</b>
              <small>
                {st.pro && sub ? t("pl.proSub", { date: new Date(sub.expiresAt).toLocaleDateString(locale) }) : t("pl.freeSub")}
              </small>
            </span>
            <span className={`pl-badge${st.pro ? " pro" : ""}`}>
              {st.pro ? <Crown size={11} weight="fill" /> : <Sparkle size={11} weight="fill" />}
              {st.pro ? "PRO" : t("pl.free").toUpperCase()}
            </span>
          </div>

          {st.signedIn && (sub || free) ? (
            <div className="pl-meter">
              <div className="pl-meter-num">
                <b>{st.pro ? sub?.unitsLeft ?? 0 : left}</b>
                {!st.pro ? <span>/ {limit}</span> : null}
                <small>{st.pro ? t("pl.left") : t("pl.today")}</small>
              </div>
              {!st.pro ? (
                <>
                  <div className="pl-bar" aria-hidden><i style={{ width: `${limit ? Math.round((left / limit) * 100) : 0}%` }} /></div>
                  {resetsText ? (
                    <span className="pl-meter-foot">
                      {resetsText}
                    </span>
                  ) : null}
                </>
              ) : null}
            </div>
          ) : null}
        </div>

        <div className="pl-body">
          {st.pending ? (
            <div className="pl-note"><Hourglass size={15} weight="fill" /><span>{t("pl.pending")}</span></div>
          ) : !st.pro && st.signedIn && free && left <= 0 ? (
            <div className="pl-note warn"><Lightning size={15} weight="fill" /><span>{t("pl.empty")}</span></div>
          ) : null}

          {!st.signedIn ? (
            <>
              <p className="pl-lead">{t("pl.guestText")}</p>
              <ul className="pl-perks">
                <li><CheckCircle size={15} weight="fill" />{t("pl.perkUnits")}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perkDaily")}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perk2")}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perk3")}</li>
              </ul>
              <button type="button" className="pl-go" onClick={buy}>
                <UserCircle size={17} weight="fill" />
                <span>{t("pl.guestCta")}</span>
                <ArrowRight size={15} weight="bold" className="pl-go-arrow" />
                <i className="pl-shine" aria-hidden />
              </button>
            </>
          ) : st.pro ? (
            <>
              <ul className="pl-perks">
                <li><CheckCircle size={15} weight="fill" />{t("pl.perkDaily")}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perk2")}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perk3")}</li>
              </ul>
              <button type="button" className="pl-go soft" onClick={buy}>
                <Crown size={16} weight="fill" />
                <span>{t("pl.renew")}</span>
                <ArrowRight size={15} weight="bold" className="pl-go-arrow" />
              </button>
            </>
          ) : tiers.length ? (
            <>
              <span className="pl-label">{t("pl.pickTier")}</span>
              <div className="pl-tiers" role="radiogroup" aria-label={t("pl.pickTier")}>
                {tiers.map((x, i) => {
                  const per = x.price / Math.max(1, x.monthlyUnits);
                  const save = base > 0 ? Math.round((1 - per / base) * 100) : 0;
                  const popular = i === Math.min(1, tiers.length - 1) && tiers.length > 1;
                  return (
                    <button key={x.id} type="button" role="radio" aria-checked={x.id === chosen?.id}
                      className={`pl-tier${x.id === chosen?.id ? " on" : ""}${popular ? " hot" : ""}`} onClick={() => setTier(x.id)}>
                      {popular ? <em className="pl-tier-tag">{t("pl.popular")}</em> : null}
                      <span className="pl-tier-name">{t(`bl.tier.${x.id}` as MessageKey)}</span>
                      <span className="pl-tier-price"><b>{formatSom(x.price / 1000)}k</b></span>
                      <span className="pl-tier-units">{t("pl.unitsMonth", { n: formatSom(x.monthlyUnits) })}</span>
                      {save > 0 ? <span className="pl-tier-save">{t("pl.save", { n: save })}</span> : null}
                    </button>
                  );
                })}
              </div>
              <ul className="pl-perks">
                <li><CheckCircle size={15} weight="fill" />{t("pl.perk1", { n: formatSom(maxUnits) })}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perkDaily")}</li>
                <li><CheckCircle size={15} weight="fill" />{t("pl.perk2")}</li>
              </ul>
              <button type="button" className="pl-go" onClick={buy}>
                <Crown size={17} weight="fill" className="pl-go-crown" />
                <span>{chosen ? t("pl.buy", { tier: t(`bl.tier.${chosen.id}` as MessageKey), price: formatSom(chosen.price) }) : t("pl.ctaLong")}</span>
                <ArrowRight size={15} weight="bold" className="pl-go-arrow" />
                <i className="pl-shine" aria-hidden />
              </button>
            </>
          ) : (
            <button type="button" className="pl-go" onClick={buy}>
              <Crown size={17} weight="fill" className="pl-go-crown" />
              <span>{t("pl.ctaLong")}</span>
              <ArrowRight size={15} weight="bold" className="pl-go-arrow" />
              <i className="pl-shine" aria-hidden />
            </button>
          )}

          {st.signedIn ? (
            <button type="button" className="pl-all" onClick={goAccount}>{t("pl.all")}<ArrowRight size={12} weight="bold" /></button>
          ) : null}
        </div>
      </PopoverSurface>
    </Popover>
  );
}
