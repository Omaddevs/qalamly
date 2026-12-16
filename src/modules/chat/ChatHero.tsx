import type { ReactNode } from "react";
import { useI18n } from "../../i18n";
import { QalamNib } from "../../components/Logo";

/** The web app's editorial hero: pastel aurora, graph-paper grid, orbit rings, display title with a lime-marked serif word. */
export function ChatHero({ children, excel }: { children?: ReactNode; excel?: boolean }) {
  const { t } = useI18n();
  return (
    <div className="hx">
      <div className="hx-bg" aria-hidden>
        <span className="hx-aurora a1" />
        <span className="hx-aurora a2" />
        <span className="hx-aurora a3" />
        <span className="hx-grid" />
        <svg className="hx-rings" viewBox="-320 -320 640 640">
          <circle r="110" />
          <circle r="170" />
          <circle className="hx-orbit" r="230" />
          <circle className="hx-orbit slow" r="290" />
          <g className="hx-planet"><circle className="halo" cx="230" cy="0" r="8" /><circle cx="230" cy="0" r="3.5" /></g>
          <g className="hx-planet p2"><circle className="halo" cx="0" cy="-290" r="7" /><circle cx="0" cy="-290" r="3" /></g>
        </svg>
      </div>
      <div className="hx-content">
        <h2 className="hx-title">
          {t(excel ? "chat.x.heroLine1" : "chat.heroLine1")}
          <br />
          <span className="hx-word">
            <em>{t("chat.heroLine2")}</em>
            <span className="hx-nib"><QalamNib height={30} /></span>
          </span>
        </h2>
        <p className="hx-sub">{t(excel ? "chat.x.heroSubtitle" : "chat.heroSubtitle")}</p>
        {children}
      </div>
    </div>
  );
}
