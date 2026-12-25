import type { Icon } from "@phosphor-icons/react";
import { ChatCircleDots, ClockCounterClockwise, Function as FunctionIcon, Layout, MagicWand, Paragraph, PresentationChart, SealCheck, TextAa, Translate } from "@phosphor-icons/react";
import { useI18n } from "../i18n";
import { FEATURE_VIEWS, viewLabelKey, type FeatureView, type View } from "../types/navigation";

// Same icons as the web app's rail where the feature exists there (Translate, Alifbo = TextAa, Şablonlar = Layout).
const ICONS: Record<FeatureView, Icon> = {
  chat: ChatCircleDots,
  translate: Translate,
  translit: TextAa,
  spell: SealCheck,
  templates: Layout,
  writer: MagicWand,
  format: Paragraph,
  formulas: FunctionIcon,
  slides: PresentationChart,
  history: ClockCounterClockwise,
};

export function NavBar({ active, onSelect, views = FEATURE_VIEWS }: { active: View; onSelect: (view: FeatureView) => void; views?: readonly FeatureView[] }) {
  const { t } = useI18n();
  return (
    <nav className="qa-nav" aria-label={t("nav.label")}>
      {views.map((view) => {
        const Glyph = ICONS[view];
        const on = active === view;
        return (
          <button key={view} type="button" className={`rail-item ${on ? "on" : ""}`} aria-current={on ? "page" : undefined} onClick={() => onSelect(view)}>
            <span className="rail-icon">
              <Glyph size={22} weight={on ? "duotone" : "regular"} />
            </span>
            <span className="rail-label">{t(viewLabelKey(view))}</span>
          </button>
        );
      })}
    </nav>
  );
}
