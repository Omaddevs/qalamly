import type { MessageKey } from "../i18n";

/** Feature views reachable from the main navigation. */
export const FEATURE_VIEWS = ["chat", "translate", "translit", "spell", "templates", "writer", "format"] as const;
export type FeatureView = (typeof FEATURE_VIEWS)[number];

/** The views that work in Excel: the chat, and the cell review ("spell": spelling, compare, alphabet). */
export const EXCEL_VIEWS: readonly FeatureView[] = ["chat", "spell"];

/** The navigation for an app: Excel has its own short list, Word (and the plain browser) all of them. */
export const viewsFor = (app: string | null | undefined): readonly FeatureView[] => (app === "excel" ? EXCEL_VIEWS : FEATURE_VIEWS);

/** All views, including the ones opened from the header. */
export type View = FeatureView | "settings" | "account";

export function viewLabelKey(view: View): MessageKey {
  return `nav.${view}` as MessageKey;
}

export function isFeatureView(view: View): view is FeatureView {
  return (FEATURE_VIEWS as readonly string[]).includes(view);
}
