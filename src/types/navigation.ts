import type { MessageKey } from "../i18n";

/** Feature views reachable from the main navigation in Word (and the plain browser). */
export const FEATURE_VIEWS = ["chat", "translate", "translit", "spell", "templates", "writer", "format", "history"] as const;
/** Every feature view, Excel's own ("formulas") included. */
export type FeatureView = (typeof FEATURE_VIEWS)[number] | "formulas";

/**
 * Excel's navigation: the chat, formulas, translating cells, the cell review ("spell": spelling,
 * compare, alphabet), workbook templates, formatting and cleaning ("format"), and the history.
 */
export const EXCEL_VIEWS: readonly FeatureView[] = ["chat", "formulas", "translate", "spell", "templates", "format", "history"];

/** The navigation for an app: Excel has its own short list, Word (and the plain browser) all of them. */
export const viewsFor = (app: string | null | undefined): readonly FeatureView[] => (app === "excel" ? EXCEL_VIEWS : FEATURE_VIEWS);

/** All views, including the ones opened from the header. */
export type View = FeatureView | "settings" | "account" | "donate" | "inbox";

export function viewLabelKey(view: View): MessageKey {
  return `nav.${view}` as MessageKey;
}

export function isFeatureView(view: View): view is FeatureView {
  return view === "formulas" || (FEATURE_VIEWS as readonly string[]).includes(view);
}
