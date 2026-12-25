import type { MessageKey } from "../i18n";

/** Feature views reachable from the main navigation in Word (and the plain browser). */
export const FEATURE_VIEWS = ["chat", "translate", "translit", "spell", "templates", "writer", "format", "history"] as const;
/** Every feature view, Excel's own ("formulas") and PowerPoint's ("slides") included. */
export type FeatureView = (typeof FEATURE_VIEWS)[number] | "formulas" | "slides";

/**
 * Excel's navigation: the chat, formulas, translating cells, the cell review ("spell": spelling,
 * compare, alphabet), workbook templates, formatting and cleaning ("format"), and the history.
 */
export const EXCEL_VIEWS: readonly FeatureView[] = ["chat", "formulas", "translate", "spell", "templates", "format", "history"];

/**
 * PowerPoint's navigation: the presentation builder first, then what works on any text (the chat,
 * translation and Cyrillic ↔ Latin give their result to copy).
 */
export const POWERPOINT_VIEWS: readonly FeatureView[] = ["slides", "chat", "translate", "translit"];

/** The navigation for an app: Excel and PowerPoint have their own short lists, Word (and the plain browser) all of them. */
export const viewsFor = (app: string | null | undefined): readonly FeatureView[] =>
  app === "excel" ? EXCEL_VIEWS : app === "powerpoint" ? POWERPOINT_VIEWS : FEATURE_VIEWS;

/** The view an app opens on, and the one closing a header page goes back to. */
export const homeView = (app: string | null | undefined): FeatureView => (app === "powerpoint" ? "slides" : "chat");

/** All views, including the ones opened from the header. */
export type View = FeatureView | "settings" | "account" | "donate" | "inbox";

export function viewLabelKey(view: View): MessageKey {
  return `nav.${view}` as MessageKey;
}

export function isFeatureView(view: View): view is FeatureView {
  return view === "formulas" || view === "slides" || (FEATURE_VIEWS as readonly string[]).includes(view);
}
