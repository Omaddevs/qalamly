import type { MessageKey } from "../i18n";

/** Feature views reachable from the main navigation. */
export const FEATURE_VIEWS = ["chat", "translate", "translit", "spell", "templates", "writer", "format"] as const;
export type FeatureView = (typeof FEATURE_VIEWS)[number];

/** All views, including the ones opened from the header. */
export type View = FeatureView | "settings" | "account";

export function viewLabelKey(view: View): MessageKey {
  return `nav.${view}` as MessageKey;
}

export function isFeatureView(view: View): view is FeatureView {
  return (FEATURE_VIEWS as readonly string[]).includes(view);
}
