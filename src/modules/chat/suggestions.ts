import type { MessageKey } from "../../i18n";

export interface Suggestion {
  id: string;
  /** Dot colour, as on the web app's idea chips. */
  color: string;
  label: MessageKey;
}

/** Quick prompts on the chat start screen: everyday Word work. Clicking one fills the input; nothing is sent automatically. */
export const SUGGESTIONS: readonly Suggestion[] = [
  { id: "format", color: "#8b5cf6", label: "chat.s.format" },
  { id: "grammar", color: "#0ea5e9", label: "chat.s.grammar" },
  { id: "toc", color: "#8db310", label: "chat.s.toc" },
  { id: "pages", color: "#f97316", label: "chat.s.pages" },
  { id: "table", color: "#22c55e", label: "chat.s.table" },
  { id: "cleanup", color: "#ec4899", label: "chat.s.cleanup" },
];
