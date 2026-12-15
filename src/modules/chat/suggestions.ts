import type { MessageKey } from "../../i18n";

export interface Suggestion {
  id: string;
  /** Dot colour, as on the web app's idea chips. */
  color: string;
  label: MessageKey;
}

/** Quick prompts on the chat start screen. Clicking one fills the input; nothing is sent automatically. */
export const SUGGESTIONS: readonly Suggestion[] = [
  { id: "academic", color: "#8b5cf6", label: "chat.s.academic" },
  { id: "grammar", color: "#0ea5e9", label: "chat.s.grammar" },
  { id: "intro", color: "#8db310", label: "chat.s.intro" },
  { id: "shorten", color: "#f97316", label: "chat.s.shorten" },
  { id: "conclusion", color: "#22c55e", label: "chat.s.conclusion" },
  { id: "edit", color: "#ec4899", label: "chat.s.edit" },
];
