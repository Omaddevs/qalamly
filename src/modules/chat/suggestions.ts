import type { FluentIcon } from "@fluentui/react-icons";
import {
  ArrowSortDownLines24Regular, CheckmarkCircle24Regular, DocumentText24Regular, HatGraduation24Regular,
  Sparkle24Regular, TextDescription24Regular,
} from "@fluentui/react-icons";
import type { MessageKey } from "../../i18n";

export interface Suggestion {
  id: string;
  icon: FluentIcon;
  label: MessageKey;
}

/** Quick prompts on the chat start screen. Clicking one fills the input; nothing is sent automatically. */
export const SUGGESTIONS: readonly Suggestion[] = [
  { id: "academic", icon: DocumentText24Regular, label: "chat.s.academic" },
  { id: "grammar", icon: CheckmarkCircle24Regular, label: "chat.s.grammar" },
  { id: "intro", icon: HatGraduation24Regular, label: "chat.s.intro" },
  { id: "shorten", icon: ArrowSortDownLines24Regular, label: "chat.s.shorten" },
  { id: "conclusion", icon: TextDescription24Regular, label: "chat.s.conclusion" },
  { id: "edit", icon: Sparkle24Regular, label: "chat.s.edit" },
];
