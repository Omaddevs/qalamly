import type { Attachment } from "./attachments";
import type { ActionResult, WordAction } from "../../services/office/wordActions";

export interface ChatMessage {
  id: string;
  role: "user" | "assistant";
  text: string;
  /** Files sent with a user message; they travel with it for the rest of the conversation. */
  attachments?: Attachment[];
  /** Document actions the answer proposes (chat in Word). */
  actions?: WordAction[];
  /** Paragraph count of the outline the answer saw: actions naming paragraphs need the same document. */
  outlineParagraphs?: number;
  /** Paragraph texts of that outline, to find those paragraphs again if the document changed meanwhile. */
  outlineTexts?: string[];
  /** Top-level table count of that outline: actions naming tables need the same tables. */
  outlineTables?: number;
  /** Comment count of that outline: actions naming comments need the same comments. */
  outlineComments?: number;
  /** Results once the actions were applied, one per action. */
  results?: ActionResult[];
  /** The changes went in as tracked changes: "open" until the user accepts or rejects them here. */
  review?: "open" | "accepted" | "rejected";
  /** Tracked, and the document had no other tracked changes, so accept/reject all touches only these. */
  reviewOnlyOurs?: boolean;
}

/** What document content is attached to a chat request. */
export type ChatContextMode = "selection" | "document" | "none";
