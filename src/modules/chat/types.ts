import type { Attachment } from "./attachments";
import type { ActionResult, WordAction } from "../../services/office/wordActions";
import type { ExcelAction, ExcelActionResult, UndoStep } from "../../services/office/excelActions";

export interface ChatMessage {
  id: string;
  role: "user" | "assistant";
  text: string;
  /** Files sent with a user message; they travel with it for the rest of the conversation. */
  attachments?: Attachment[];
  /** Files too large to keep in the history: only their names are left (services/history). */
  droppedFiles?: string[];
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
  /** Workbook actions the answer makes (chat in Excel). */
  excelActions?: ExcelAction[];
  /** The sheet that was active when the user asked: ranges without a sheet name are on it. */
  activeSheet?: string;
  /** Results once the workbook actions ran, one per action. */
  excelResults?: ExcelActionResult[];
  /** How to undo them, when every action that ran can be undone. */
  undo?: UndoStep[] | null;
  /** The user undid them. */
  undone?: boolean;
}

/** What document content is attached to a chat request. */
export type ChatContextMode = "selection" | "document" | "none";
