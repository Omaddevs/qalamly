export interface ChatMessage {
  id: string;
  role: "user" | "assistant";
  text: string;
}

/** What document content is attached to a chat request. */
export type ChatContextMode = "selection" | "document" | "none";
