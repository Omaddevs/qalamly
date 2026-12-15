import type { MessageKey } from "../../i18n";

/** Writer operations. The backend receives the id, never free-form code. */
export const WRITER_OPERATIONS = [
  "generate", "continue", "expand", "summarize", "rewrite", "academic",
  "spelling", "grammar", "intro", "conclusion", "annotation", "titles",
] as const;

export type WriterOperation = (typeof WRITER_OPERATIONS)[number];

export function operationLabelKey(op: WriterOperation): MessageKey {
  return `wr.op.${op}` as MessageKey;
}

/** Operations that work on existing text need a selection or the document as input. */
export function operationNeedsInput(op: WriterOperation): boolean {
  return op !== "generate";
}

export type WriterGroup = "create" | "edit" | "fix";

/** How the operations are grouped on screen. Every operation appears exactly once. */
export const WRITER_GROUPS: readonly { id: WriterGroup; ops: readonly WriterOperation[] }[] = [
  { id: "create", ops: ["generate", "continue", "expand", "intro", "conclusion", "annotation", "titles"] },
  { id: "edit", ops: ["rewrite", "academic", "summarize"] },
  { id: "fix", ops: ["spelling", "grammar"] },
];
