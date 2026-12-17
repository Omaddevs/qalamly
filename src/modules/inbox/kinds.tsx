import { Gift, Lightbulb, Sparkle, WarningCircle } from "@phosphor-icons/react";
import type { NoteKind } from "../../services/inbox/inboxApi";

/** Each kind of notification has its own icon (and colour, in CSS: .k-<kind>). */
export function KindIcon({ kind, size = 18 }: { kind: NoteKind; size?: number }) {
  switch (kind) {
    case "update": return <Sparkle size={size} weight="fill" />;
    case "promo": return <Gift size={size} weight="fill" />;
    case "warning": return <WarningCircle size={size} weight="fill" />;
    default: return <Lightbulb size={size} weight="fill" />;
  }
}
