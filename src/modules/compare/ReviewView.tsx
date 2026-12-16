import { useState } from "react";
import { ArrowsLeftRight, SealCheck } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { SpellView } from "../spelling/SpellView";
import { CompareView } from "./CompareView";

type Mode = "spell" | "compare";

/** The Review tab: Uzbek spelling check, or comparing two versions of a document. */
export function ReviewView({ inWord = false, onOpenAccount }: { inWord?: boolean; onOpenAccount?: () => void }) {
  const { t } = useI18n();
  const [mode, setMode] = useState<Mode>("spell");
  return (
    <>
      <div className="rv-modes" role="tablist" aria-label={t("nav.spell")}>
        {(["spell", "compare"] as const).map((m) => (
          <button key={m} type="button" role="tab" aria-selected={mode === m} className={mode === m ? "on" : undefined} onClick={() => setMode(m)}>
            {m === "spell" ? <SealCheck size={15} weight={mode === m ? "fill" : "bold"} /> : <ArrowsLeftRight size={15} weight="bold" />}
            {t(m === "spell" ? "rv.spell" : "rv.compare")}
          </button>
        ))}
      </div>
      {/* Both stay mounted, so switching keeps a check or a comparison in progress. */}
      <div hidden={mode !== "spell"}><SpellView inWord={inWord} onOpenAccount={onOpenAccount} /></div>
      <div hidden={mode !== "compare"}><CompareView inWord={inWord} onOpenAccount={onOpenAccount} /></div>
    </>
  );
}
