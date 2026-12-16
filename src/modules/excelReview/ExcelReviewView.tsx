import { useState } from "react";
import { ArrowsLeftRight, SealCheck, TextAa } from "@phosphor-icons/react";
import { ExcelSpellView } from "./ExcelSpellView";
import { ExcelCompareView } from "./ExcelCompareView";
import { ExcelTranslitView } from "./ExcelTranslitView";
import { useXr } from "./texts";

type Mode = "spell" | "compare" | "translit";
const ICON = { spell: SealCheck, compare: ArrowsLeftRight, translit: TextAa } as const;

/** The Review tab in Excel: spelling of text cells, comparing sheets, and Cyrillic ↔ Latin for cells. */
export function ExcelReviewView({ onOpenAccount }: { onOpenAccount?: () => void }) {
  const x = useXr();
  const [mode, setMode] = useState<Mode>("spell");
  return (
    <>
      <div className="rv-modes" role="tablist">
        {(["spell", "compare", "translit"] as const).map((m) => {
          const Ic = ICON[m];
          return (
            <button key={m} type="button" role="tab" aria-selected={mode === m} className={mode === m ? "on" : undefined} onClick={() => setMode(m)}>
              <Ic size={15} weight={mode === m ? "fill" : "bold"} />{x(`mode.${m}`)}
            </button>
          );
        })}
      </div>
      {/* All stay mounted, so switching keeps a check or a comparison in progress. */}
      <div hidden={mode !== "spell"}><ExcelSpellView onOpenAccount={onOpenAccount} /></div>
      <div hidden={mode !== "compare"}><ExcelCompareView onOpenAccount={onOpenAccount} /></div>
      <div hidden={mode !== "translit"}><ExcelTranslitView /></div>
    </>
  );
}
