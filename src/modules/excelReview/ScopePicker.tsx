import type { CellScope } from "../../services/office/excelReview";
import { useXr } from "./texts";

/** Which cells a tool works on: the selection, the active sheet or the whole workbook. */
export function ScopePicker({ value, onChange, disabled }: { value: CellScope; onChange: (s: CellScope) => void; disabled?: boolean }) {
  const x = useXr();
  return (
    <div role="radiogroup" style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
      {(["selection", "sheet", "workbook"] as const).map((s) => (
        <button key={s} type="button" role="radio" aria-checked={value === s} disabled={disabled}
          className={value === s ? "btn primary sm" : "tr-chip"} onClick={() => onChange(s)}>
          {x(`scope.${s}`)}
        </button>
      ))}
    </div>
  );
}
