import type { ReactNode } from "react";
import { makeStyles } from "@fluentui/react-components";

const useStyles = makeStyles({
  root: { display: "flex", flexWrap: "wrap", gap: "8px" },
});

export function ActionBar({ children }: { children: ReactNode }) {
  return <div className={useStyles().root}>{children}</div>;
}
