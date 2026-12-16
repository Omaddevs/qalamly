import { useCallback, useEffect, useState } from "react";
import { useAuth } from "../../hooks/useAuth";
import { onHistoryChange, recordActivity, type ActivityRecord, type HistoryApp } from "./store";

/** The history's app for a view: Excel, Word, or the plain browser. */
export const historyApp = (inWord?: boolean, inExcel?: boolean): HistoryApp => (inExcel ? "excel" : inWord ? "word" : "web");

/** Whose history: the signed-in account, else this device's guest history. */
export function useHistoryOwner(): string {
  const { user } = useAuth();
  return user?.id ?? "guest";
}

/** Records what a tool did, for the history's "Actions" list. Never throws. */
export function useActivityLog(app: HistoryApp) {
  const owner = useHistoryOwner();
  return useCallback(
    (entry: Omit<ActivityRecord, "id" | "at" | "owner" | "app">) => void recordActivity({ ...entry, owner, app }),
    [owner, app],
  );
}

/** Loads something from the history and loads it again whenever the history changes. */
export function useHistoryList<T>(load: () => Promise<T[]>, deps: readonly unknown[]): { items: T[]; ready: boolean } {
  const [state, setState] = useState<{ items: T[]; ready: boolean }>({ items: [], ready: false });
  useEffect(() => {
    let alive = true;
    const refresh = () => void load().then((items) => alive && setState({ items, ready: true })).catch(() => alive && setState({ items: [], ready: true }));
    refresh();
    const off = onHistoryChange(refresh);
    return () => {
      alive = false;
      off();
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, deps);
  return state;
}
