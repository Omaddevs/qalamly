import { createContext, useContext, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { SCRIPTS, type Script } from "../modules/transliteration/alifbo";
import type { FromScript } from "../modules/transliteration/plan";
import { startAutoConvert, type AutoConvertEngine } from "../services/office/autoConvert";

const KEY = "qalam.tl.auto";

interface Saved {
  enabled: boolean;
  from: FromScript;
  to: Script;
}

const DEFAULTS: Saved = { enabled: false, from: "auto", to: "new" };

const isScript = (v: unknown): v is Script => SCRIPTS.includes(v as Script);

function load(): Saved {
  try {
    const raw = JSON.parse(globalThis.localStorage?.getItem(KEY) ?? "null") as Partial<Saved> | null;
    if (!raw) return DEFAULTS;
    return {
      enabled: raw.enabled === true,
      from: raw.from === "auto" || isScript(raw.from) ? raw.from : DEFAULTS.from,
      to: isScript(raw.to) ? raw.to : DEFAULTS.to,
    };
  } catch {
    return DEFAULTS;
  }
}

export interface AutoConvertValue extends Saved {
  /** Words converted while typing since auto-convert was turned on. */
  count: number;
  /** Whether the engine is actually watching Word right now. */
  live: boolean;
  setEnabled(on: boolean): void;
  setFrom(from: FromScript): void;
  setTo(to: Script): void;
}

const noop = () => {};
const Ctx = createContext<AutoConvertValue>({ ...DEFAULTS, count: 0, live: false, setEnabled: noop, setFrom: noop, setTo: noop });

/**
 * Owns the Kirill ↔ Lotin script choice and the auto-convert engine. Lives at the app root so
 * typing keeps converting while the user is on another tab of the pane.
 */
export function AutoConvertProvider({ inWord, children }: { inWord: boolean; children: ReactNode }) {
  const [saved, setSaved] = useState<Saved>(load);
  const [count, setCount] = useState(0);
  const engine = useRef<AutoConvertEngine | null>(null);
  const live = saved.enabled && inWord;

  useEffect(() => {
    try {
      globalThis.localStorage?.setItem(KEY, JSON.stringify(saved));
    } catch {
      // storage can be unavailable in some Office webviews; the choice then lasts for the session
    }
  }, [saved]);

  useEffect(() => {
    if (!live) return;
    setCount(0);
    const e = startAutoConvert({ from: saved.from, to: saved.to, onConverted: (n) => setCount((c) => c + n) });
    engine.current = e;
    return () => {
      e.stop();
      engine.current = null;
    };
    // Script changes are passed to the running engine below, without restarting it.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [live]);

  useEffect(() => {
    engine.current?.setScripts(saved.from, saved.to);
  }, [saved.from, saved.to]);

  const value = useMemo<AutoConvertValue>(() => ({
    ...saved,
    count,
    live,
    setEnabled: (enabled) => setSaved((s) => ({ ...s, enabled })),
    setFrom: (from) => setSaved((s) => ({ ...s, from })),
    setTo: (to) => setSaved((s) => ({ ...s, to })),
  }), [saved, count, live]);

  return <Ctx.Provider value={value}>{children}</Ctx.Provider>;
}

export const useAutoConvert = () => useContext(Ctx);
