import { useRef, useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import {
  ArrowLineRight, ArrowsClockwise, ArrowsOutSimple, Briefcase, Check, Copy, FilePlus, FileText, FlagBanner,
  ArrowsLeftRight, CircleNotch, FlagCheckered, Feather, ListDashes, MagicWand, SealCheck, ShieldCheck, Sparkle, Stop,
  TextAUnderline, TextH, TextT,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { useAuth } from "../../hooks/useAuth";
import { historyApp, useActivityLog } from "../../services/history/useHistory";
import { writeText } from "../../services/ai/textApi";
import { insertBlocksAfterSelection, readDocumentText, readSelectionText, replaceSelectionText } from "../../services/office/document";
import { copyRich } from "../chat/clipboard";
import { MarkdownView } from "../chat/MarkdownView";
import { parseMarkdown } from "../chat/markdown";
import type { Scope } from "../../types/scope";
import { operationLabelKey, operationNeedsInput, WRITER_GROUPS, type WriterGroup, type WriterOperation } from "./operations";

const OP_ICON: Record<WriterOperation, Icon> = {
  generate: Sparkle, continue: ArrowLineRight, expand: ArrowsOutSimple, summarize: ListDashes,
  rewrite: ArrowsClockwise, formal: Briefcase, simplify: Feather, spelling: TextAUnderline, grammar: SealCheck,
  intro: FlagBanner, conclusion: FlagCheckered, titles: TextH,
};
const GROUP_TONE: Record<WriterGroup, string> = { create: "g-create", edit: "g-edit", fix: "g-fix" };
const QUICK = ["formal", "simple", "short", "list"] as const;
const MAX_INSTRUCTIONS = 1000;
/** Matches the server's limit for /ai/write. */
const MAX_INPUT_CHARS = 30_000;
/** Operations whose result stands in for the selected text. */
const REPLACES: ReadonlySet<WriterOperation> = new Set(["rewrite", "formal", "simplify", "spelling", "grammar", "expand", "summarize"]);

export function WriterView({ inWord = false, onOpenAccount }: { inWord?: boolean; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { connected } = useBackend();
  const { user } = useAuth();
  const log = useActivityLog(historyApp(inWord));
  const describe = useDescribeProblem();
  const [busy, setBusy] = useState(false);
  const [output, setOutput] = useState("");
  const [usedScope, setUsedScope] = useState<Scope | null>(null);
  const [truncated, setTruncated] = useState(false);
  const [note, setNote] = useState<"copied" | "inserted" | "replaced" | null>(null);
  const [problem, setProblem] = useState<Problem>(null);
  const abortRef = useRef<AbortController | null>(null);
  const [operation, setOperation] = useState<WriterOperation>("rewrite");
  const [scope, setScope] = useState<Scope>("selection");
  const [instructions, setInstructions] = useState("");

  const needsInput = operationNeedsInput(operation);
  const isGenerate = operation === "generate";
  const canRun = connected && !busy && (isGenerate ? instructions.trim().length > 0 : inWord);
  const OpIcon = OP_ICON[operation];

  const flash = (n: "copied" | "inserted" | "replaced") => {
    setNote(n);
    window.setTimeout(() => setNote((cur) => (cur === n ? null : cur)), 2200);
  };

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    setNote(null);
    let text: string | undefined;
    if (needsInput) {
      try {
        text = scope === "selection" ? (await readSelectionText()).text : (await readDocumentText(MAX_INPUT_CHARS)).text;
      } catch {
        setProblem({ kind: "error", text: t("ai.err.word") });
        return;
      }
      if (!text.trim()) {
        setProblem({ kind: "error", text: t(scope === "selection" ? "ai.noSelection" : "ai.emptyDoc") });
        return;
      }
      text = text.slice(0, MAX_INPUT_CHARS);
    }
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setBusy(true);
    setOutput("");
    try {
      const res = await writeText({ operation, text, instructions, lang: locale, signal: ctrl.signal });
      setOutput(res.text);
      log({
        kind: "writer", label: t(operationLabelKey(operation)) + (needsInput ? ` · ${t(scope === "selection" ? "common.selection" : "common.document")}` : ""),
        input: isGenerate ? instructions.trim() : [instructions.trim(), text].filter(Boolean).join("\n\n"), output: res.text,
      });
      setTruncated(res.truncated);
      setUsedScope(needsInput ? scope : null);
    } catch (err) {
      if (!ctrl.signal.aborted) setProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setBusy(false);
    }
  };

  const copy = async () => {
    if (await copyRich(output)) flash("copied");
  };
  const insert = async () => {
    try {
      await insertBlocksAfterSelection(parseMarkdown(output));
      flash("inserted");
    } catch {
      setProblem({ kind: "error", text: t("chat.err.insert") });
    }
  };
  const replace = async () => {
    try {
      const ok = await replaceSelectionText(output);
      if (ok) flash("replaced");
      else setProblem({ kind: "error", text: t("ai.noSelection") });
    } catch {
      setProblem({ kind: "error", text: t("ai.err.word") });
    }
  };
  const canReplace = inWord && usedScope === "selection" && REPLACES.has(operation);

  const quickText = (q: (typeof QUICK)[number]) => t(`wr.q.${q}` as MessageKey);
  const hasQuick = (q: (typeof QUICK)[number]) => instructions.includes(quickText(q));
  const toggleQuick = (q: (typeof QUICK)[number]) => {
    const phrase = quickText(q);
    setInstructions((cur) => {
      if (cur.includes(phrase)) return cur.replace(phrase, "").replace(/,\s*,/g, ",").replace(/^[,\s]+|[,\s]+$/g, "");
      const next = cur.trim() ? `${cur.trim().replace(/[,\s]+$/, "")}, ${phrase}` : phrase;
      return next.slice(0, MAX_INSTRUCTIONS);
    });
  };

  return (
    <div className="tr">
      <section className="tr-head">
        <div className="tr-wash" aria-hidden />
        <div className="tr-paper" aria-hidden />
        <span className="wr-orb" aria-hidden><MagicWand size={26} weight="duotone" /></span>
        <span className="tr-greet"><MagicWand size={15} weight="duotone" />{t("wr.eyebrow")}</span>
        <h2 className="tr-title wr-title">{t("wr.title")} <em>{t("wr.titleEm")}</em> {t("wr.titleEnd")}</h2>
        <p className="tr-sub">{t("wr.sub")}</p>
      </section>

      {WRITER_GROUPS.map((g) => (
        <section key={g.id} className={`wr-group ${GROUP_TONE[g.id]}`}>
          <h3 className="wr-group-title">{t(`wr.group.${g.id}` as MessageKey)}<span>{g.ops.length}</span></h3>
          <div className="wr-ops" role="radiogroup" aria-label={t(`wr.group.${g.id}` as MessageKey)}>
            {g.ops.map((op) => {
              const Ic = OP_ICON[op];
              const on = operation === op;
              return (
                <button key={op} type="button" role="radio" aria-checked={on} className={`wr-op${on ? " on" : ""}`}
                  onClick={() => setOperation(op)}>
                  <span className="wr-op-ic"><Ic size={17} weight={on ? "fill" : "duotone"} /></span>
                  <span className="wr-op-text">
                    <span className="wr-op-name">{t(operationLabelKey(op))}</span>
                    <span className="wr-op-desc">{t(`wr.desc.${op}` as MessageKey)}</span>
                  </span>
                  {on ? <span className="wr-op-check"><Check size={11} weight="bold" /></span> : null}
                </button>
              );
            })}
          </div>
        </section>
      ))}

      <section className="tr-card">
        <div className="wr-selected">
          <span className="wr-selected-ic"><OpIcon size={18} weight="fill" /></span>
          <span className="wr-selected-text">
            <span className="tr-lang-cap">{t("wr.selected")}</span>
            <span className="tr-lang-name">{t(operationLabelKey(operation))}</span>
          </span>
          {needsInput ? (
            <div className="tr-seg" role="radiogroup" aria-label={t("common.scope")}>
              {(["selection", "document"] as const).map((s) => (
                <Tooltip key={s} content={t(s === "selection" ? "common.selection" : "common.document")} relationship="label">
                  <button type="button" role="radio" aria-checked={scope === s}
                    className={scope === s ? "on" : undefined} onClick={() => setScope(s)}>
                    {s === "selection" ? <TextT size={14} weight="bold" /> : <FileText size={14} weight="bold" />}
                  </button>
                </Tooltip>
              ))}
            </div>
          ) : null}
        </div>

        <div className="tr-pane in">
          <textarea className="tr-input wr-input" value={instructions} maxLength={MAX_INSTRUCTIONS}
            aria-label={t("wr.instructions")}
            placeholder={isGenerate ? t("wr.topicPlaceholder") : t("wr.instructionsPlaceholder")}
            onChange={(e) => setInstructions(e.target.value)} />
          <div className="wr-quick">
            <span className="wr-quick-label"><Sparkle size={11} weight="fill" />{t("wr.quick")}</span>
            {QUICK.map((q) => (
              <button key={q} type="button" className={`wr-quick-chip${hasQuick(q) ? " on" : ""}`} onClick={() => toggleQuick(q)}>
                {quickText(q)}
              </button>
            ))}
          </div>
          <div className="tr-pane-foot">
            <span className="tr-count">{instructions.length}<i> / {MAX_INSTRUCTIONS}</i></span>
          </div>
        </div>

        {needsInput && !inWord ? <p className="tr-hint">{t("tl.notInWord")}</p> : null}
        {needsInput && inWord ? <p className="tr-hint">{t("wr.inputHint")}</p> : null}
        <div className="wr-integrity"><ShieldCheck size={16} weight="fill" /><span>{t("wr.integrity")}</span></div>

        <AiProblem problem={problem} onOpenAccount={onOpenAccount} />

        {busy ? (
          <button type="button" className="tr-go" onClick={() => abortRef.current?.abort()}>
            <Stop size={18} weight="fill" />{t("tpl.stop")}
          </button>
        ) : (
          <button type="button" className="tr-go" disabled={!canRun} onClick={() => void run()}>
            <Sparkle size={18} weight="fill" />
            {t(operationLabelKey(operation))}
          </button>
        )}

        <div className="tr-pane out">
          {busy ? (
            <div className="tr-out-empty">
              <div className="tr-skel" aria-hidden><i /><i /><i /></div>
              <span><CircleNotch size={13} className="au-spin" /> {t("wr.running")}</span>
            </div>
          ) : output ? (
            <div className="tr-out-text"><MarkdownView text={output} /></div>
          ) : (
            <div className="tr-out-empty">
              <div className="tr-skel" aria-hidden><i /><i /><i /></div>
              <span>{t("wr.outputEmpty")}</span>
            </div>
          )}
          {truncated && output ? <p className="tr-hint">{t("ai.truncated")}</p> : null}
          <div className="tr-pane-foot">
            {note ? <span className="tr-note"><Check size={13} weight="bold" />{t(note === "copied" ? "ai.copied" : note === "inserted" ? "ai.inserted" : "ai.replaced")}</span> : null}
            <button type="button" className="tr-chip" disabled={!output || busy} onClick={() => void copy()}><Copy size={13} weight="bold" />{t("common.copy")}</button>
            {canReplace ? (
              <button type="button" className="tr-chip" disabled={!output || busy} onClick={() => void replace()}><ArrowsLeftRight size={13} weight="bold" />{t("common.replace")}</button>
            ) : null}
            <Tooltip content={inWord ? t("common.insert") : t("tl.notInWord")} relationship="description">
              <button type="button" className="tr-chip" disabled={!output || busy || !inWord} onClick={() => void insert()}><FilePlus size={13} weight="bold" />{t("common.insert")}</button>
            </Tooltip>
          </div>
        </div>
      </section>

      <ConnectionAlert compact />
    </div>
  );
}
