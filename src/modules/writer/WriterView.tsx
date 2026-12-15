import { useState } from "react";
import { Tooltip } from "@fluentui/react-components";
import {
  ArrowLineRight, ArrowsClockwise, ArrowsOutSimple, Article, Check, Copy, FilePlus, FileText, FlagBanner,
  FlagCheckered, GraduationCap, ListDashes, MagicWand, SealCheck, ShieldCheck, Sparkle, TextAUnderline, TextH, TextT,
} from "@phosphor-icons/react";
import type { Icon } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import type { Scope } from "../../types/scope";
import { operationLabelKey, operationNeedsInput, WRITER_GROUPS, type WriterGroup, type WriterOperation } from "./operations";

const OP_ICON: Record<WriterOperation, Icon> = {
  generate: Sparkle, continue: ArrowLineRight, expand: ArrowsOutSimple, summarize: ListDashes,
  rewrite: ArrowsClockwise, academic: GraduationCap, spelling: TextAUnderline, grammar: SealCheck,
  intro: FlagBanner, conclusion: FlagCheckered, annotation: Article, titles: TextH,
};
const GROUP_TONE: Record<WriterGroup, string> = { create: "g-create", edit: "g-edit", fix: "g-fix" };
const QUICK = ["formal", "simple", "short", "list"] as const;
const MAX_INSTRUCTIONS = 1000;

export function WriterView() {
  const { t } = useI18n();
  const { connected } = useBackend();
  const [operation, setOperation] = useState<WriterOperation>("rewrite");
  const [scope, setScope] = useState<Scope>("selection");
  const [instructions, setInstructions] = useState("");

  const needsInput = operationNeedsInput(operation);
  const isGenerate = operation === "generate";
  const canRun = connected && (!isGenerate || instructions.trim().length > 0);
  const OpIcon = OP_ICON[operation];
  const stage3 = t("common.comingInStage", { stage: 3 });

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

        <div className="wr-integrity"><ShieldCheck size={16} weight="fill" /><span>{t("wr.integrity")}</span></div>

        <button type="button" className="tr-go" disabled={!canRun}>
          <Sparkle size={18} weight="fill" />
          {t(operationLabelKey(operation))}
        </button>

        <div className="tr-pane out">
          <div className="tr-out-empty">
            <div className="tr-skel" aria-hidden><i /><i /><i /></div>
            <span>{t("wr.outputEmpty")}</span>
          </div>
          <div className="tr-pane-foot">
            <Tooltip content={stage3} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled><Copy size={13} weight="bold" />{t("common.copy")}</button>
            </Tooltip>
            <Tooltip content={stage3} relationship="description">
              <button type="button" className="tr-chip" disabled aria-disabled><FilePlus size={13} weight="bold" />{t("common.insert")}</button>
            </Tooltip>
          </div>
        </div>
      </section>

      <ConnectionAlert compact />
    </div>
  );
}
