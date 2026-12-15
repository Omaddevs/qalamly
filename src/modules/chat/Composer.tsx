import { forwardRef, useState, type KeyboardEvent } from "react";
import { Menu, MenuItemRadio, MenuList, MenuPopover, MenuTrigger, Tooltip } from "@fluentui/react-components";
import { ArrowUp, CaretDown, FileText, Paperclip, Sparkle } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import type { ChatContextMode } from "./types";

const CONTEXT_LABELS: Record<ChatContextMode, MessageKey> = {
  selection: "chat.ctx.selection",
  document: "chat.ctx.document",
  none: "chat.ctx.none",
};

interface Props {
  value: string;
  onChange: (value: string) => void;
  context: ChatContextMode;
  onContextChange: (mode: ChatContextMode) => void;
  canSend: boolean;
  onSend: () => void;
}

/** The web app's composer: travelling lime border, icon tile, tool pills and the black "go" button. */
export const Composer = forwardRef<HTMLTextAreaElement, Props>(function Composer(props, ref) {
  const { t } = useI18n();
  const [focus, setFocus] = useState(false);
  const [menuOpen, setMenuOpen] = useState(false);

  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      if (props.canSend) props.onSend();
    }
  };

  return (
    <div className={`hx-composer ${focus ? "focus" : ""}`}>
      <span className="hx-glow" aria-hidden />
      <div className="hx-composer-in">
        <div className="hx-field">
          <span className="hx-field-ic" aria-hidden><Sparkle size={19} weight="duotone" /></span>
          <textarea
            ref={ref}
            value={props.value}
            onChange={(e) => props.onChange(e.target.value)}
            onKeyDown={onKeyDown}
            onFocus={() => setFocus(true)}
            onBlur={() => setFocus(false)}
            placeholder={t("chat.inputPlaceholder")}
            aria-label={t("chat.inputPlaceholder")}
            maxLength={4000}
            rows={3}
          />
        </div>
        <div className="hx-tools">
          <Menu
            open={menuOpen}
            onOpenChange={(_, d) => setMenuOpen(d.open)}
            checkedValues={{ context: [props.context] }}
            onCheckedValueChange={(_, d) => d.checkedItems[0] && props.onContextChange(d.checkedItems[0] as ChatContextMode)}
          >
            <MenuTrigger disableButtonEnhancement>
              <button type="button" className={`hx-pill ${menuOpen ? "open" : ""}`}
                aria-label={`${t("chat.ctx.label")}: ${t(CONTEXT_LABELS[props.context])}`}>
                <span className="hx-pill-ic"><FileText size={16} weight="duotone" /></span>
                <span className="hx-pill-label">{t(CONTEXT_LABELS[props.context])}</span>
                <CaretDown size={12} weight="bold" className="hx-pill-caret" />
              </button>
            </MenuTrigger>
            <MenuPopover>
              <MenuList>
                {(Object.keys(CONTEXT_LABELS) as ChatContextMode[]).map((mode) => (
                  <MenuItemRadio key={mode} name="context" value={mode}>{t(CONTEXT_LABELS[mode])}</MenuItemRadio>
                ))}
              </MenuList>
            </MenuPopover>
          </Menu>
          <Tooltip content={t("chat.attach")} relationship="label">
            <button type="button" className="icon-btn" disabled><Paperclip size={18} /></button>
          </Tooltip>
          <button type="button" className="hx-go" disabled={!props.canSend} onClick={props.onSend} aria-label={t("chat.send")}>
            <span className="hx-go-label">{t("chat.send")}</span>
            <ArrowUp size={16} weight="bold" />
          </button>
        </div>
      </div>
    </div>
  );
});
