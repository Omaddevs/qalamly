import { forwardRef, type KeyboardEvent } from "react";
import { shorthands, makeStyles, Menu, MenuItemRadio, MenuList, MenuPopover, MenuTrigger, Tooltip } from "@fluentui/react-components";
import { Attach20Regular, ChevronDown16Regular, DocumentText20Regular, Send20Regular } from "@fluentui/react-icons";
import { useI18n, type MessageKey } from "../../i18n";
import { IconButton } from "../../components/IconButton";
import { palette } from "../../styles/palette";
import type { ChatContextMode } from "./types";

const CONTEXT_LABELS: Record<ChatContextMode, MessageKey> = {
  selection: "chat.ctx.selection",
  document: "chat.ctx.document",
  none: "chat.ctx.none",
};

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "10px",
    padding: "10px",
    borderRadius: "20px",
    border: `1px solid ${palette.border}`,
    backgroundColor: palette.surface,
    boxShadow: "0 8px 28px rgba(16, 24, 40, 0.07)",
  },
  input: {
    width: "100%",
    minHeight: "76px",
    maxHeight: "220px",
    padding: "12px 14px",
    borderRadius: "14px",
    border: `1px solid ${palette.border}`,
    fontFamily: "inherit",
    fontSize: "14px",
    lineHeight: 1.45,
    color: palette.text,
    resize: "vertical",
    outline: "none",
    "::placeholder": { color: "#9CA3AF" },
    ":focus": { ...shorthands.borderColor(palette.limeStrong), boxShadow: `0 0 0 3px ${palette.limeSoft}` },
  },
  row: { display: "flex", alignItems: "center", gap: "8px", "@media (max-width: 400px)": { gap: "6px" } },
  context: {
    display: "inline-flex",
    alignItems: "center",
    gap: "8px",
    height: "38px",
    minWidth: 0,
    padding: "0 10px 0 12px",
    borderRadius: "12px",
    border: `1px solid ${palette.border}`,
    backgroundColor: palette.surface,
    color: palette.text,
    fontFamily: "inherit",
    fontSize: "13.5px",
    fontWeight: 500,
    whiteSpace: "nowrap",
    cursor: "pointer",
    ":hover": { backgroundColor: palette.surfaceAlt },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "2px" },
    "@media (max-width: 400px)": { gap: "6px", padding: "0 8px 0 10px", fontSize: "13px" },
  },
  contextLabel: { overflow: "hidden", textOverflow: "ellipsis" },
  spacer: { flexGrow: 1 },
  send: {
    display: "inline-flex",
    alignItems: "center",
    gap: "8px",
    height: "40px",
    padding: "0 16px",
    flexShrink: 0,
    borderRadius: "12px",
    border: "none",
    backgroundColor: palette.lime,
    color: palette.onLime,
    fontFamily: "inherit",
    fontSize: "14.5px",
    fontWeight: 600,
    cursor: "pointer",
    transitionProperty: "background-color, opacity",
    transitionDuration: "120ms",
    ":hover": { backgroundColor: palette.limeHover },
    ":active": { backgroundColor: palette.limePressed },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "2px" },
    ":disabled": { cursor: "not-allowed", opacity: 0.6 },
    "@media (max-width: 400px)": { padding: "0 14px" },
  },
  sendIcon: { "@media (max-width: 400px)": { display: "none" } },
});

interface Props {
  value: string;
  onChange: (value: string) => void;
  context: ChatContextMode;
  onContextChange: (mode: ChatContextMode) => void;
  canSend: boolean;
  onSend: () => void;
}

export const Composer = forwardRef<HTMLTextAreaElement, Props>(function Composer(props, ref) {
  const s = useStyles();
  const { t } = useI18n();

  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      if (props.canSend) props.onSend();
    }
  };

  return (
    <div className={s.root}>
      <textarea
        ref={ref}
        className={s.input}
        value={props.value}
        onChange={(e) => props.onChange(e.target.value)}
        onKeyDown={onKeyDown}
        placeholder={t("chat.inputPlaceholder")}
        aria-label={t("chat.inputPlaceholder")}
        maxLength={4000}
        rows={3}
      />
      <div className={s.row}>
        <Menu
          checkedValues={{ context: [props.context] }}
          onCheckedValueChange={(_, d) => d.checkedItems[0] && props.onContextChange(d.checkedItems[0] as ChatContextMode)}
        >
          <MenuTrigger disableButtonEnhancement>
            <button type="button" className={s.context} aria-label={`${t("chat.ctx.label")}: ${t(CONTEXT_LABELS[props.context])}`}>
              <DocumentText20Regular aria-hidden />
              <span className={s.contextLabel}>{t(CONTEXT_LABELS[props.context])}</span>
              <ChevronDown16Regular aria-hidden />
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
          <IconButton icon={<Attach20Regular />} disabled />
        </Tooltip>
        <div className={s.spacer} />
        <button type="button" className={s.send} disabled={!props.canSend} onClick={props.onSend}>
          <Send20Regular className={s.sendIcon} aria-hidden />
          {t("chat.send")}
        </button>
      </div>
    </div>
  );
});
