import { forwardRef, useRef, useState, type ChangeEvent, type KeyboardEvent } from "react";
import { Menu, MenuItemRadio, MenuList, MenuPopover, MenuTrigger, Tooltip } from "@fluentui/react-components";
import { ArrowUp, CaretDown, CircleNotch, File, FileImage, FilePdf, FileText, Paperclip, Sparkle, X } from "@phosphor-icons/react";
import { useI18n, type MessageKey } from "../../i18n";
import type { ChatContextMode } from "./types";
import { ACCEPT, type Attachment } from "./attachments";

export function AttachmentIcon({ a, size = 14 }: { a: Attachment; size?: number }) {
  if (a.kind === "image") return <FileImage size={size} weight="duotone" />;
  if (a.kind === "pdf") return <FilePdf size={size} weight="duotone" />;
  return /\.(docx?|txt|md|rtf)$/i.test(a.name) ? <FileText size={size} weight="duotone" /> : <File size={size} weight="duotone" />;
}

const WORD_CONTEXT_LABELS: Record<ChatContextMode, MessageKey> = {
  selection: "chat.ctx.selection",
  document: "chat.ctx.document",
  none: "chat.ctx.none",
};

/** In Excel the context is the workbook: the same modes, named for cells. */
const EXCEL_CONTEXT_LABELS: Record<ChatContextMode, MessageKey> = {
  selection: "chat.x.ctx.selection",
  document: "chat.x.ctx.document",
  none: "chat.ctx.none",
};

interface Props {
  /** The add-in runs in Excel. */
  excel?: boolean;
  value: string;
  onChange: (value: string) => void;
  context: ChatContextMode;
  onContextChange: (mode: ChatContextMode) => void;
  canSend: boolean;
  onSend: () => void;
  attachments: readonly Attachment[];
  /** Files being read right now. */
  reading: number;
  onAttach: (files: File[]) => void;
  onRemoveAttachment: (index: number) => void;
}

/** The web app's composer: travelling lime border, icon tile, tool pills and the black "go" button. */
export const Composer = forwardRef<HTMLTextAreaElement, Props>(function Composer(props, ref) {
  const { t } = useI18n();
  const [focus, setFocus] = useState(false);
  const [menuOpen, setMenuOpen] = useState(false);
  const fileRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const CONTEXT_LABELS = props.excel ? EXCEL_CONTEXT_LABELS : WORD_CONTEXT_LABELS;

  const pick = (e: ChangeEvent<HTMLInputElement>) => {
    const files = [...(e.target.files ?? [])];
    e.target.value = ""; // the same file can be picked again
    if (files.length) props.onAttach(files);
  };

  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      if (props.canSend) props.onSend();
    }
  };

  return (
    <div className={`hx-composer ${focus || dragging ? "focus" : ""}`}
      onDragOver={(e) => { if (e.dataTransfer.types.includes("Files")) { e.preventDefault(); setDragging(true); } }}
      onDragLeave={() => setDragging(false)}
      onDrop={(e) => {
        if (!e.dataTransfer.files.length) return;
        e.preventDefault();
        setDragging(false);
        props.onAttach([...e.dataTransfer.files]);
      }}>
      <span className="hx-glow" aria-hidden />
      <div className="hx-composer-in">
        {props.attachments.length || props.reading ? (
          <ul className="hx-files" aria-label={t("chat.files")}>
            {props.attachments.map((a, i) => (
              <li key={`${a.name}-${i}`} className="hx-file">
                <AttachmentIcon a={a} />
                <span className="hx-file-name" title={a.name}>{a.name}</span>
                <button type="button" onClick={() => props.onRemoveAttachment(i)} aria-label={`${t("chat.removeFile")}: ${a.name}`}>
                  <X size={11} weight="bold" />
                </button>
              </li>
            ))}
            {props.reading ? <li className="hx-file reading"><CircleNotch size={13} className="au-spin" />{t("chat.readingFiles")}</li> : null}
          </ul>
        ) : null}
        <div className="hx-field">
          <span className="hx-field-ic" aria-hidden><Sparkle size={19} weight="duotone" /></span>
          <textarea
            ref={ref}
            value={props.value}
            onChange={(e) => props.onChange(e.target.value)}
            onKeyDown={onKeyDown}
            onFocus={() => setFocus(true)}
            onBlur={() => setFocus(false)}
            onPaste={(e) => {
              const files = [...e.clipboardData.files];
              if (files.length) {
                e.preventDefault();
                props.onAttach(files);
              }
            }}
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
            <button type="button" className="icon-btn" onClick={() => fileRef.current?.click()}><Paperclip size={18} /></button>
          </Tooltip>
          <input ref={fileRef} type="file" multiple accept={ACCEPT} hidden onChange={pick} />
          <button type="button" className="hx-go" disabled={!props.canSend} onClick={props.onSend} aria-label={t("chat.send")}>
            <span className="hx-go-label">{t("chat.send")}</span>
            <ArrowUp size={16} weight="bold" />
          </button>
        </div>
      </div>
    </div>
  );
});
