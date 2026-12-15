import { useRef, useState, type CSSProperties } from "react";
import { Body1, Button, makeStyles, mergeClasses, Tooltip } from "@fluentui/react-components";
import { Copy, FilePlus, ShieldCheck, Student, TextAa, Trash } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { ChatHero } from "./ChatHero";
import { Composer } from "./Composer";
import { SUGGESTIONS } from "./suggestions";
import type { ChatContextMode, ChatMessage } from "./types";

const useStyles = makeStyles({
  messages: { display: "flex", flexDirection: "column", gap: "10px" },
  bubble: { padding: "9px 13px", borderRadius: "16px", whiteSpace: "pre-wrap", wordBreak: "break-word" },
  user: { alignSelf: "flex-end", maxWidth: "85%", backgroundColor: "#f4fcdb" },
  assistant: { alignSelf: "flex-start", maxWidth: "95%", backgroundColor: "#fff", border: "1px solid #e6e8ec" },
  bubbleActions: { display: "flex", gap: "2px", marginTop: "4px" },
  clear: { alignSelf: "flex-end" },
});

export function ChatView() {
  const s = useStyles();
  const { t } = useI18n();
  const { connected } = useBackend();
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [input, setInput] = useState("");
  const [context, setContext] = useState<ChatContextMode>("selection");

  // Sending is wired to the backend in stage 7. Until then nothing is sent and no reply is invented.
  const canSend = connected && input.trim().length > 0;
  const applySuggestion = (text: string) => {
    setInput(text);
    inputRef.current?.focus();
  };

  const composer = (
    <Composer ref={inputRef} value={input} onChange={setInput} context={context}
      onContextChange={setContext} canSend={canSend} onSend={() => { /* stage 7: send to backend */ }} />
  );

  if (messages.length > 0) {
    return (
      <div className="qa-chat">
        <div className="qa-chat-body">
          <div className={s.messages} role="log" aria-live="polite">
            <Button className={s.clear} size="small" appearance="subtle" icon={<Trash size={16} />} onClick={() => setMessages([])}>
              {t("chat.clear")}
            </Button>
            {messages.map((m) => (
              <div key={m.id} className={mergeClasses(s.bubble, m.role === "user" ? s.user : s.assistant)}>
                <Body1>{m.text}</Body1>
                {m.role === "assistant" && (
                  <div className={s.bubbleActions}>
                    <Tooltip content={t("common.copy")} relationship="label">
                      <button type="button" className="icon-btn" onClick={() => void navigator.clipboard?.writeText(m.text)}><Copy size={17} /></button>
                    </Tooltip>
                    <Tooltip content={t("common.insert")} relationship="label">
                      <button type="button" className="icon-btn" disabled><FilePlus size={17} /></button>
                    </Tooltip>
                  </div>
                )}
              </div>
            ))}
          </div>
          <ConnectionAlert />
          {composer}
        </div>
      </div>
    );
  }

  return (
    <div className="qa-chat">
      <ChatHero>
        <div style={{ width: "100%", marginTop: 20 }}>{composer}</div>
        <div className="hx-below">
          <div className="hx-chips">
            {SUGGESTIONS.map(({ id, color, label }, i) => (
              <button key={id} type="button" className="hx-chip" style={{ "--i": i } as CSSProperties} onClick={() => applySuggestion(t(label))}>
                <span className="hx-chip-dot" style={{ background: color }} />
                {t(label)}
              </button>
            ))}
          </div>
        </div>
        <ul className="hx-trust">
          <li><ShieldCheck size={15} weight="duotone" />{t("chat.trust.confirm")}</li>
          <li><Student size={15} weight="duotone" />{t("chat.trust.academic")}</li>
          <li><TextAa size={15} weight="duotone" />{t("chat.trust.alphabet")}</li>
        </ul>
      </ChatHero>
      <div className="qa-chat-body">
        <ConnectionAlert />
      </div>
    </div>
  );
}
