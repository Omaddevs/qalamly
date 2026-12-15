import { useRef, useState } from "react";
import { Body1, Button, makeStyles, mergeClasses, shorthands, Tooltip } from "@fluentui/react-components";
import { Copy20Regular, Delete20Regular, DocumentAdd20Regular } from "@fluentui/react-icons";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { palette } from "../../styles/palette";
import { ChatHero } from "./ChatHero";
import { Composer } from "./Composer";
import { SUGGESTIONS } from "./suggestions";
import type { ChatContextMode, ChatMessage } from "./types";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", minHeight: "100%" },
  body: { display: "flex", flexDirection: "column", gap: "18px", padding: "0 16px 16px", flexGrow: 1 },
  sectionTitle: { margin: "4px 0 0", fontSize: "17px", fontWeight: 700, letterSpacing: "-0.2px", color: palette.text },
  grid: { display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: "10px" },
  card: {
    display: "flex",
    alignItems: "center",
    gap: "12px",
    minHeight: "62px",
    padding: "10px 12px",
    borderRadius: "14px",
    border: `1px solid ${palette.border}`,
    backgroundColor: palette.surface,
    boxShadow: "0 1px 2px rgba(16, 24, 40, 0.03)",
    color: palette.text,
    fontFamily: "inherit",
    fontSize: "14px",
    lineHeight: 1.3,
    fontWeight: 500,
    textAlign: "left",
    cursor: "pointer",
    transitionProperty: "background-color, border-color, transform",
    transitionDuration: "150ms",
    ":hover": { backgroundColor: palette.limeSofter, ...shorthands.borderColor(palette.limeLine) },
    ":active": { transform: "scale(0.99)" },
    ":focus-visible": { outline: `2px solid ${palette.green}`, outlineOffset: "2px" },
  },
  cardIcon: { fontSize: "24px", color: palette.green, flexShrink: 0 },
  messages: { display: "flex", flexDirection: "column", gap: "10px", paddingTop: "16px" },
  bubble: { padding: "9px 13px", borderRadius: "16px", whiteSpace: "pre-wrap", wordBreak: "break-word" },
  user: { alignSelf: "flex-end", maxWidth: "85%", backgroundColor: palette.limeSoft },
  assistant: { alignSelf: "flex-start", maxWidth: "95%", backgroundColor: palette.surfaceAlt, border: `1px solid ${palette.border}` },
  bubbleActions: { display: "flex", gap: "2px", marginTop: "4px" },
  clear: { alignSelf: "flex-end" },
  composerDock: {
    position: "sticky",
    bottom: 0,
    padding: "10px 12px 12px",
    backgroundImage: "linear-gradient(rgba(255,255,255,0), #fff 28%)",
  },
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

  return (
    <div className={s.root}>
      {messages.length === 0 && <ChatHero />}
      <div className={s.body}>
        <ConnectionAlert />
        {messages.length === 0 ? (
          <>
            <h3 className={s.sectionTitle}>{t("chat.suggestTitle")}</h3>
            <div className={s.grid}>
              {SUGGESTIONS.map(({ id, icon: Icon, label }) => (
                <button key={id} type="button" className={s.card} onClick={() => applySuggestion(t(label))}>
                  <Icon className={s.cardIcon} aria-hidden />
                  {t(label)}
                </button>
              ))}
            </div>
          </>
        ) : (
          <div className={s.messages} role="log" aria-live="polite">
            <Button className={s.clear} size="small" appearance="subtle" icon={<Delete20Regular />} onClick={() => setMessages([])}>
              {t("chat.clear")}
            </Button>
            {messages.map((m) => (
              <div key={m.id} className={mergeClasses(s.bubble, m.role === "user" ? s.user : s.assistant)}>
                <Body1>{m.text}</Body1>
                {m.role === "assistant" && (
                  <div className={s.bubbleActions}>
                    <Tooltip content={t("common.copy")} relationship="label">
                      <Button size="small" appearance="subtle" icon={<Copy20Regular />}
                        onClick={() => void navigator.clipboard?.writeText(m.text)} />
                    </Tooltip>
                    <Tooltip content={t("common.insert")} relationship="label">
                      <Button size="small" appearance="subtle" icon={<DocumentAdd20Regular />} disabled />
                    </Tooltip>
                  </div>
                )}
              </div>
            ))}
          </div>
        )}
      </div>
      <div className={s.composerDock}>
        <Composer
          ref={inputRef}
          value={input}
          onChange={setInput}
          context={context}
          onContextChange={setContext}
          canSend={canSend}
          onSend={() => { /* stage 7: send to backend */ }}
        />
      </div>
    </div>
  );
}
