import { useState } from "react";
import { makeStyles, tokens } from "@fluentui/react-components";
import { Header } from "../components/Header";
import { NavBar } from "../components/NavBar";
import { useOfficeHost } from "../hooks/useOfficeHost";
import type { View } from "../types/navigation";
import { ChatView } from "../modules/chat/ChatView";
import { TranslationView } from "../modules/translation/TranslationView";
import { TransliterationView } from "../modules/transliteration/TransliterationView";
import { TemplatesView } from "../modules/templates/TemplatesView";
import { WriterView } from "../modules/writer/WriterView";
import { FormattingView } from "../modules/formatting/FormattingView";
import { SettingsView } from "../modules/settings/SettingsView";
import { AccountView } from "../modules/account/AccountView";
import type { HostInfo } from "../services/office/officeHost";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", height: "100%", backgroundColor: tokens.colorNeutralBackground1 },
  top: { flexShrink: 0, zIndex: 1 },
  content: { flexGrow: 1, overflowY: "auto" },
});

export function renderView(view: View, host: HostInfo | null) {
  switch (view) {
    case "chat": return <ChatView />;
    case "translate": return <TranslationView />;
    case "translit": return <TransliterationView />;
    case "templates": return <TemplatesView />;
    case "writer": return <WriterView />;
    case "format": return <FormattingView />;
    case "settings": return <SettingsView host={host} />;
    case "account": return <AccountView />;
  }
}

export function App({ initialView = "chat" }: { initialView?: View }) {
  const styles = useStyles();
  const host = useOfficeHost();
  const [view, setView] = useState<View>(initialView);
  return (
    <div className={styles.root}>
      <div className={styles.top}>
        <Header host={host} active={view} onOpen={(v) => setView((cur) => (cur === v ? "chat" : v))} />
        <NavBar active={view} onSelect={setView} />
      </div>
      <main className={styles.content}>{renderView(view, host)}</main>
    </div>
  );
}
