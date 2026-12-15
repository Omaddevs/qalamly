import { useState } from "react";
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
import { AutoConvertProvider } from "../hooks/useAutoConvert";

export function renderView(view: View, host: HostInfo | null) {
  switch (view) {
    case "chat": return <ChatView />;
    case "translate": return <TranslationView />;
    case "translit": return <TransliterationView host={host} />;
    case "templates": return <TemplatesView />;
    case "writer": return <WriterView />;
    case "format": return <FormattingView />;
    case "settings": return <SettingsView host={host} />;
    case "account": return <AccountView />;
  }
}

export function App({ initialView = "chat" }: { initialView?: View }) {
  const host = useOfficeHost();
  const [view, setView] = useState<View>(initialView);
  return (
    <AutoConvertProvider inWord={!!host?.inOffice}>
      <div className="qa-app">
        <div className="qa-top">
          <Header host={host} active={view} onOpen={(v) => setView((cur) => (cur === v ? "chat" : v))} />
          <NavBar active={view} onSelect={setView} />
        </div>
        <main className="qa-main">{renderView(view, host)}</main>
      </div>
    </AutoConvertProvider>
  );
}
