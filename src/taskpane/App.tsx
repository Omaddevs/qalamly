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
import { ReviewView } from "../modules/compare/ReviewView";
import { FormattingView } from "../modules/formatting/FormattingView";
import { SettingsView } from "../modules/settings/SettingsView";
import { AccountView } from "../modules/account/AccountView";
import type { HostInfo } from "../services/office/officeHost";
import { AutoConvertProvider } from "../hooks/useAutoConvert";

export function renderView(view: View, host: HostInfo | null, navigate?: (view: View) => void) {
  switch (view) {
    case "chat": return <ChatView inWord={!!host?.inOffice} onOpenAccount={navigate && (() => navigate("account"))} />;
    case "translate": return <TranslationView inWord={!!host?.inOffice} onOpenAccount={navigate && (() => navigate("account"))} />;
    case "translit": return <TransliterationView host={host} />;
    case "templates": return <TemplatesView inWord={!!host?.inOffice} onOpenAccount={navigate && (() => navigate("account"))} />;
    case "spell": return <ReviewView inWord={!!host?.inOffice} onOpenAccount={navigate && (() => navigate("account"))} />;
    case "writer": return <WriterView inWord={!!host?.inOffice} onOpenAccount={navigate && (() => navigate("account"))} />;
    case "format": return <FormattingView inWord={!!host?.inOffice} />;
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
        <main className="qa-main">{renderView(view, host, setView)}</main>
      </div>
    </AutoConvertProvider>
  );
}
