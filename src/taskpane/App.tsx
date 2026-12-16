import { useState } from "react";
import { Header } from "../components/Header";
import { NavBar } from "../components/NavBar";
import { useOfficeHost } from "../hooks/useOfficeHost";
import { viewsFor, type View } from "../types/navigation";
import { ExcelReviewView } from "../modules/excelReview/ExcelReviewView";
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
  // Word views use the Word API: in Excel they run as outside Office (they offer copying, not inserting).
  const inWord = host?.app === "word";
  const inExcel = host?.app === "excel";
  const openAccount = navigate && (() => navigate("account"));
  switch (view) {
    case "chat": return <ChatView inWord={inWord} inExcel={inExcel} onOpenAccount={openAccount} />;
    case "translate": return <TranslationView inWord={inWord} onOpenAccount={openAccount} />;
    case "translit": return <TransliterationView host={inExcel ? null : host} />;
    case "templates": return <TemplatesView inWord={inWord} onOpenAccount={openAccount} />;
    case "spell": return inExcel ? <ExcelReviewView onOpenAccount={openAccount} /> : <ReviewView inWord={inWord} onOpenAccount={openAccount} />;
    case "writer": return <WriterView inWord={inWord} onOpenAccount={openAccount} />;
    case "format": return <FormattingView inWord={inWord} />;
    case "settings": return <SettingsView host={host} />;
    case "account": return <AccountView />;
  }
}

export function App({ initialView = "chat" }: { initialView?: View }) {
  const host = useOfficeHost();
  const [view, setView] = useState<View>(initialView);
  return (
    <AutoConvertProvider inWord={host?.app === "word"}>
      <div className="qa-app">
        <div className="qa-top">
          <Header host={host} active={view} onOpen={(v) => setView((cur) => (cur === v ? "chat" : v))} />
          <NavBar active={view} onSelect={setView} views={viewsFor(host?.app)} />
        </div>
        <main className="qa-main">{renderView(view, host, setView)}</main>
      </div>
    </AutoConvertProvider>
  );
}
