import { ExpiryNotice } from "../components/ExpiryNotice";
import { PaymentNotice } from "../components/PaymentNotice";
import { InboxToast } from "../components/InboxToast";
import { InboxProvider, type InboxTab } from "../hooks/useInbox";
import { InboxView } from "../modules/inbox/InboxView";
import { useEffect, useState } from "react";
import { Header } from "../components/Header";
import { NavBar } from "../components/NavBar";
import { useOfficeHost } from "../hooks/useOfficeHost";
import { homeView, viewsFor, type View } from "../types/navigation";
import { SlidesView } from "../modules/slides/SlidesView";
import { ExcelReviewView } from "../modules/excelReview/ExcelReviewView";
import { FormulasView } from "../modules/excelKit/FormulasView";
import { ExcelFormatView } from "../modules/excelKit/ExcelFormatView";
import { ExcelTemplatesView } from "../modules/excelKit/ExcelTemplatesView";
import { ExcelTranslateView } from "../modules/excelKit/ExcelTranslateView";
import { ChatView } from "../modules/chat/ChatView";
import { HistoryView } from "../modules/history/HistoryView";
import { TranslationView } from "../modules/translation/TranslationView";
import { TransliterationView } from "../modules/transliteration/TransliterationView";
import { TemplatesView } from "../modules/templates/TemplatesView";
import { WriterView } from "../modules/writer/WriterView";
import { ReviewView } from "../modules/compare/ReviewView";
import { FormattingView } from "../modules/formatting/FormattingView";
import { SettingsView } from "../modules/settings/SettingsView";
import { AccountView } from "../modules/account/AccountView";
import { DonateView } from "../modules/donate/DonateView";
import type { HostInfo } from "../services/office/officeHost";
import { AutoConvertProvider } from "../hooks/useAutoConvert";
import { useAuth } from "../hooks/useAuth";
import { useI18n } from "../i18n";
import { useHistorySyncEngine } from "../services/history/sync";

export function renderView(view: View, host: HostInfo | null, navigate?: (view: View) => void) {
  // Word views use the Word API: in Excel they run as outside Office (they offer copying, not inserting).
  const inWord = host?.app === "word";
  const inExcel = host?.app === "excel";
  const openAccount = navigate && (() => navigate("account"));
  switch (view) {
    case "chat": return <ChatView inWord={inWord} inExcel={inExcel} onOpenAccount={openAccount} onOpenHistory={navigate && (() => navigate("history"))} />;
    case "history": return <HistoryView inWord={inWord} inExcel={inExcel} onOpenAccount={openAccount} onOpenChat={() => navigate?.("chat")} />;
    case "formulas": return <FormulasView onOpenAccount={openAccount} />;
    case "slides": return <SlidesView inPowerPoint={host?.app === "powerpoint"} onOpenAccount={openAccount} />;
    case "translate": return inExcel ? <ExcelTranslateView onOpenAccount={openAccount} /> : <TranslationView inWord={inWord} onOpenAccount={openAccount} />;
    case "translit": return <TransliterationView host={inExcel ? null : host} />;
    case "templates": return inExcel ? <ExcelTemplatesView /> : <TemplatesView inWord={inWord} onOpenAccount={openAccount} />;
    case "spell": return inExcel ? <ExcelReviewView onOpenAccount={openAccount} /> : <ReviewView inWord={inWord} onOpenAccount={openAccount} />;
    case "writer": return <WriterView inWord={inWord} onOpenAccount={openAccount} />;
    case "format": return inExcel ? <ExcelFormatView /> : <FormattingView inWord={inWord} />;
    case "settings": return <SettingsView host={host} />;
    case "account": return <AccountView />;
    case "donate": return <DonateView onOpenAccount={openAccount} />;
    case "inbox": return <InboxView tab="notes" onTab={() => {}} onOpenAccount={openAccount} />;
  }
}

export function App({ initialView = "chat" }: { initialView?: View }) {
  const host = useOfficeHost();
  const [view, setView] = useState<View>(initialView);
  const [inboxTab, setInboxTab] = useState<InboxTab>("notes");
  const { user, removed } = useAuth();
  const { locale } = useI18n();
  const home = homeView(host?.app);
  // PowerPoint opens on its presentation builder, once Office has said where the pane runs.
  useEffect(() => {
    if (host?.app === "powerpoint") setView((v) => (v === "chat" ? "slides" : v));
  }, [host?.app]);
  // Signed out because the account was opened on another device: show why, on the sign-in page.
  useEffect(() => {
    if (removed) setView("account");
  }, [removed]);
  useHistorySyncEngine(user?.id ?? null, locale);
  const openInbox = (tab: InboxTab) => {
    setInboxTab(tab);
    setView("inbox");
  };
  return (
    <InboxProvider>
      <AutoConvertProvider inWord={host?.app === "word"}>
        <div className="qa-app">
          <div className="qa-top">
            <Header host={host} active={view} onOpen={(v) => setView((cur) => (cur === v ? home : v))} />
            <NavBar active={view} onSelect={setView} views={viewsFor(host?.app)} />
          </div>
          <main className="qa-main">
            <PaymentNotice onOpenAccount={() => setView("account")} />
            <ExpiryNotice onOpenAccount={() => setView("account")} />
            {view !== "inbox" && <InboxToast onOpen={openInbox} />}
            {view === "inbox"
              ? <InboxView tab={inboxTab} onTab={setInboxTab} onOpenAccount={() => setView("account")} />
              : renderView(view, host, setView)}
          </main>
        </div>
      </AutoConvertProvider>
    </InboxProvider>
  );
}
