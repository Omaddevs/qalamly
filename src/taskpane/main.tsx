import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider } from "@fluentui/react-components";
import { App } from "./App";
import { I18nProvider } from "../i18n";
import { BackendProvider } from "../hooks/useBackend";
import { AuthProvider } from "../hooks/useAuth";
import { qalamTheme } from "../styles/theme";
import "@fontsource/inter/400.css";
import "@fontsource/inter/500.css";
import "@fontsource/inter/600.css";
import "@fontsource/inter/700.css";
import "@fontsource/inter/800.css";
import "@fontsource/instrument-serif/400-italic.css";
import "@fontsource/space-grotesk/500.css";
import "@fontsource/space-grotesk/600.css";
import "@fontsource/space-grotesk/700.css";
import "../styles/qalam.css";
import "../styles/donate.css";
import "../styles/slides.css";

const container = document.getElementById("root");
if (!container) throw new Error("#root element missing in taskpane.html");

createRoot(container).render(
  <StrictMode>
    <FluentProvider theme={qalamTheme}>
      <I18nProvider>
        <BackendProvider>
          <AuthProvider><App /></AuthProvider>
        </BackendProvider>
      </I18nProvider>
    </FluentProvider>
  </StrictMode>,
);
