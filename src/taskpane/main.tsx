import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider } from "@fluentui/react-components";
import { App } from "./App";
import { I18nProvider } from "../i18n";
import { BackendProvider } from "../hooks/useBackend";
import { officeAiTheme } from "../styles/theme";
import "../styles/global.css";

const container = document.getElementById("root");
if (!container) throw new Error("#root element missing in taskpane.html");

createRoot(container).render(
  <StrictMode>
    <FluentProvider theme={officeAiTheme}>
      <I18nProvider>
        <BackendProvider>
          <App />
        </BackendProvider>
      </I18nProvider>
    </FluentProvider>
  </StrictMode>,
);
