import { describe, expect, it } from "vitest";
import { renderToString } from "react-dom/server";
import { FluentProvider } from "@fluentui/react-components";
import { App } from "./App";
import { I18nProvider, type Locale } from "../i18n";
import { BackendProvider } from "../hooks/useBackend";
import { AuthProvider } from "../hooks/useAuth";
import { qalamTheme } from "../styles/theme";
import type { View } from "../types/navigation";

// Smoke test: every view renders without throwing, in every locale (server-side render, no Word needed).
const VIEWS: View[] = ["chat", "translate", "translit", "templates", "writer", "format", "history", "settings", "account", "donate", "inbox"];
const LOCALES: Locale[] = ["uz", "en", "ru"];

function render(view: View, locale: Locale) {
  return renderToString(
    <FluentProvider theme={qalamTheme}>
      <I18nProvider initialLocale={locale}>
        <BackendProvider>
          <AuthProvider><App initialView={view} /></AuthProvider>
        </BackendProvider>
      </I18nProvider>
    </FluentProvider>,
  );
}

describe("App views", () => {
  for (const locale of LOCALES) {
    for (const view of VIEWS) {
      it(`renders ${view} (${locale})`, () => {
        expect(render(view, locale).length).toBeGreaterThan(500);
      });
    }
  }

  it("shows Uzbek text by default and the backend notice on AI views", () => {
    const html = render("chat", "uz");
    expect(html).toContain("Hujjatingiz uçun");
    expect(html).toContain("AI yordamçi");
    expect(html).toContain("Server ulanmagan.");
    expect(html).toContain("Qayta ulaniş");
  });

  it("opens the donation page from the header heart", () => {
    const html = render("donate", "uz");
    expect(html).toContain("Qalamning yuragi");
    expect(html).toContain("dn-heart-btn on");
  });

  it("lists templates", () => {
    expect(render("templates", "uz")).toContain("Işonçnoma");
  });
});
