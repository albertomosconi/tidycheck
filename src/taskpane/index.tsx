import * as React from "react";
import { createRoot } from "react-dom/client";
import { AriaLiveAnnouncer, FluentProvider, webDarkTheme, webLightTheme } from "@fluentui/react-components";
import App from "./components/App";
import { LinterController } from "./controller";
import { installTestHooks } from "./testHooks";

/* global document, Office, window */

function isDarkOfficeTheme(): boolean {
  try {
    const bg = Office.context.officeTheme?.bodyBackgroundColor;
    if (!bg) return false;
    const n = parseInt(bg.replace("#", ""), 16);
    const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
    return lum < 110;
  } catch {
    return false;
  }
}

const rootElement = document.getElementById("container");

Office.onReady(() => {
  const controller = new LinterController();
  installTestHooks(controller);
  void controller.init();
  window.addEventListener("languagechange", () => controller.refreshAutoLanguage());
  if (!rootElement) return;
  createRoot(rootElement).render(
    <FluentProvider theme={isDarkOfficeTheme() ? webDarkTheme : webLightTheme}>
      {/* Lets message bars and check results be read out by screen readers. */}
      <AriaLiveAnnouncer>
        <App controller={controller} />
      </AriaLiveAnnouncer>
    </FluentProvider>
  );
});
