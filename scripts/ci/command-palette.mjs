// Bramka CI dla Palety poleceń (⌘K / Ctrl+K): Chromium desktop, WebKit desktop, WebKit 390 px mobile.
import { runEach } from "../ci-run.mjs";

runEach("scripts/command-palette-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
