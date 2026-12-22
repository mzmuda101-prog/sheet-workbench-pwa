// Kopiowanie i wklejanie jak w Excelu: Chromium, WebKit i telefon 390×844 (scripts/paste-cells-playwright.js).
import { runEach } from "../ci-run.mjs";

runEach("scripts/paste-cells-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
