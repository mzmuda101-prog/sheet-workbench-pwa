// Pasek z pytaniem o układ tabeli, okno „Zmień” i pamięć odpowiedzi (scripts/report-structure-ui-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/report-structure-ui-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
