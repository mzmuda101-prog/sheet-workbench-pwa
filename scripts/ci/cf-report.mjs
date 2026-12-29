// Kolory z reguł w Raporcie, „Drukuj / PDF” i pobranym PDF jak w tabeli: Chromium, WebKit i 390 px (scripts/cf-report-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-report-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
