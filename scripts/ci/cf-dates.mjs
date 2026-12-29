// Daty w regułach kolorów jak w Excelu, pliki od 1900 i od 1904: Chromium i WebKit (scripts/cf-dates-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/cf-dates-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
