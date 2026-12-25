// Szerokie tabele w Raporcie i PDF: układy, wydruk = podgląd, telefon 390 px (scripts/report-wide-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/report-wide-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
