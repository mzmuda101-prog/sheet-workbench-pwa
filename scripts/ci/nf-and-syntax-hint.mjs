// Bramka CI dla NumberFlow w głównych licznikach + podpowiedzi składni przy edycji istniejącej formuły
// (Chromium desktop, WebKit desktop, WebKit 390 px mobile).
import { runEach } from "../ci-run.mjs";

runEach("scripts/nf-and-syntax-hint-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
