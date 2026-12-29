// Regresje Paczki 1 audytu paska narzędzi, palet kolorów, zapisu .xlsx i Cofnij/Ponów (Chromium + WebKit).
import { runEach } from "../ci-run.mjs";
runEach("scripts/toolbar-audit-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
