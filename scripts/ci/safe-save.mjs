// Zapis awaryjny pyta, zanim ruszy oryginał (kopia, mimo to, anuluj) — scripts/safe-save-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/safe-save-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
