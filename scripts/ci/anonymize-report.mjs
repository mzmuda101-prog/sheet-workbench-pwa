// Raport anonimizacji: „czysto” tylko wtedy, gdy nic nie zostało (scripts/anonymize-report-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/anonymize-report-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit", MOBILE: "1" }]);
