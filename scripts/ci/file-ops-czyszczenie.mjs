// Gdy czyszczenie śladów po anonimizacji się nie uda, zapis staje i pyta — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "czyszczenie" }, { ENGINE: "webkit", PART: "czyszczenie" }]);
