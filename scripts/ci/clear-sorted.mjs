// Edycje, filtr i szukanie w posortowanym i przewiniętym arkuszu (scripts/clear-sorted-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/clear-sorted-playwright.js", [{ ENGINE: "chromium" }]);
