// Zapis i anonimizacja, gdy w trakcie czekania dzieje się coś jeszcze — scripts/save-anon-details-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/save-anon-details-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
