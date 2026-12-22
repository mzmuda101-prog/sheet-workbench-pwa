// Tekst wylewa się na puste komórki obok, jak w Excelu — scripts/cell-spill-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/cell-spill-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
