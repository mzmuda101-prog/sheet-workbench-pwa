// SUMA(1:1;B2) wczytana z pliku przelicza się po zmianie danych — scripts/formula-whole-row-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/formula-whole-row-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
