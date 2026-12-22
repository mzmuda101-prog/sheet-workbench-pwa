// Wąskie kolumny obok siebie: liczby się nie zlewają, daty widać całe (scripts/narrow-cells-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/narrow-cells-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
