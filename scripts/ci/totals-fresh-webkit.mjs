// Suma kolumny w dolnym pasku po każdej zmianie danych — scripts/totals-fresh-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/totals-fresh-playwright.js", [{ ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
