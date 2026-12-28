// Raport, panel i wydruk na całym stałym zestawie tabel: liczby przed odpowiedzią o układ i po niej (scripts/report-structure-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/report-structure-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
