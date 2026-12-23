// Kolumny wyliczane i panele analizy po każdej zmianie danych — scripts/derived-fresh-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/derived-fresh-playwright.js", [{ ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
