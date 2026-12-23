// Zapis po anonimizacji czyści ślady także po operacjach, które wczytują plik od nowa — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "anonim" }, { ENGINE: "webkit", PART: "anonim" }]);
