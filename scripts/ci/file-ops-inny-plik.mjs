// Inny plik otwarty w trakcie operacji albo Cofnij dostaje tylko swoją treść — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "inny-plik" }, { ENGINE: "webkit", PART: "inny-plik" }]);
