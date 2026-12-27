// Inny plik albo wpis w trakcie zapisu: nic nie trafia do złego pliku, „niezapisane” mówi prawdę — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "podmiana" }, { ENGINE: "webkit", PART: "podmiana" }]);
