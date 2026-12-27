// Inny plik w trakcie zapisu pliku z hasłem: nic nie wychodzi jawnie ani z cudzym hasłem — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "podmiana-haslo" }, { ENGINE: "webkit", PART: "podmiana-haslo" }]);
