// Plik otwarty po innym pliku: kolory z jego motywu i godziny w jego systemie dat — scripts/file-switch-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-switch-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
