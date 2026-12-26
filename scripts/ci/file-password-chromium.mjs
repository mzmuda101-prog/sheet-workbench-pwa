// Plik z hasłem: otwarcie, zapis, szkic, offline i skan pamięci przeglądarki — scripts/file-password-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-password-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "chromium", VIEW: "ipad" }]);
