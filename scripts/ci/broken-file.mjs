// Uszkodzony plik albo tekst nazwany .xlsx: komunikat, a otwarta praca zostaje — scripts/broken-file-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/broken-file-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", VIEW: "phone" }]);
