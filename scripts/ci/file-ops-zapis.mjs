// „Zapisz jako” składa plik przed wyborem miejsca, a długie składanie widać na ekranie — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "zapis" }, { ENGINE: "webkit", PART: "zapis" }]);
