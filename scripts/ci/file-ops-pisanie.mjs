// Pisanie w trakcie wczytywania pliku oraz „niezapisane” i szkic między arkuszami — scripts/file-ops-safety-playwright.js.
import { runEach } from "../ci-run.mjs";
runEach("scripts/file-ops-safety-playwright.js", [{ ENGINE: "chromium", PART: "pisanie" }, { ENGINE: "webkit", PART: "pisanie" }, { ENGINE: "chromium", PART: "niezapisane" }, { ENGINE: "webkit", PART: "niezapisane" }]);
