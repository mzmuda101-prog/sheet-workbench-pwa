// Milcząca sieć, plik albo pamięć nie wieszają otwierania (zbudowana wersja, prawdziwy service worker) — scripts/open-no-answer-playwright.mjs.
import { runEach } from "../ci-run.mjs";
runEach("scripts/open-no-answer-playwright.mjs", [{ ENGINE: "chromium" }]);
