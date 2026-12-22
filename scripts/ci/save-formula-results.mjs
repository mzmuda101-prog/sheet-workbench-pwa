// Bramka: zapisany plik ma wyniki formuł z ekranu (oba tory zapisu) — Chromium, potem WebKit.
import { runEach } from "../ci-run.mjs";

runEach("scripts/save-formula-results-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
