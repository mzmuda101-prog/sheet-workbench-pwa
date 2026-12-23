// Bramka: zapisany plik ma wyniki formuł z ekranu — Chromium, oba tory zapisu.
import { runEach } from "../ci-run.mjs";

runEach("scripts/save-formula-results-playwright.js", [{ ENGINE: "chromium" }]);
