// Bramka: zapisany plik ma wyniki formuł z ekranu — WebKit, zapasowy tor JS.
import { runEach } from "../ci-run.mjs";

runEach("scripts/save-formula-results-playwright.js", [{ ENGINE: "webkit", TOR: "js" }]);
