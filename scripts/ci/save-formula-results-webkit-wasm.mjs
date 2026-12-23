// Bramka: zapisany plik ma wyniki formuł z ekranu — WebKit, tor Rust/WASM. Tory osobno, bo razem w tłoku CI nie mieściły się w limicie czasu.
import { runEach } from "../ci-run.mjs";

runEach("scripts/save-formula-results-playwright.js", [{ ENGINE: "webkit", TOR: "wasm" }]);
