// Liczby po zmianach w otwartym pliku: błąd to nie zero, sumy jak komórki, lata to nie kwoty (scripts/live-numbers-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/live-numbers-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }]);
