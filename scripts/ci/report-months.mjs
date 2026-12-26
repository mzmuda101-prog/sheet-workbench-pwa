// Raport i panel miesięczny: te same miesiące i liczby co proste zliczenie (scripts/report-months-playwright.js).
import { runEach } from "../ci-run.mjs";
runEach("scripts/report-months-playwright.js", [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]);
